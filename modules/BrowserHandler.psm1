# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')
Import-Module (Join-Path $PSScriptRoot 'Errors.psm1')

# BrowserHandler drives Microsoft Edge through the Chrome DevTools Protocol (CDP).
#
# Why CDP and not Selenium + msedgedriver:
#   - Nothing to download. Edge already contains the DevTools server; PowerShell talks to it
#     over a WebSocket with .NET classes that ship with Windows PowerShell 5.1 and PowerShell 7.
#   - No driver version to keep in step with Edge, so Edge auto-updates never break the script.
#   - The same channel can see the page's network traffic (used to spot JSON APIs).
#
# How it works:
#   1. Start msedge.exe with --remote-debugging-port=0 and a dedicated profile folder.
#      Port 0 lets Edge pick a free port; Edge writes it to <profile>\DevToolsActivePort.
#   2. Connect a WebSocket to the browser endpoint, open/attach to one tab ("target")
#      and get a sessionId for it.
#   3. Send JSON commands ({ id, method, params, sessionId }) and read replies with the same id.
#      Messages without an id are events; they are kept in a list for later inspection.
#
# Using a separate profile folder means the user's own Edge windows are not touched, and a
# login cookie can survive between runs (then the login step is skipped).
#
# Security notes:
#   - The DevTools server listens on 127.0.0.1 only, on a random port, and only while the
#     script runs (Stop-Browser closes Edge). It is not reachable from the network.
#   - Values typed into fields (the password) are never logged; see Set-BrowserInputValue.
#
# Limitation: an employer's Edge policy (RemoteDebuggingAllowed = false) can block step 1.
# Start-Browser reports that case clearly.

# Exceptions thrown here (TimesheetExtractor.BrowserException, ...ElementNotFoundException)
# are defined in Errors.psm1.

# State of the running browser. One per run; kept in $script:Browser.
class BrowserSession
{
    [System.Diagnostics.Process]$Process
    [System.Net.WebSockets.ClientWebSocket]$Socket
    [string]$SessionId
    [string]$TargetId
    [int]$NextId = 1
    [int]$Port
    [string]$ProfileDir
    [int]$TimeoutSec = 30
    [System.Collections.Generic.List[object]]$Events = [System.Collections.Generic.List[object]]::new()
}

$script:Browser = $null
$script:MaxStoredEvents = 5000

function Find-EdgePath
{
    <#
    .SYNOPSIS
    Finds Microsoft Edge on this computer.

    .DESCRIPTION
    Uses the configured path if one is given. Otherwise, on Windows, checks the
    registry (App Paths) and the usual install folders; on macOS, the
    Applications folders. Google Chrome is accepted as a fallback on macOS and
    Linux, because it speaks the same DevTools protocol.

    .PARAMETER ConfiguredPath
    Optional path from config.browser.edgePath. Empty means "find it".

    .OUTPUTS
    System.String

    .EXAMPLE
    $edge = Find-EdgePath
    #>
    param (
        [Parameter(Mandatory = $false)]
        [string]$ConfiguredPath
    )

    if ($ConfiguredPath)
    {
        $resolved = Resolve-ProjectPath -Path $ConfiguredPath
        if (Test-Path $resolved)
        {
            return $resolved
        }
        throw [TimesheetExtractor.BrowserException]::new("Configured Edge path does not exist: $resolved")
    }

    $candidates = @()
    switch (Get-Platform)
    {
        'Windows'
        {
            # The registry key that Windows itself uses to find msedge.exe.
            foreach ($hive in @('HKLM:', 'HKCU:'))
            {
                $key = "$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe"
                $item = Get-ItemProperty -Path $key -ErrorAction SilentlyContinue
                if ($item -and $item.'(default)')
                {
                    $candidates += $item.'(default)'
                }
            }
            # ${env:ProgramFiles(x86)} needs braces because the name contains parentheses.
            foreach ($base in @(${env:ProgramFiles(x86)}, $env:ProgramFiles, $env:LOCALAPPDATA))
            {
                if ($base)
                {
                    $candidates += Join-Path $base "Microsoft\Edge\Application\msedge.exe"
                }
            }
        }
        'MacOS'
        {
            # The program file inside the .app bundle. ~/Applications is used by some installs.
            foreach ($apps in @('/Applications', (Join-Path $HOME 'Applications')))
            {
                $candidates += "$apps/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"
            }
            foreach ($apps in @('/Applications', (Join-Path $HOME 'Applications')))
            {
                $candidates += "$apps/Google Chrome.app/Contents/MacOS/Google Chrome"
            }
        }
        default
        {
            foreach ($name in @('microsoft-edge', 'microsoft-edge-stable', 'google-chrome', 'google-chrome-stable', 'chromium', 'chromium-browser'))
            {
                $command = Get-Command -Name $name -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($command)
                {
                    $candidates += $command.Source
                }
            }
        }
    }

    foreach ($candidate in $candidates)
    {
        if ($candidate -and (Test-Path $candidate))
        {
            return $candidate
        }
    }
    throw [TimesheetExtractor.BrowserException]::new("Microsoft Edge was not found. Set browser.edgePath in config.json to the full path of the Edge program (msedge.exe on Windows, '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge' on a Mac).")
}

function Receive-CdpMessage
{
    # Reads one complete WebSocket message (it can arrive in several frames) and returns the
    # parsed JSON object. Returns $null when nothing arrives before the timeout.
    param (
        [Parameter(Mandatory = $true)]
        [int]$TimeoutMs
    )

    $socket = $script:Browser.Socket
    $buffer = New-Object byte[] 65536
    $segment = New-Object System.ArraySegment[byte] -ArgumentList @(, $buffer)
    $stream = New-Object System.IO.MemoryStream
    $cts = New-Object System.Threading.CancellationTokenSource -ArgumentList $TimeoutMs
    try
    {
        do
        {
            # .NET async methods return a Task; GetAwaiter().GetResult() waits for it and
            # re-throws the real exception instead of an AggregateException.
            $result = $socket.ReceiveAsync($segment, $cts.Token).GetAwaiter().GetResult()
            if ($result.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close)
            {
                throw [TimesheetExtractor.BrowserException]::new("The browser closed the DevTools connection (was Edge closed?).")
            }
            $stream.Write($buffer, 0, $result.Count)
        } while (-not $result.EndOfMessage)
    }
    catch [System.OperationCanceledException]
    {
        # Note: .NET aborts a WebSocket whose receive was cancelled, so after a timeout the
        # connection is unusable. That is fine here: a timeout already ends the run.
        return $null
    }
    finally
    {
        $cts.Dispose()
    }

    $text = [System.Text.Encoding]::UTF8.GetString($stream.ToArray())
    $stream.Dispose()
    return $text | ConvertFrom-Json
}

function Write-CdpEventLog
{
    # Turns interesting DevTools events into DEBUG log lines: page redirects (useful for SSO),
    # HTTP errors, failed requests and JavaScript errors on the page.
    # ($Event is a reserved automatic variable in PowerShell, hence the name $CdpEvent.)
    param ($CdpEvent)

    switch ($CdpEvent.method)
    {
        'Page.frameNavigated' {
            # Frames with a parentId are iframes; only the main page is logged.
            if (-not $CdpEvent.params.frame.PSObject.Properties['parentId'])
            {
                Write-Log -Message "Page navigated to $( $CdpEvent.params.frame.url )" -Level "DEBUG"
            }
        }
        'Network.responseReceived' {
            $response = $CdpEvent.params.response
            if ($CdpEvent.params.type -eq 'Document')
            {
                Write-Log -Message "Document response: HTTP $( $response.status ) $( $response.url )" -Level "DEBUG"
            }
            elseif ($response.status -ge 400)
            {
                Write-Log -Message "HTTP $( $response.status ) for $( $CdpEvent.params.type ) request $( $response.url )" -Level "DEBUG"
            }
        }
        'Network.loadingFailed' {
            if (-not $CdpEvent.params.canceled)
            {
                Write-Log -Message "Request failed ($( $CdpEvent.params.type )): $( $CdpEvent.params.errorText )" -Level "DEBUG"
            }
        }
        'Runtime.exceptionThrown' {
            $details = $CdpEvent.params.exceptionDetails
            $text = $details.text
            if ($details.PSObject.Properties['exception'] -and $details.exception.description)
            {
                $text = $details.exception.description
            }
            Write-Log -Message "JavaScript error on the page: $text" -Level "DEBUG"
        }
        'Page.javascriptDialogOpening' {
            Write-Log -Message "The page opened a dialog ($( $CdpEvent.params.type )): $( $CdpEvent.params.message ). The script cannot continue until it is closed." -Level "WARN"
        }
    }
}

function Invoke-Cdp
{
    <#
    .SYNOPSIS
    Sends one DevTools Protocol command and returns its result.

    .DESCRIPTION
    Sends the command to the attached tab (or to the browser itself with
    -BrowserLevel), then reads messages until the reply with the same id
    arrives. Events read on the way are stored in the session's event list.
    Throws BrowserException on a protocol error or timeout.

    .PARAMETER Method
    The CDP method, for example "Page.navigate" or "Runtime.evaluate".
    Reference: https://chromedevtools.github.io/devtools-protocol/

    .PARAMETER Params
    A hashtable with the method's parameters.

    .PARAMETER BrowserLevel
    Send to the browser endpoint instead of the attached tab.

    .PARAMETER TimeoutSec
    How long to wait for the reply. Defaults to the session timeout.

    .OUTPUTS
    PSCustomObject (the "result" member of the reply)

    .EXAMPLE
    Invoke-Cdp -Method "Page.navigate" -Params @{ url = "https://example.com" }
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Method,

        [Parameter(Mandatory = $false)]
        [hashtable]$Params = @{},

        [switch]$BrowserLevel,

        [Parameter(Mandatory = $false)]
        [int]$TimeoutSec = 0
    )

    if ($null -eq $script:Browser -or $null -eq $script:Browser.Socket)
    {
        throw [TimesheetExtractor.BrowserException]::new("Browser is not started. Call Start-Browser first.")
    }
    if ($TimeoutSec -le 0)
    {
        $TimeoutSec = $script:Browser.TimeoutSec
    }

    $id = $script:Browser.NextId
    $script:Browser.NextId++

    $message = @{ id = $id; method = $Method; params = $Params }
    if (-not $BrowserLevel -and $script:Browser.SessionId)
    {
        $message.sessionId = $script:Browser.SessionId
    }
    $json = ConvertTo-Json -InputObject $message -Depth 20 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $segment = New-Object System.ArraySegment[byte] -ArgumentList @(, $bytes)
    [void]$script:Browser.Socket.SendAsync($segment, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, [System.Threading.CancellationToken]::None).GetAwaiter().GetResult()

    $deadline = (Get-Date).AddSeconds($TimeoutSec)
    while ((Get-Date) -lt $deadline)
    {
        $remainingMs = [int][Math]::Max(1, ($deadline - (Get-Date)).TotalMilliseconds)
        $reply = Receive-CdpMessage -TimeoutMs $remainingMs
        if ($null -eq $reply)
        {
            break
        }
        # PSObject.Properties[...] tests whether the JSON member exists at all.
        if ($reply.PSObject.Properties['id'] -and $reply.id -eq $id)
        {
            if ($reply.PSObject.Properties['error'])
            {
                throw [TimesheetExtractor.BrowserException]::new("DevTools command $Method failed: $( $reply.error.message )")
            }
            return $reply.result
        }
        if ($reply.PSObject.Properties['method'])
        {
            if ($script:Browser.Events.Count -ge $script:MaxStoredEvents)
            {
                $script:Browser.Events.RemoveAt(0)
            }
            $script:Browser.Events.Add($reply)
            Write-CdpEventLog -CdpEvent $reply
        }
    }
    throw [TimesheetExtractor.BrowserException]::new("No reply to DevTools command $Method within $TimeoutSec s.")
}

function Start-Browser
{
    <#
    .SYNOPSIS
    Starts Microsoft Edge and connects to it.

    .DESCRIPTION
    Starts a separate Edge instance with its own profile folder and the
    DevTools server enabled, connects over a WebSocket, attaches to one tab
    and enables the Page, Runtime and Network domains.

    .PARAMETER Config
    The "browser" section of config.json (edgePath, profileDir, headless, timeoutSec, extraArgs).

    .OUTPUTS
    None

    .EXAMPLE
    Start-Browser -Config $config.browser
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Config
    )

    if ($null -ne $script:Browser)
    {
        Write-Log -Message "Browser already started; reusing it." -Level "WARN"
        return
    }

    $session = [BrowserSession]::new()
    if ($Config.timeoutSec)
    {
        $session.TimeoutSec = [int]$Config.timeoutSec
    }

    $edgePath = Find-EdgePath -ConfiguredPath $Config.edgePath
    Write-Log -Message "Using Edge at $edgePath" -Level "INFO"
    try
    {
        $edgeVersion = (Get-Item $edgePath).VersionInfo.ProductVersion
        Write-Log -Message "Edge version: $edgeVersion" -Level "DEBUG"
    }
    catch
    {
        Write-Log -Message "Could not read Edge version: $( $_.Exception.Message )" -Level "DEBUG"
    }

    # The profile holds the site's login cookie, so by default it lives in the user's own data
    # folder (Get-AppDataFolder: %LOCALAPPDATA% on Windows, ~/Library/Application Support on a
    # Mac) and not in the project folder: copying the folder to a colleague must not hand over
    # your logged-in session. config.browser.profileDir overrides this.
    if ($Config.profileDir)
    {
        $session.ProfileDir = Resolve-ProjectPath -Path $Config.profileDir
    }
    else
    {
        $session.ProfileDir = Join-Path (Get-AppDataFolder) 'browser-profile'
    }
    New-Item -Path $session.ProfileDir -ItemType Directory -Force | Out-Null

    # Edge writes the chosen port here; remove a stale copy from an earlier run first.
    $portFile = Join-Path $session.ProfileDir "DevToolsActivePort"
    Remove-Item -Path $portFile -Force -ErrorAction SilentlyContinue

    $arguments = @(
        "--remote-debugging-port=0",
        "--user-data-dir=`"$( $session.ProfileDir )`"",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-sync",
        "--hide-crash-restore-bubble"
    )
    if ($Config.headless)
    {
        $arguments += "--headless=new"
    }
    # Optional extra Edge switches from config.browser.extraArgs, e.g. ["--start-maximized"].
    foreach ($extra in @($Config.extraArgs | Where-Object { $_ }))
    {
        $arguments += $extra
    }
    $arguments += "about:blank"

    Write-Log -Message "Starting Edge (profile: $( $session.ProfileDir ), headless: $( [bool]$Config.headless ))" -Level "INFO"
    Write-Log -Message "Edge arguments: $( $arguments -join ' ' )" -Level "DEBUG"
    $session.Process = Start-Process -FilePath $edgePath -ArgumentList $arguments -PassThru

    # Wait for the DevTools server to come up.
    $deadline = (Get-Date).AddSeconds($session.TimeoutSec)
    $browserWsPath = $null
    while ((Get-Date) -lt $deadline)
    {
        if (Test-Path $portFile)
        {
            $lines = @(Get-Content -Path $portFile -ErrorAction SilentlyContinue)
            if ($lines.Count -ge 2 -and $lines[0] -match '^\d+$')
            {
                $session.Port = [int]$lines[0]
                $browserWsPath = $lines[1]
                break
            }
        }
        if ($session.Process.HasExited -and -not (Test-Path $portFile))
        {
            # msedge.exe can hand over to another process and exit; keep waiting for the
            # port file unless the deadline passes.
            Write-Log -Message "Edge launcher process exited (code $( $session.Process.ExitCode )); waiting for the browser." -Level "DEBUG"
        }
        Start-Sleep -Milliseconds 250
    }
    if (-not $browserWsPath)
    {
        throw [TimesheetExtractor.BrowserException]::new("Edge did not open its DevTools port within $( $session.TimeoutSec ) s. Possible causes: an Edge window from an earlier run is still open with this profile (close it), an Edge policy blocks remote debugging (RemoteDebuggingAllowed), or Edge failed to start.")
    }
    Write-Log -Message "Edge DevTools listening on port $( $session.Port )" -Level "DEBUG"

    $session.Socket = New-Object System.Net.WebSockets.ClientWebSocket
    $session.Socket.Options.Proxy = $null
    $wsUri = [Uri]"ws://127.0.0.1:$( $session.Port )$browserWsPath"
    # [void] drops the (empty) task result, which would otherwise land in the output.
    [void]$session.Socket.ConnectAsync($wsUri, [System.Threading.CancellationToken]::None).GetAwaiter().GetResult()
    $script:Browser = $session

    try
    {
        # Use the tab Edge opened, or open one if there is none (headless can start without).
        $targets = Invoke-Cdp -Method "Target.getTargets" -BrowserLevel
        $page = @($targets.targetInfos | Where-Object { $_.type -eq 'page' }) | Select-Object -First 1
        if ($page)
        {
            $session.TargetId = $page.targetId
        }
        else
        {
            $session.TargetId = (Invoke-Cdp -Method "Target.createTarget" -Params @{ url = "about:blank" } -BrowserLevel).targetId
        }
        # flatten = true: talk to the tab over the same socket, tagging messages with sessionId.
        $attach = Invoke-Cdp -Method "Target.attachToTarget" -Params @{ targetId = $session.TargetId; flatten = $true } -BrowserLevel
        $session.SessionId = $attach.sessionId
        Write-Log -Message "Attached to tab $( $session.TargetId ) (session $( $session.SessionId ))" -Level "DEBUG"

        $version = Invoke-Cdp -Method "Browser.getVersion" -BrowserLevel
        Write-Log -Message "Browser: $( $version.product ), DevTools protocol $( $version.protocolVersion )" -Level "DEBUG"
        Write-Log -Message "User agent: $( $version.userAgent )" -Level "DEBUG"

        Invoke-Cdp -Method "Page.enable" | Out-Null
        Invoke-Cdp -Method "Runtime.enable" | Out-Null
        Invoke-Cdp -Method "Network.enable" | Out-Null
    }
    catch
    {
        Stop-Browser
        throw
    }
    Write-Log -Message "Browser ready." -Level "INFO"
}

function Stop-Browser
{
    <#
    .SYNOPSIS
    Closes the Edge instance started by Start-Browser.

    .DESCRIPTION
    Asks Edge to close, then kills the process if it is still running.
    Safe to call when the browser is not running.

    .OUTPUTS
    None

    .EXAMPLE
    Stop-Browser
    #>
    if ($null -eq $script:Browser)
    {
        return
    }
    $session = $script:Browser
    try
    {
        if ($session.Socket -and $session.Socket.State -eq [System.Net.WebSockets.WebSocketState]::Open)
        {
            Invoke-Cdp -Method "Browser.close" -BrowserLevel -TimeoutSec 5 | Out-Null
        }
    }
    catch
    {
        # Edge often drops the connection while closing; that is expected.
        Write-Log -Message "Browser.close: $( $_.Exception.Message )" -Level "DEBUG"
    }
    finally
    {
        if ($session.Socket)
        {
            $session.Socket.Dispose()
        }
        if ($session.Process -and -not $session.Process.HasExited)
        {
            if (-not $session.Process.WaitForExit(5000))
            {
                Stop-Process -Id $session.Process.Id -Force -ErrorAction SilentlyContinue
            }
        }
        $script:Browser = $null
        Write-Log -Message "Browser closed." -Level "INFO"
    }
}

function Invoke-BrowserScript
{
    <#
    .SYNOPSIS
    Runs JavaScript in the page and returns the result.

    .DESCRIPTION
    Evaluates an expression in the current page. Promises are awaited and the
    result is returned by value (JSON-serializable values only). Throws
    BrowserException if the script throws.

    .PARAMETER Expression
    The JavaScript expression.

    .OUTPUTS
    The value returned by the expression.

    .EXAMPLE
    Invoke-BrowserScript -Expression "document.title"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Expression
    )

    $response = Invoke-Cdp -Method "Runtime.evaluate" -Params @{
        expression = $Expression
        returnByValue = $true
        awaitPromise = $true
    }
    if ($response.PSObject.Properties['exceptionDetails'])
    {
        $details = $response.exceptionDetails
        $text = $details.text
        if ($details.exception -and $details.exception.description)
        {
            $text = $details.exception.description
        }
        throw [TimesheetExtractor.BrowserException]::new("JavaScript error: $text")
    }
    return $response.result.value
}

function ConvertTo-JsString
{
    # Turns a PowerShell string into a quoted JavaScript string literal, so selectors and
    # values can be put into a script without breaking it (or injecting code).
    param ([AllowEmptyString()][string]$Value)
    return (ConvertTo-Json -InputObject $Value -Compress)
}

function Wait-BrowserReady
{
    <#
    .SYNOPSIS
    Waits until the page has finished loading.

    .PARAMETER TimeoutSec
    How long to wait. Defaults to the session timeout.

    .OUTPUTS
    None

    .EXAMPLE
    Wait-BrowserReady
    #>
    param (
        [Parameter(Mandatory = $false)]
        [int]$TimeoutSec = 0
    )
    if ($TimeoutSec -le 0)
    {
        $TimeoutSec = $script:Browser.TimeoutSec
    }
    $deadline = (Get-Date).AddSeconds($TimeoutSec)
    while ((Get-Date) -lt $deadline)
    {
        try
        {
            if ((Invoke-BrowserScript -Expression "document.readyState") -eq 'complete')
            {
                return
            }
        }
        catch [TimesheetExtractor.BrowserException]
        {
            # During a navigation the old page's context is destroyed; just try again.
            Write-Log -Message "Waiting for page: $( $_.Exception.Message )" -Level "DEBUG"
        }
        Start-Sleep -Milliseconds 250
    }
    throw [TimesheetExtractor.BrowserException]::new("Page did not finish loading within $TimeoutSec s.")
}

function Open-BrowserUrl
{
    <#
    .SYNOPSIS
    Navigates the tab to a URL and waits for it to load.

    .PARAMETER Url
    The address to open.

    .OUTPUTS
    None

    .EXAMPLE
    Open-BrowserUrl -Url "https://example.com"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Url
    )
    Write-Log -Message "Opening $Url" -Level "INFO"
    $started = Get-Date
    $result = Invoke-Cdp -Method "Page.navigate" -Params @{ url = $Url }
    if ($result.PSObject.Properties['errorText'] -and $result.errorText)
    {
        throw [TimesheetExtractor.BrowserException]::new("Could not open $( $Url ): $( $result.errorText )")
    }
    Wait-BrowserReady
    $elapsedMs = [int]((Get-Date) - $started).TotalMilliseconds
    $page = Invoke-BrowserScript -Expression "({ url: location.href, title: document.title })"
    Write-Log -Message "Loaded in $elapsedMs ms: $( $page.url ) (title: '$( $page.title )')" -Level "DEBUG"
}

function Get-BrowserUrl
{
    <#
    .SYNOPSIS
    Returns the address of the current page.

    .OUTPUTS
    System.String
    #>
    return Invoke-BrowserScript -Expression "location.href"
}

function Test-BrowserElement
{
    <#
    .SYNOPSIS
    Returns $true if an element matching the CSS selector exists and is visible.

    .PARAMETER Selector
    A CSS selector, as used with document.querySelector.

    .OUTPUTS
    System.Boolean
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Selector
    )
    $js = "(function(){ var e = document.querySelector($( ConvertTo-JsString $Selector )); return !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length)); })()"
    try
    {
        return [bool](Invoke-BrowserScript -Expression $js)
    }
    catch [TimesheetExtractor.BrowserException]
    {
        # Invalid selector or page in the middle of navigating.
        Write-Log -Message "Test-BrowserElement '$Selector': $( $_.Exception.Message )" -Level "DEBUG"
        return $false
    }
}

function Wait-BrowserElement
{
    <#
    .SYNOPSIS
    Waits until an element matching the CSS selector is visible.

    .DESCRIPTION
    Polls the page. Throws ElementNotFoundException after the timeout, which
    usually means the page layout changed or the selector in config.json is wrong.

    .PARAMETER Selector
    A CSS selector.

    .PARAMETER TimeoutSec
    How long to wait. Defaults to the session timeout.

    .OUTPUTS
    None

    .EXAMPLE
    Wait-BrowserElement -Selector "#timesheet-table"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Selector,

        [Parameter(Mandatory = $false)]
        [int]$TimeoutSec = 0
    )
    if ($TimeoutSec -le 0)
    {
        $TimeoutSec = $script:Browser.TimeoutSec
    }
    $deadline = (Get-Date).AddSeconds($TimeoutSec)
    while ((Get-Date) -lt $deadline)
    {
        if (Test-BrowserElement -Selector $Selector)
        {
            return
        }
        Start-Sleep -Milliseconds 250
    }
    throw [TimesheetExtractor.ElementNotFoundException]::new("Element '$Selector' not found within $TimeoutSec s on $( Get-BrowserUrl ). The page layout may have changed, or the selector in config.json is wrong.")
}

function Set-BrowserInputValue
{
    <#
    .SYNOPSIS
    Types text into an input field.

    .DESCRIPTION
    Focuses and clears the field, then inserts the text the way a keyboard
    would (Input.insertText), so frameworks such as React or Angular notice it.
    The value is never logged.

    .PARAMETER Selector
    CSS selector of the input field.

    .PARAMETER Value
    The text to type.

    .OUTPUTS
    None

    .EXAMPLE
    Set-BrowserInputValue -Selector "#username" -Value "jdoe"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Selector,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Value
    )
    $js = "(function(){ var e = document.querySelector($( ConvertTo-JsString $Selector )); if (!e) return false; e.focus(); e.value = ''; e.dispatchEvent(new Event('input', {bubbles:true})); return true; })()"
    if (-not (Invoke-BrowserScript -Expression $js))
    {
        throw [TimesheetExtractor.ElementNotFoundException]::new("Input field '$Selector' not found.")
    }
    Invoke-Cdp -Method "Input.insertText" -Params @{ text = $Value } | Out-Null
    # Fire "change" too, as when the user leaves the field.
    Invoke-BrowserScript -Expression "(function(){ var e = document.querySelector($( ConvertTo-JsString $Selector )); if (e) e.dispatchEvent(new Event('change', {bubbles:true})); return true; })()" | Out-Null
}

function Invoke-BrowserClick
{
    <#
    .SYNOPSIS
    Clicks an element.

    .PARAMETER Selector
    CSS selector of the element.

    .OUTPUTS
    None

    .EXAMPLE
    Invoke-BrowserClick -Selector "button[type=submit]"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Selector
    )
    Write-Log -Message "Clicking '$Selector'" -Level "DEBUG"
    $js = "(function(){ var e = document.querySelector($( ConvertTo-JsString $Selector )); if (!e) return false; e.scrollIntoView({block:'center'}); e.click(); return true; })()"
    if (-not (Invoke-BrowserScript -Expression $js))
    {
        throw [TimesheetExtractor.ElementNotFoundException]::new("Element '$Selector' to click was not found.")
    }
}

function Get-BrowserHtml
{
    <#
    .SYNOPSIS
    Returns the HTML of the page, or of one element.

    .DESCRIPTION
    Note for Windows PowerShell 5.1: very large replies (several MB) can hit
    ConvertFrom-Json's size limit. Prefer extracting just the needed data with
    Invoke-BrowserScript, or pass a selector for the relevant part of the page.

    .PARAMETER Selector
    Optional CSS selector. Without it the whole document is returned.

    .OUTPUTS
    System.String
    #>
    param (
        [Parameter(Mandatory = $false)]
        [string]$Selector
    )
    if ($Selector)
    {
        $html = Invoke-BrowserScript -Expression "(function(){ var e = document.querySelector($( ConvertTo-JsString $Selector )); return e ? e.outerHTML : null; })()"
        if ($null -eq $html)
        {
            throw [TimesheetExtractor.ElementNotFoundException]::new("Element '$Selector' not found.")
        }
        return $html
    }
    return Invoke-BrowserScript -Expression "document.documentElement.outerHTML"
}

function Get-BrowserJsonRequest
{
    <#
    .SYNOPSIS
    Lists JSON responses the page has received since the browser started.

    .DESCRIPTION
    Uses the Network events collected while the script was talking to Edge.
    Helps to find out whether the timesheet data comes from a JSON API, which
    can be more reliable than reading the HTML.

    .OUTPUTS
    PSCustomObject[] with Url, Status and MimeType

    .EXAMPLE
    Get-BrowserJsonRequest | Format-Table
    #>
    if ($null -eq $script:Browser)
    {
        return @()
    }
    # Pump pending events for a moment so the latest responses are included.
    Invoke-BrowserScript -Expression "1" | Out-Null
    $script:Browser.Events |
        Where-Object { $_.method -eq 'Network.responseReceived' -and $_.params.response.mimeType -match 'json' } |
        ForEach-Object {
            [PSCustomObject]@{
                Url = $_.params.response.url
                Status = $_.params.response.status
                MimeType = $_.params.response.mimeType
            }
        }
}

function Save-BrowserDiagnostic
{
    <#
    .SYNOPSIS
    Saves a screenshot and the HTML of the current page to logs\diagnostics.

    .DESCRIPTION
    Called when something goes wrong, so you can see what the browser showed.
    The files stay on this computer. Never throws: a failure here must not
    hide the original error.

    .PARAMETER Name
    A short word for the file names, e.g. "login-failed".

    .OUTPUTS
    None

    .EXAMPLE
    Save-BrowserDiagnostic -Name "login-failed"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Name
    )
    if ($null -eq $script:Browser -or $null -eq $script:Browser.Socket -or $script:Browser.Socket.State -ne [System.Net.WebSockets.WebSocketState]::Open)
    {
        return
    }
    try
    {
        $folder = Resolve-ProjectPath -Path "logs/diagnostics"
        New-Item -Path $folder -ItemType Directory -Force | Out-Null
        $base = Join-Path $folder ("{0}-{1}" -f (Get-Date -Format "yyyyMMdd-HHmmss"), $Name)

        # JPEG of the visible area keeps the reply small (Windows PowerShell 5.1 has a JSON size limit).
        $shot = Invoke-Cdp -Method "Page.captureScreenshot" -Params @{ format = "jpeg"; quality = 70 } -TimeoutSec 15
        [System.IO.File]::WriteAllBytes("$base.jpg", [Convert]::FromBase64String($shot.data))

        # Copy of the page without the contents of password fields: some web frameworks mirror
        # what was typed into the HTML "value" attribute, and the password must not end up on disk.
        $html = Invoke-BrowserScript -Expression "(function(){ var d = document.documentElement.cloneNode(true); Array.prototype.forEach.call(d.querySelectorAll('input[type=password]'), function(e){ e.removeAttribute('value'); }); return d.outerHTML; })()"
        Set-Content -Path "$base.html" -Value $html -Encoding UTF8

        Write-Log -Message "Saved screenshot and page HTML for troubleshooting: $base.jpg / .html" -Level "WARN"
    }
    catch
    {
        Write-Log -Message "Could not save diagnostics: $( $_.Exception.Message )" -Level "DEBUG"
    }
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Start-Browser',
    'Stop-Browser',
    'Invoke-Cdp',
    'Invoke-BrowserScript',
    'Wait-BrowserReady',
    'Open-BrowserUrl',
    'Get-BrowserUrl',
    'Test-BrowserElement',
    'Wait-BrowserElement',
    'Set-BrowserInputValue',
    'Invoke-BrowserClick',
    'Get-BrowserHtml',
    'Get-BrowserJsonRequest',
    'Save-BrowserDiagnostic'
)
