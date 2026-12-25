# WebSession.psm1 - signs in to the timesheet site and calls its API with plain HTTPS requests,
# without opening a browser.
#
# The site uses the NextAuth library for sign-in. Its own login page does the same steps:
#   1. GET  /api/auth/csrf                    -> a one-time form token (and a matching cookie)
#   2. POST /api/auth/callback/credentials    -> email + password + token; sets the session cookie
#      If the account uses an authenticator app, step 2 answers TOTP_REQUIRED and
#   3. POST /api/auth/callback/totp           -> the 6-digit code; sets the session cookie
#   4. GET  /api/auth/session                 -> the signed-in user (empty {} if not signed in)
# After that, API calls under /api/proxy/... are sent with the session cookie.
#
# The cookies live only in memory for this run. Nothing is written to disk.
# Works on Windows PowerShell 5.1 and PowerShell 7 (System.Net.Http ships with both).

Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')
Import-Module (Join-Path $PSScriptRoot 'Errors.psm1')

# Needed on Windows PowerShell 5.1; already loaded on PowerShell 7.
Add-Type -AssemblyName System.Net.Http

function New-WebSession
{
    <#
    .SYNOPSIS
    Creates an HTTP client with its own cookie store for one site.

    .PARAMETER BaseUrl
    The site's address, e.g. https://timesheets.example.com

    .PARAMETER TimeoutSec
    Timeout of a single request.

    .OUTPUTS
    PSCustomObject with Client, Cookies and BaseUrl. Pass it to the other functions here and
    to Close-WebSession at the end.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,

        [Parameter(Mandatory = $false)]
        [int]$TimeoutSec = 30
    )

    # Windows PowerShell 5.1 (.NET Framework) may not offer TLS 1.2 by default on older systems.
    if ($PSVersionTable.PSEdition -ne 'Core')
    {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
    }

    $cookies = [System.Net.CookieContainer]::new()
    $handler = [System.Net.Http.HttpClientHandler]::new()
    $handler.CookieContainer = $cookies
    $handler.UseCookies = $true
    # Redirects are not followed: a redirect from an API call usually means "not signed in",
    # which is easier to report when we see it.
    $handler.AllowAutoRedirect = $false
    $handler.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate

    $client = [System.Net.Http.HttpClient]::new($handler)
    $client.Timeout = [TimeSpan]::FromSeconds($TimeoutSec)
    [void]$client.DefaultRequestHeaders.TryAddWithoutValidation('User-Agent', 'TimesheetExtractor (PowerShell)')
    [void]$client.DefaultRequestHeaders.TryAddWithoutValidation('Accept', 'application/json')

    $base = $BaseUrl.TrimEnd('/')
    Write-Log -Message "Web session created for $base" -Level "DEBUG"
    return [PSCustomObject]@{
        Client  = $client
        Cookies = $cookies
        BaseUrl = $base
    }
}

function Close-WebSession
{
    # Releases the HTTP client. Safe to call with $null.
    param ($Session)
    if ($Session -and $Session.Client)
    {
        $Session.Client.Dispose()
        Write-Log -Message "Web session closed." -Level "DEBUG"
    }
}

function Send-WebRequest
{
    <#
    .SYNOPSIS
    Sends one request and returns status, body and Location header (no exceptions on HTTP errors).

    .PARAMETER Form
    Hashtable of form fields; sent as application/x-www-form-urlencoded with POST.
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Session,

        [Parameter(Mandatory = $true)]
        [string]$Url,

        [Parameter(Mandatory = $false)]
        [ValidateSet('GET', 'POST')]
        [string]$Method = 'GET',

        [Parameter(Mandatory = $false)]
        [hashtable]$Form
    )
    if ($Url -notmatch '^https?://')
    {
        $Url = $Session.BaseUrl + $Url
    }
    # Never log form values: they contain the password.
    Write-Log -Message "HTTP $Method $Url" -Level "DEBUG"

    $request = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::new($Method), $Url)
    $content = $null
    try
    {
        if ($Form)
        {
            $pairs = [System.Collections.Generic.List[System.Collections.Generic.KeyValuePair[string, string]]]::new()
            foreach ($key in $Form.Keys)
            {
                $pairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new([string]$key, [string]$Form[$key]))
            }
            $content = [System.Net.Http.FormUrlEncodedContent]::new($pairs)
            $request.Content = $content
        }
        try
        {
            $response = $Session.Client.SendAsync($request).GetAwaiter().GetResult()
        }
        catch
        {
            # DNS, network or timeout problems. The inner exception has the useful text.
            $inner = $_.Exception
            while ($inner.InnerException)
            {
                $inner = $inner.InnerException
            }
            throw [TimesheetExtractor.BrowserException]::new("Could not reach $( $Url ): $( $inner.Message )")
        }
        try
        {
            $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            $location = $null
            if ($response.Headers.Location)
            {
                $location = [string]$response.Headers.Location
            }
            $status = [int]$response.StatusCode
            Write-Log -Message "HTTP $status, $( $body.Length ) characters$( if ($location) { ", redirect to $location" } )" -Level "DEBUG"
            return [PSCustomObject]@{
                Status   = $status
                Body     = $body
                Location = $location
            }
        }
        finally
        {
            $response.Dispose()
        }
    }
    finally
    {
        $request.Dispose()
        if ($content)
        {
            $content.Dispose()
        }
    }
}

function ConvertFrom-JsonBody
{
    # Parses a JSON response body; $null for an empty or non-JSON body.
    param ([string]$Body)
    if (-not $Body)
    {
        return $null
    }
    try
    {
        return ($Body | ConvertFrom-Json)
    }
    catch
    {
        return $null
    }
}

function Get-SignInError
{
    # NextAuth answers a sign-in with {"url": "..."}; on failure the url has ?error=<code>.
    param ($Response)
    $json = ConvertFrom-JsonBody $Response.Body
    $url = $null
    if ($json -and $json.PSObject.Properties['url'])
    {
        $url = [string]$json.url
    }
    elseif ($Response.Location)
    {
        $url = $Response.Location
    }
    if ($url)
    {
        $m = [regex]::Match($url, '[?&]error=([^&#]+)')
        if ($m.Success)
        {
            return [System.Uri]::UnescapeDataString($m.Groups[1].Value)
        }
        return $null
    }
    if ($Response.Status -ge 400)
    {
        return "HTTP $( $Response.Status )"
    }
    return $null
}

function Get-CsrfToken
{
    # Step 1: NextAuth's one-time form token. The matching cookie is kept in the session.
    param ($Session)
    $response = Send-WebRequest -Session $Session -Url "/api/auth/csrf"
    $json = ConvertFrom-JsonBody $response.Body
    if ($response.Status -ne 200 -or -not $json -or -not $json.csrfToken)
    {
        throw [TimesheetExtractor.BrowserException]::new("The site did not return a sign-in token (HTTP $( $response.Status )). Is api.baseUrl in config.json correct?")
    }
    return [string]$json.csrfToken
}

function Get-WebSessionInfo
{
    <#
    .SYNOPSIS
    Returns the signed-in session from /api/auth/session, or $null when not signed in.
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Session
    )
    $response = Send-WebRequest -Session $Session -Url "/api/auth/session"
    $json = ConvertFrom-JsonBody $response.Body
    if ($response.Status -eq 200 -and $json -and $json.PSObject.Properties['user'])
    {
        return $json
    }
    return $null
}

function Read-AuthenticatorCode
{
    # Asks for the 6-digit code from the authenticator app. Throws when there is no console.
    while ($true)
    {
        $code = (Read-Host "Enter the 6-digit code from your authenticator app").Trim() -replace '\s', ''
        if ($code -match '^\d{6,8}$')
        {
            return $code
        }
        Write-Host "The code should be 6 digits."
    }
}

function Invoke-WebLogin
{
    <#
    .SYNOPSIS
    Signs in with the saved username (email) and password, without a browser.

    .DESCRIPTION
    Follows the same steps as the site's own login page (see the top of this file).
    Asks for the authenticator code if the account needs one.

    .PARAMETER Session
    Object from New-WebSession.

    .PARAMETER Credentials
    Object from Import-Credentials (Secret-Manager.psm1).

    .OUTPUTS
    PSCustomObject - the session information from /api/auth/session.

    .EXAMPLE
    $web = New-WebSession -BaseUrl "https://timesheets.example.com"
    $info = Invoke-WebLogin -Session $web -Credentials $credentials
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Session,

        [Parameter(Mandatory = $true)]
        $Credentials
    )

    Write-Log -Message "Signing in to $( $Session.BaseUrl ) (no browser)..." -Level "INFO"
    $callbackUrl = "$( $Session.BaseUrl )/dashboard"
    $csrfToken = Get-CsrfToken -Session $Session
    Write-Log -Message "Received sign-in token." -Level "DEBUG"

    # Plain-text values are only built here, for the form, and are not kept or logged.
    $form = @{
        email       = $Credentials.GetPlainUsername()
        password    = $Credentials.GetPlainPassword()
        csrfToken   = $csrfToken
        callbackUrl = $callbackUrl
        json        = 'true'
    }
    $response = Send-WebRequest -Session $Session -Url "/api/auth/callback/credentials" -Method POST -Form $form
    $form = $null
    $signInError = Get-SignInError $response

    if ($signInError -eq 'TOTP_REQUIRED')
    {
        Write-Log -Message "The account asks for an authenticator code." -Level "INFO"
        for ($try = 1; $try -le 3; $try++)
        {
            $code = Read-AuthenticatorCode
            $csrfToken = Get-CsrfToken -Session $Session
            $response = Send-WebRequest -Session $Session -Url "/api/auth/callback/totp" -Method POST -Form @{
                code        = $code
                csrfToken   = $csrfToken
                callbackUrl = $callbackUrl
                json        = 'true'
            }
            $signInError = Get-SignInError $response
            if ($signInError -ne 'CredentialsSignin' -or $try -eq 3)
            {
                break
            }
            Write-Host "That code was not accepted. Try again with a new code."
        }
    }

    if ($signInError)
    {
        Write-Log -Message "Sign-in error code from the site: $signInError" -Level "DEBUG"
        $message = switch ($signInError)
        {
            'CredentialsSignin' { "The site rejected the username or password." }
            'TooManyAttempts' { "Too many sign-in attempts. Wait 15 minutes, or reset your password on the website." }
            'TOTP_THROTTLED' { "Too many attempts at the authenticator code. Wait 15 minutes, then try again." }
            'TOTP_SETUP_REQUIRED' { "The site wants you to set up an authenticator app first. Sign in once in your normal browser, finish the setup, then run this again." }
            default { "Sign-in failed ($signInError)." }
        }
        throw [TimesheetExtractor.LoginFailedException]::new($message)
    }

    $info = Get-WebSessionInfo -Session $Session
    if (-not $info)
    {
        throw [TimesheetExtractor.LoginFailedException]::new("The site did not start a session after signing in (HTTP $( $response.Status )).")
    }
    # Field names only, never values: helps to see where the user id is if it is not found.
    Write-Log -Message "Signed in. Session fields: $( @($info.user.PSObject.Properties.Name) -join ', ' )" -Level "DEBUG"
    Write-Log -Message "Login successful." -Level "INFO"
    return $info
}

function Invoke-WebApiGet
{
    <#
    .SYNOPSIS
    GETs an API URL with the session cookie and returns the parsed JSON.

    .DESCRIPTION
    Throws TimesheetExtractor.BrowserException on an HTTP error; 401/403 usually
    means the session expired.

    .PARAMETER Url
    Absolute URL, or a path such as /api/proxy/projects/get-active-projects.
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Session,

        [Parameter(Mandatory = $true)]
        [string]$Url
    )
    $response = Send-WebRequest -Session $Session -Url $Url
    if ($response.Status -eq 401 -or $response.Status -eq 403 -or ($response.Status -ge 300 -and $response.Status -lt 400))
    {
        throw [TimesheetExtractor.BrowserException]::new("The site refused the API call (HTTP $( $response.Status )) for $Url. The sign-in may have expired.")
    }
    if ($response.Status -lt 200 -or $response.Status -ge 300)
    {
        throw [TimesheetExtractor.BrowserException]::new("API call failed with HTTP $( $response.Status ): $Url")
    }
    try
    {
        return ($response.Body | ConvertFrom-Json)
    }
    catch
    {
        throw [TimesheetExtractor.BrowserException]::new("The API did not return valid JSON for $( $Url ): $( $_.Exception.Message )")
    }
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'New-WebSession',
    'Close-WebSession',
    'Invoke-WebLogin',
    'Get-WebSessionInfo',
    'Invoke-WebApiGet'
)
