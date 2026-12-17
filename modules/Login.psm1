# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')
Import-Module (Join-Path $PSScriptRoot 'Errors.psm1')
Import-Module (Join-Path $PSScriptRoot 'BrowserHandler.psm1')

# Login step. Uses only BrowserHandler functions, so it does not care how Edge is driven.

# TimesheetExtractor.LoginFailedException is defined in Errors.psm1.

# JavaScript used when config.login does not name the fields: finds the visible password
# field, the visible text/email field just before it in the same form, and the form's
# submit button. Returns CSS selectors so the rest of the code can use them, plus counts
# of what is on the page for the debug log.
$script:AutoDetectLoginJs = @'
(function () {
  function visible(e) { return !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length)); }
  function selectorFor(e) {
    if (e.id) return '#' + CSS.escape(e.id);
    if (e.name) return e.tagName.toLowerCase() + '[name="' + e.name.replace(/"/g, '\\"') + '"]';
    var path = [];
    while (e && e.nodeType === 1 && e !== document.body) {
      var i = 1, s = e;
      while ((s = s.previousElementSibling)) { if (s.tagName === e.tagName) i++; }
      path.unshift(e.tagName.toLowerCase() + ':nth-of-type(' + i + ')');
      e = e.parentElement;
    }
    return 'body > ' + path.join(' > ');
  }
  var stats = {
    passwordFields: Array.prototype.filter.call(document.querySelectorAll('input[type=password]'), visible).length,
    forms: document.forms.length,
    visibleInputs: Array.prototype.filter.call(document.querySelectorAll('input'), visible).length,
    iframes: document.querySelectorAll('iframe').length,
    username: null, password: null, submit: null
  };
  var pw = Array.prototype.filter.call(document.querySelectorAll('input[type=password]'), visible)[0];
  if (!pw) return stats;
  var scope = pw.form || document;
  var inputs = Array.prototype.filter.call(scope.querySelectorAll('input'), visible);
  var user = null;
  for (var i = 0; i < inputs.length && inputs[i] !== pw; i++) {
    var t = (inputs[i].type || 'text').toLowerCase();
    if (t === 'text' || t === 'email' || t === 'tel') user = inputs[i];
  }
  var submit = Array.prototype.filter.call(scope.querySelectorAll('button[type=submit], input[type=submit], button:not([type])'), visible)[0];
  stats.username = user ? selectorFor(user) : null;
  stats.password = selectorFor(pw);
  stats.submit = submit ? selectorFor(submit) : null;
  return stats;
})()
'@

function Get-LoginFormSelector
{
    # Returns @{ username; password; submit } from config, filling gaps by auto-detection.
    # Returns $null when the page has no visible password field (e.g. already logged in).
    param (
        $LoginConfig,
        [switch]$Quiet
    )

    $detected = Invoke-BrowserScript -Expression $script:AutoDetectLoginJs
    if (-not $Quiet)
    {
        Write-Log -Message "Login page scan: $( $detected.passwordFields ) visible password field(s), $( $detected.visibleInputs ) visible input(s), $( $detected.forms ) form(s), $( $detected.iframes ) iframe(s)." -Level "DEBUG"
        if ($detected.passwordFields -eq 0 -and $detected.iframes -gt 0)
        {
            Write-Log -Message "No password field in the page itself, but it has iframes. The login form may be inside an iframe, which is not supported yet." -Level "DEBUG"
        }
    }

    $selectors = @{
        username = $LoginConfig.usernameSelector
        password = $LoginConfig.passwordSelector
        submit = $LoginConfig.submitSelector
    }
    $sources = @{ username = "config"; password = "config"; submit = "config" }

    if ($selectors.password)
    {
        if (-not (Test-BrowserElement -Selector $selectors.password))
        {
            if (-not $Quiet)
            {
                Write-Log -Message "Configured password field '$( $selectors.password )' is not visible." -Level "DEBUG"
            }
            return $null
        }
    }
    elseif ($detected.password)
    {
        $selectors.password = $detected.password
        $sources.password = "auto-detected"
    }
    else
    {
        return $null
    }
    if (-not $selectors.username -and $detected.username)
    {
        $selectors.username = $detected.username
        $sources.username = "auto-detected"
    }
    if (-not $selectors.submit -and $detected.submit)
    {
        $selectors.submit = $detected.submit
        $sources.submit = "auto-detected"
    }
    if (-not $selectors.username)
    {
        throw [TimesheetExtractor.ElementNotFoundException]::new("Could not find the username field on the login page. Set login.usernameSelector in config.json.")
    }
    foreach ($field in @('username', 'password', 'submit'))
    {
        $value = $selectors[$field]
        if (-not $value)
        {
            $value = "(none, will submit the form directly)"
        }
        $label = @{ username = "username field"; password = "password field"; submit = "submit button" }[$field]
        Write-Log -Message "Login $( $label ): $value [$( $sources[$field] )]" -Level "DEBUG"
    }
    return $selectors
}

function Get-LoginUrl
{
    # Finds the login page address in config. Accepted places, first match wins:
    # login.url, login.loginUrl, login.page.url, login.page (as text), app.loginUrl.
    param ($Config)

    $login = $Config.login
    $candidates = @()
    if ($login)
    {
        $candidates += , @('login.url', $login.url)
        $candidates += , @('login.loginUrl', $login.loginUrl)
        if ($login.page -is [string])
        {
            $candidates += , @('login.page', $login.page)
        }
        elseif ($login.page)
        {
            $candidates += , @('login.page.url', $login.page.url)
        }
    }
    if ($Config.app)
    {
        $candidates += , @('app.loginUrl', $Config.app.loginUrl)
    }

    foreach ($candidate in $candidates)
    {
        if ($candidate[1])
        {
            Write-Log -Message "Login URL taken from config '$( $candidate[0] )': $( $candidate[1] )" -Level "DEBUG"
            return [string]$candidate[1]
        }
    }
    throw [TimesheetExtractor.LoginFailedException]::new("No login URL in config.json. Put it in login.url.")
}

function Test-LoggedIn
{
    # $true when the configured "logged in" element is visible, or, without one,
    # when no password field is visible any more.
    param ($LoginConfig)
    if ($LoginConfig.loggedInSelector)
    {
        return (Test-BrowserElement -Selector $LoginConfig.loggedInSelector)
    }
    $hasPasswordField = Invoke-BrowserScript -Expression "Array.prototype.some.call(document.querySelectorAll('input[type=password]'), function(e){ return !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length); })"
    return (-not $hasPasswordField)
}

function Invoke-Login
{
    <#
    .SYNOPSIS
    Logs in to the timesheet web app.

    .DESCRIPTION
    Opens the login page. If the session from an earlier run is still valid
    (no login form), the login is skipped. Otherwise fills in the username and
    password, submits the form and waits until the login succeeds.

    Field selectors come from config.login; any that are empty are detected
    automatically. The browser window stays usable, so a user can finish an
    extra step such as MFA by hand within login.timeoutSec.

    Throws LoginFailedException when the login form is still shown, or the
    configured error element appears, after submitting.

    .PARAMETER Credentials
    SecureCredentials from Import-Credentials.

    .PARAMETER Config
    The whole configuration object (uses the login section; the URL is read by Get-LoginUrl).

    .OUTPUTS
    None

    .EXAMPLE
    Invoke-Login -Credentials (Import-Credentials) -Config $config
    #>
    param (
        [Parameter(Mandatory = $true)]
        # Not typed as [SecureCredentials]: that class lives in Secret-Manager.psm1 and is not
        # visible here. Anything with GetPlainUsername() and GetPlainPassword() works.
        $Credentials,

        [Parameter(Mandatory = $true)]
        $Config
    )

    $loginConfig = $Config.login
    $timeoutSec = 60
    if ($loginConfig.timeoutSec)
    {
        $timeoutSec = [int]$loginConfig.timeoutSec
    }
    $loginUrl = Get-LoginUrl -Config $Config
    Write-Log -Message "Logging in at $loginUrl" -Level "INFO"
    Open-BrowserUrl -Url $loginUrl

    # Single-page apps may draw the form a moment after "load"; give it a few seconds.
    $selectors = $null
    $formDeadline = (Get-Date).AddSeconds(10)
    $scan = 0
    while ((Get-Date) -lt $formDeadline)
    {
        $scan++
        # Log the page scan in detail the first time only, to keep the debug log readable.
        $selectors = Get-LoginFormSelector -LoginConfig $loginConfig -Quiet:($scan -gt 1)
        if ($selectors)
        {
            break
        }
        if ($loginConfig.loggedInSelector -and (Test-LoggedIn -LoginConfig $loginConfig))
        {
            break
        }
        # The site sent us somewhere else (e.g. /dashboard) and shows no password field:
        # a saved session logged us in, so there is no need to wait for a form.
        $currentUrl = Get-BrowserUrl
        if (-not $currentUrl.StartsWith($loginUrl, [System.StringComparison]::OrdinalIgnoreCase) -and (Test-LoggedIn -LoginConfig $loginConfig))
        {
            Write-Log -Message "Redirected from the login page to $currentUrl." -Level "DEBUG"
            break
        }
        if ($scan -eq 1)
        {
            Write-Log -Message "No login form yet; waiting up to 10 s for it to appear." -Level "DEBUG"
        }
        Start-Sleep -Milliseconds 500
    }

    if (-not $selectors)
    {
        if (Test-LoggedIn -LoginConfig $loginConfig)
        {
            Write-Log -Message "Already logged in (session from an earlier run)." -Level "INFO"
            return
        }
        throw [TimesheetExtractor.ElementNotFoundException]::new("No login form found on $( Get-BrowserUrl ). The page layout may have changed; check the login selectors in config.json.")
    }

    Write-Log -Message "Login form found." -Level "INFO"

    # The values themselves are never logged.
    Set-BrowserInputValue -Selector $selectors.username -Value $Credentials.GetPlainUsername()
    Write-Log -Message "Username entered." -Level "DEBUG"
    Set-BrowserInputValue -Selector $selectors.password -Value $Credentials.GetPlainPassword()
    Write-Log -Message "Password entered." -Level "DEBUG"

    if ($selectors.submit)
    {
        Write-Log -Message "Submitting by clicking the submit button." -Level "DEBUG"
        Invoke-BrowserClick -Selector $selectors.submit
    }
    else
    {
        # No button found: submit the password field's form like pressing Enter would.
        Write-Log -Message "No submit button found; submitting the form directly." -Level "DEBUG"
        Invoke-BrowserScript -Expression "(function(){ var e = document.querySelector($( ConvertTo-Json -InputObject $selectors.password -Compress )); var f = e && e.form; if (!f) return false; if (f.requestSubmit) f.requestSubmit(); else f.submit(); return true; })()" | Out-Null
    }
    Write-Log -Message "Login submitted, waiting for result (up to $timeoutSec s)." -Level "INFO"

    $deadline = (Get-Date).AddSeconds($timeoutSec)
    $lastUrl = ""
    $nextStatus = Get-Date
    Start-Sleep -Milliseconds 1000
    while ((Get-Date) -lt $deadline)
    {
        try
        {
            # Debug: report URL changes right away, and the page state every 5 seconds.
            $state = Invoke-BrowserScript -Expression "({ url: location.href, title: document.title, passwordVisible: Array.prototype.some.call(document.querySelectorAll('input[type=password]'), function(e){ return !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length); }) })"
            if ($state.url -ne $lastUrl)
            {
                Write-Log -Message "After submit, page is now $( $state.url ) (title: '$( $state.title )')" -Level "DEBUG"
                $lastUrl = $state.url
            }
            if ((Get-Date) -ge $nextStatus)
            {
                $left = [int]($deadline - (Get-Date)).TotalSeconds
                Write-Log -Message "Waiting for login result: password field visible = $( $state.passwordVisible ), $left s left." -Level "DEBUG"
                $nextStatus = (Get-Date).AddSeconds(5)
            }

            if ($loginConfig.errorSelector -and (Test-BrowserElement -Selector $loginConfig.errorSelector))
            {
                $message = Invoke-BrowserScript -Expression "(function(){ var e = document.querySelector($( ConvertTo-Json -InputObject $loginConfig.errorSelector -Compress )); return e ? e.innerText.trim() : ''; })()"
                throw [TimesheetExtractor.LoginFailedException]::new("The site rejected the login: $message")
            }
            if (Test-LoggedIn -LoginConfig $loginConfig)
            {
                Write-Log -Message "Login successful. Now on $( Get-BrowserUrl )" -Level "INFO"
                return
            }
        }
        catch [TimesheetExtractor.BrowserException]
        {
            # The page is being replaced by the next one; check again shortly.
            Write-Log -Message "Waiting after login: $( $_.Exception.Message )" -Level "DEBUG"
        }
        Start-Sleep -Milliseconds 500
    }
    throw [TimesheetExtractor.LoginFailedException]::new("Still on the login page $timeoutSec s after submitting. The username or password is probably wrong.")
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Invoke-Login'
)
