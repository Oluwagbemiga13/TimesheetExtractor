# Start-Extractor.ps1 - entry point. Non-developers start it with "Create Timesheet.cmd" (double-click).
#
# Flow: choose template and pay period -> Login -> Navigate -> Extract (API) -> WriteToExcel.
# Each step is its own module.
#
# Examples:
#   .\Start-Extractor.ps1                                 # asks which pay period
#   .\Start-Extractor.ps1 -Year 2026 -Month 12 -Half 1    # no questions (e.g. scheduled task)
#   .\Start-Extractor.ps1 -ChangeTemplate                 # pick a different Excel template
#
# PowerShell notes:
# - Modules are loaded with Import-Module and $PSScriptRoot (this script's folder), which works
#   the same on 5.1 and 7. -Force reloads them, so edits are picked up when you run the script
#   again in the same console.
# - Works on Windows PowerShell 5.1 and PowerShell 7.x.

param (
    # Log everything (DEBUG level) for this run, whatever config.json says.
    # "Create Timesheet (detailed log).cmd" passes this switch.
    [switch]$DebugLog,

    # Ask for the username and password again, even if they are saved.
    [switch]$ResetCredentials,

    # Leave Edge open at the end (handy while working out selectors and the click path).
    [switch]$KeepBrowserOpen,

    # Choose the Excel template again instead of using the saved one.
    [switch]$ChangeTemplate,

    # Pay period without the menu: all three must be given (Half: 1 = 1st-15th, 2 = 16th-end).
    [int]$Year,
    [int]$Month,
    [int]$Half
)

# Files downloaded or unzipped from the internet are "blocked" by Windows; .NET then refuses to
# load lib\ImportExcel\EPPlus.dll. Unblock-File removes that mark from the program's own files
# (Windows only; elsewhere the command does not exist and this is skipped).
if (Get-Command -Name Unblock-File -ErrorAction SilentlyContinue)
{
    foreach ($folder in @('modules', 'lib'))
    {
        Get-ChildItem -Path (Join-Path $PSScriptRoot $folder) -Recurse -File -ErrorAction SilentlyContinue |
            Unblock-File -ErrorAction SilentlyContinue
    }
    Get-ChildItem -Path (Join-Path $PSScriptRoot '*') -File -Include 'Start-Extractor.ps1', '*.cmd' |
        Unblock-File -ErrorAction SilentlyContinue
}

# Load order matters: each module imports the ones it needs, already loaded here.
foreach ($moduleName in @('Paths', 'Logger', 'Errors', 'Config', 'UserSettings', 'Period', 'Secret-Manager', 'BrowserHandler', 'Login', 'Navigation', 'Extraction', 'ExcelWriter'))
{
    Import-Module (Join-Path (Join-Path $PSScriptRoot "modules") "$moduleName.psm1") -Force
}

# Make non-terminating errors stop the script so they end up in the catch block below.
$ErrorActionPreference = 'Stop'

$exitCode = 0
try
{
    if ($DebugLog)
    {
        # Re-create the logger at DEBUG level before anything else is logged.
        New-Logger -LogLevel "DEBUG"
    }
    Write-Log -Message "=== Timesheet extractor started (PowerShell $( $PSVersionTable.PSVersion )) ===" -Level "INFO"
    Write-Log -Message "PowerShell edition: $( $PSVersionTable.PSEdition ), OS: $( [Environment]::OSVersion.VersionString ), 64-bit process: $( [Environment]::Is64BitProcess )" -Level "DEBUG"
    Write-Log -Message "Project folder: $( Get-ProjectRoot ), started from: $( Get-Location )" -Level "DEBUG"
    # config.json holds each user's own settings and is not kept in Git. On a fresh copy,
    # create it from the example, which already has the website addresses filled in.
    $configFile = Resolve-ProjectPath -Path (Join-Path "config" "config.json")
    if (-not (Test-Path -LiteralPath $configFile))
    {
        Copy-Item -LiteralPath (Resolve-ProjectPath -Path (Join-Path "config" "config.json.example")) -Destination $configFile
        Write-Log -Message "Created settings file from the example: $configFile" -Level "INFO"
    }
    $config = Import-Config
    # The config holds no secrets (those are in secret.json), so it is safe to log.
    Write-Log -Message "Configuration: $( ConvertTo-Json -InputObject $config -Depth 10 -Compress )" -Level "DEBUG"

    $secretFile = "config/secret.json"
    if ($config.credentials -and $config.credentials.file)
    {
        $secretFile = $config.credentials.file
    }
    $appName = "the timesheet website"
    if ($config.app.name)
    {
        $appName = $config.app.name
    }

    # --- 0. Template and pay period first, so the user answers everything up front. ---
    $templatePath = Get-TemplatePath -Change:$ChangeTemplate

    $firstHalfEndDay = 15
    if ($config.period -and $config.period.firstHalfEndDay)
    {
        $firstHalfEndDay = [int]$config.period.firstHalfEndDay
    }
    if ($Year -and $Month -and $Half)
    {
        $period = Get-PayPeriod -Year $Year -Month $Month -Half $Half -FirstHalfEndDay $firstHalfEndDay
        Write-Log -Message "Pay period from parameters: $( $period.Description )" -Level "INFO"
    }
    else
    {
        $period = Select-PayPeriod -FirstHalfEndDay $firstHalfEndDay
    }

    $credentials = Import-Credentials -RelativeFilePath $secretFile -Purpose $appName -New:$ResetCredentials

    Start-Browser -Config $config.browser

    # --- 1. Login. On a rejected login, offer to type the credentials again once. ---
    try
    {
        Invoke-Login -Credentials $credentials -Config $config
    }
    catch [TimesheetExtractor.LoginFailedException]
    {
        $loginError = $_
        Write-Log -Message $loginError.Exception.Message -Level "ERROR"
        Save-BrowserDiagnostic -Name "login-failed"
        $answer = "n"
        try
        {
            $answer = Read-Host "Login failed. Enter username and password again? (Y/N)"
        }
        catch
        {
            # No console to ask on, e.g. started by a scheduled task: just report the failure.
            Write-Log -Message "Cannot ask for new credentials here (non-interactive run)." -Level "WARN"
        }
        if ($answer -notmatch '^(y|yes)$')
        {
            throw $loginError
        }
        $credentials = Import-Credentials -RelativeFilePath $secretFile -Purpose $appName -New
        Invoke-Login -Credentials $credentials -Config $config
    }

    # --- 2. Navigate to the timesheet page (its own API calls tell us the user id). ---
    $steps = @($config.navigation.steps | Where-Object { $_ })
    if ($steps.Count -gt 0)
    {
        Invoke-NavigateToTimesheet -Config $config
    }
    foreach ($request in @(Get-BrowserJsonRequest | Sort-Object -Property Url -Unique))
    {
        Write-Log -Message "JSON response seen: $( $request.Status ) $( $request.Url )" -Level "DEBUG"
    }

    # --- 3. Extract: timesheet days and project names from the API. ---
    $days = Get-TimesheetDay -Period $period -Config $config
    $rows = ConvertTo-TimesheetRow -Days $days
    $projectNames = Get-ProjectName -Config $config

    # --- 4. WriteToExcel: fill a copy of the template. ---
    $outputPath = Write-TimesheetExcel -TemplatePath $templatePath -Period $period -Rows $rows -ProjectNames $projectNames -Config $config.excel
    Write-Host ""
    Write-Host "Done. Your timesheet for $( $period.Description ) is here:"
    Write-Host "  $outputPath"
    if ($rows.Count -eq 0)
    {
        Write-Log -Message "No timesheet entries found for $( $period.Description )." -Level "WARN"
    }

    Write-Log -Message "=== Finished ===" -Level "INFO"
}
catch
{
    $exitCode = 1
    # $_ is the ErrorRecord; .Exception the underlying .NET exception (our typed ones included).
    $kind = $_.Exception.GetType().Name
    Write-Log -Message "$( $kind ): $( $_.Exception.Message )" -Level "ERROR"
    Write-Log -Message "Details: $( $_.ScriptStackTrace )" -Level "DEBUG"
    # A screenshot and the page HTML help to see what went wrong (e.g. a changed page layout).
    # (Already saved for a rejected login.)
    if ($_.Exception -isnot [TimesheetExtractor.LoginFailedException])
    {
        Save-BrowserDiagnostic -Name "error"
    }
}
finally
{
    if (-not $KeepBrowserOpen)
    {
        Stop-Browser
    }
}
exit $exitCode
