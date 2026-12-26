# Start-Extractor.ps1 - entry point. Non-developers start it with a double-click on
# "Create Timesheet.cmd" (Windows) or "Create Timesheet.command" (Mac).
#
# Flow: choose template and pay period -> sign in -> download (API) -> write Excel.
# Each step is its own module in .\modules.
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
# - Works on Windows PowerShell 5.1 and PowerShell 7.x on Windows, and on PowerShell 7.x on macOS.
#   Differences between the systems are handled in the modules (see Get-Platform in Paths.psm1).

param (
    # Log everything (DEBUG level) for this run, whatever config.json says.
    # "Create Timesheet (detailed log)" passes this switch.
    [switch]$DebugLog,

    # Ask for the username and password again, even if they are saved.
    [switch]$ResetCredentials,

    # Choose the Excel template again instead of using the saved one.
    [switch]$ChangeTemplate,

    # Pay period without the menu: all three must be given (Half: 1 = 1st-15th, 2 = 16th-end).
    [int]$Year,
    [int]$Month,
    [int]$Half,

    # Do not open the folder with the finished timesheet at the end (e.g. for a scheduled task).
    [switch]$NoOpenFolder,

    # Do not look for a newer version on GitHub this time.
    [switch]$SkipUpdateCheck,

    # Replace the timesheet for this period without asking, if it already exists
    # (it is overwritten, so changes made to it by hand are lost).
    [switch]$ReplaceExisting
)

# Files downloaded or unzipped from the internet are marked as such: "blocked" on Windows, where
# .NET then refuses to load lib\ImportExcel\EPPlus.dll, and "quarantined" on macOS. Unblock-File
# removes that mark from the program's own files (on macOS it removes the quarantine attribute).
# Linux has no such mark; there Unblock-File exists but only reports an error, so it is skipped.
# ($IsLinux does not exist in Windows PowerShell 5.1 and is then $null, i.e. false.)
if (-not $IsLinux -and (Get-Command -Name Unblock-File -ErrorAction SilentlyContinue))
{
    foreach ($folder in @('modules', 'lib'))
    {
        Get-ChildItem -Path (Join-Path $PSScriptRoot $folder) -Recurse -File -ErrorAction SilentlyContinue |
            Unblock-File -ErrorAction SilentlyContinue
    }
    Get-ChildItem -Path (Join-Path $PSScriptRoot '*') -File -Include 'Start-Extractor.ps1', '*.cmd', '*.command' |
        Unblock-File -ErrorAction SilentlyContinue
}

# Load order matters: each module imports the ones it needs, already loaded here.
foreach ($moduleName in @('Paths', 'Logger', 'Errors', 'ErrorHelp', 'Config', 'UserSettings', 'Period', 'Secret-Manager', 'WebSession', 'Extraction', 'ExcelWriter', 'Review', 'Updater'))
{
    Import-Module (Join-Path (Join-Path $PSScriptRoot "modules") "$moduleName.psm1") -Force
}

# Make non-terminating errors stop the script so they end up in the catch block below.
$ErrorActionPreference = 'Stop'

function Show-FinishedMessage
{
    # The last thing a user sees: a clear, green "done" box that says in plain words where the
    # finished spreadsheet is, and opens that folder (Explorer on Windows, Finder on a Mac)
    # with the file selected. -ForegroundColor works the same on Windows and macOS, in
    # Windows PowerShell 5.1 and PowerShell 7.
    param (
        [string]$Path,
        $Period,
        [int]$RowCount,
        $Review,
        [switch]$OpenFolder
    )
    $line = '=' * 64
    $folder = Split-Path -Path $Path -Parent
    $fileName = Split-Path -Path $Path -Leaf
    $platform = Get-Platform
    $fileManager = 'folder window'
    if ($platform -eq 'Windows')
    {
        $fileManager = 'File Explorer window'
    }
    elseif ($platform -eq 'MacOS')
    {
        $fileManager = 'Finder window'
    }

    Write-Host ""
    Write-Host $line -ForegroundColor Green
    Write-Host "  DONE! Your timesheet is ready." -ForegroundColor Green
    Write-Host $line -ForegroundColor Green
    Write-Host ""
    Write-Host "  Pay period : $( $Period.Description )"
    Write-Host "  Entries    : $RowCount"
    if ($Review -and $RowCount -gt 0)
    {
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $dayWord = 'days'
        if ($Review.DaysWorked -eq 1)
        {
            $dayWord = 'day'
        }
        Write-Host "  Total hours: $( $Review.TotalHours.ToString('0.##', $inv) ) on $( $Review.DaysWorked ) $dayWord"
    }
    Write-Host "  File name  : $fileName"
    Write-Host "  Saved in   : $folder"
    Write-Host ""
    if ($Review -and $RowCount -gt 0)
    {
        Show-TimesheetReview -Review $Review
    }
    if ($RowCount -eq 0)
    {
        Write-Host "  No hours were found in the timesheet app for this pay period," -ForegroundColor Yellow
        Write-Host "  so the spreadsheet has no entries. Check that you picked the right period." -ForegroundColor Yellow
        Write-Host ""
        Write-Log -Message "No timesheet entries found for $( $Period.Description )." -Level "WARN"
    }

    $opened = $false
    if ($OpenFolder)
    {
        try
        {
            if ($platform -eq 'Windows')
            {
                # Opens Explorer with the new file already selected.
                Start-Process -FilePath 'explorer.exe' -ArgumentList "/select,`"$Path`""
                $opened = $true
            }
            elseif ($platform -eq 'MacOS')
            {
                # 'open -R' shows the file in Finder ("reveal").
                & open -R $Path
                $opened = ($LASTEXITCODE -eq 0)
            }
        }
        catch
        {
            Write-Log -Message "Could not open the folder: $( $_.Exception.Message )" -Level "DEBUG"
        }
    }
    if ($opened)
    {
        Write-Host "  A $fileManager has opened with your new timesheet selected."
        Write-Host "  Double-click it to open it."
    }
    else
    {
        Write-Host "  To find it, open the 'timesheets' folder inside the program folder,"
        Write-Host "  or copy the 'Saved in' path above."
    }
    Write-Host "  Please check the times and projects before you hand it in."
    Write-Host ""
    Write-Host $line -ForegroundColor Green
}

function Confirm-ReplaceTimesheet
{
    # Asks whether an existing timesheet may be replaced. Default (Enter, or no console) is No.
    param ([System.IO.FileInfo]$File)
    $changed = $File.LastWriteTime.ToString('d/M/yyyy HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
    $line = '=' * 64
    Write-Host ""
    Write-Host $line -ForegroundColor DarkYellow
    Write-Host "  This timesheet already exists:" -ForegroundColor Yellow
    Write-Host "    $( $File.Name )" -ForegroundColor Yellow
    Write-Host "    (last changed $changed)" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  Y: make it again with the latest hours. The current file is"
    Write-Host "     overwritten, and any changes you made to it by hand are lost."
    Write-Host "  N: stop, and keep the current file exactly as it is."
    Write-Host $line -ForegroundColor DarkYellow
    $answer = $null
    try
    {
        $answer = Read-Host "  Replace it? (Y/N) [N]"
    }
    catch
    {
        Write-Log -Message "Cannot ask whether to replace the timesheet (non-interactive run); keeping it." -Level "WARN"
    }
    return ($null -ne $answer -and ([string]$answer).Trim() -match '^(y|yes)$')
}

$exitCode = 0
$web = $null
$baseUrl = $null
try
{
    if ($DebugLog)
    {
        # Re-create the logger at DEBUG level before anything else is logged.
        New-Logger -LogLevel "DEBUG"
    }
    Write-Log -Message "=== Timesheet extractor started (PowerShell $( $PSVersionTable.PSVersion )) ===" -Level "INFO"
    Write-Log -Message "PowerShell edition: $( $PSVersionTable.PSEdition ), OS: $( Get-Platform ) $( [Environment]::OSVersion.VersionString ), 64-bit process: $( [Environment]::Is64BitProcess )" -Level "DEBUG"
    Write-Log -Message "Project folder: $( Get-ProjectRoot ), started from: $( Get-Location )" -Level "DEBUG"

    # config.json holds each user's own settings and is not kept in Git. On a fresh copy,
    # create it from the example, which already has the website address filled in.
    $configFile = Resolve-ProjectPath -Path (Join-Path "config" "config.json")
    if (-not (Test-Path -LiteralPath $configFile))
    {
        Copy-Item -LiteralPath (Resolve-ProjectPath -Path (Join-Path "config" "config.json.example")) -Destination $configFile
        Write-Log -Message "Created settings file from the example: $configFile" -Level "INFO"
    }
    $config = Import-Config
    # The config holds no secrets (those are in secret.json or the Keychain), so it is safe to log.
    Write-Log -Message "Configuration: $( ConvertTo-Json -InputObject $config -Depth 10 -Compress )" -Level "DEBUG"

    # --- 0. Newer version on GitHub? Asks first; silent when offline. After an update, the new
    # version is started in a fresh PowerShell (so its modules load cleanly) with the same options.
    $version = Get-VersionInfo
    if ($version)
    {
        Write-Log -Message "Program version $( $version.version )" -Level "INFO"
    }
    $updateResult = "None"
    if (-not $SkipUpdateCheck)
    {
        $updateResult = Invoke-UpdateCheck -Config $config
    }
    if ($updateResult -eq "Quit")
    {
        Write-Log -Message "=== Stopped at the user's request ===" -Level "INFO"
        exit 0
    }
    if ($updateResult -eq "Updated")
    {
        $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $PSScriptRoot 'Start-Extractor.ps1'), '-SkipUpdateCheck')
        foreach ($name in $PSBoundParameters.Keys)
        {
            $value = $PSBoundParameters[$name]
            if ($name -eq 'SkipUpdateCheck')
            {
                continue
            }
            if ($value -is [System.Management.Automation.SwitchParameter])
            {
                if ($value.IsPresent)
                {
                    $arguments += "-$name"
                }
            }
            else
            {
                $arguments += @("-$name", [string]$value)
            }
        }
        Write-Host "Starting the new version..."
        Write-Host ""
        & (Get-Process -Id $PID).Path @arguments
        exit $LASTEXITCODE
    }

    if ($config.api -and $config.api.baseUrl)
    {
        $baseUrl = [string]$config.api.baseUrl
    }
    if (-not $baseUrl)
    {
        throw "api.baseUrl is missing in config.json (the website's address, e.g. https://timesheets.example.com)."
    }
    $timeoutSec = 30
    if ($config.api -and $config.api.timeoutSec)
    {
        $timeoutSec = [int]$config.api.timeoutSec
    }
    $secretFile = "config/secret.json"
    if ($config.credentials -and $config.credentials.file)
    {
        $secretFile = $config.credentials.file
    }
    $appName = "the timesheet website"
    if ($config.app -and $config.app.name)
    {
        $appName = $config.app.name
    }
    $firstHalfEndDay = 15
    if ($config.period -and $config.period.firstHalfEndDay)
    {
        $firstHalfEndDay = [int]$config.period.firstHalfEndDay
    }

    # --- 1. Template, pay period and login first, so the user answers everything up front. ---
    # A file that is not the timesheet template (missing sheet, wrong type) is explained and
    # the user simply chooses again, also when it was saved on an earlier run.
    $templatePath = Get-TemplatePath -Change:$ChangeTemplate -Validate {
        param ($candidate)
        Test-TimesheetTemplate -Path $candidate -Config $config.excel
    }

    if ($Year -or $Month -or $Half)
    {
        if (-not ($Year -and $Month -and $Half))
        {
            throw "-Year, -Month and -Half must be given together, e.g. -Year 2026 -Month 12 -Half 1."
        }
        $period = Get-PayPeriod -Year $Year -Month $Month -Half $Half -FirstHalfEndDay $firstHalfEndDay
        Write-Log -Message "Pay period from parameters: $( $period.Description )" -Level "INFO"
    }
    else
    {
        $period = Select-PayPeriod -FirstHalfEndDay $firstHalfEndDay
    }

    # Already made for this period? It may have been corrected by hand, so ask before replacing
    # it. On Yes it is overwritten (only once the new one is complete); on No it is left as it is.
    $existing = Get-ExistingTimesheet -TemplatePath $templatePath -Period $period -Config $config.excel
    if ($existing -and -not $ReplaceExisting)
    {
        if (-not (Confirm-ReplaceTimesheet -File $existing))
        {
            Write-Log -Message "Existing timesheet kept, nothing changed: $( $existing.FullName )" -Level "INFO"
            Write-Host ""
            Write-Host "  Nothing was changed. Your timesheet is still here:" -ForegroundColor Green
            Write-Host "  $( $existing.FullName )"
            Write-Host ""
            exit 0
        }
    }

    $credentials = Import-Credentials -RelativeFilePath $secretFile -Purpose $appName -New:$ResetCredentials

    # --- 2. Sign in. When the password is rejected, offer to type the login again, once. ---
    $web = New-WebSession -BaseUrl $baseUrl -TimeoutSec $timeoutSec
    $sessionInfo = $null
    $loginAttempt = 0
    while (-not $sessionInfo)
    {
        $loginAttempt++
        try
        {
            $sessionInfo = Invoke-WebLogin -Session $web -Credentials $credentials
        }
        catch [TimesheetExtractor.LoginFailedException]
        {
            $loginError = $_
            Write-Log -Message $loginError.Exception.Message -Level "ERROR" -NoConsole
            # Only when the password itself was rejected, and only once: repeated attempts
            # lock the account for 15 minutes.
            if ($loginAttempt -gt 1 -or $loginError.Exception.Message -notmatch 'username or password')
            {
                throw $loginError
            }
            Write-Host ""
            Write-Host "The website did not accept your email or password." -ForegroundColor Red
            $answer = "n"
            try
            {
                $answer = Read-Host "Enter username and password again? (Y/N)"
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
        }
    }

    # --- 3. Download: timesheet days and project names from the API. ---
    $days = Get-TimesheetDay -Period $period -Config $config -Session $web -SessionInfo $sessionInfo
    $rows = ConvertTo-TimesheetRow -Days $days
    $projectNames = Get-ProjectName -Config $config -Session $web

    # --- 4. Write a copy of the template, then tell the user where it is. ---
    $outputPath = Write-TimesheetExcel -TemplatePath $templatePath -Period $period -Rows $rows -ProjectNames $projectNames -Config $config.excel
    # Quick check of totals and odd entries, shown in the DONE box. It must never stop a run
    # that has already written the spreadsheet.
    $review = $null
    try
    {
        $review = Get-TimesheetReview -Rows $rows -Period $period -ProjectNames $projectNames
    }
    catch
    {
        Write-Log -Message "Quick check skipped: $( $_.Exception.Message )" -Level "WARN"
    }
    Show-FinishedMessage -Path $outputPath -Period $period -RowCount $rows.Count -Review $review -OpenFolder:(-not $NoOpenFolder)

    Write-Log -Message "=== Finished ===" -Level "INFO"
}
catch
{
    $exitCode = 1
    # $_ is the ErrorRecord; .Exception the underlying .NET exception (our typed ones included).
    # Into the log file only: the user gets the same error, explained, in the red box below.
    Write-Log -Message "$( $_.Exception.GetType().Name ): $( $_.Exception.Message )" -Level "ERROR" -NoConsole
    Write-Log -Message "Details: $( $_.ScriptStackTrace )" -Level "DEBUG"
    Show-ErrorMessage -Message $_.Exception.Message -SiteUrl $baseUrl
}
finally
{
    Close-WebSession -Session $web
}
exit $exitCode
