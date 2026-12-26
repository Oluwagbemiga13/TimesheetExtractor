# ErrorHelp.psm1 - turns an error into a short, plain message for the user: what went wrong
# and what to do about it, shown in red at the end of a failed run.
#
# The messages are matched on the text of the error that the other modules throw, so when a
# throw message changes there, the pattern here has to change too. Anything that matches no
# pattern gets a general message that asks for a detailed log.

Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

function Get-ErrorHelp
{
    <#
    .SYNOPSIS
    Returns a plain-language title and the steps to fix a given error.

    .PARAMETER Message
    The error message (the exception's Message).

    .PARAMETER SiteUrl
    The timesheet website's address, used in the advice. Optional.

    .OUTPUTS
    PSCustomObject with Title (string) and Steps (string[]).

    .EXAMPLE
    $help = Get-ErrorHelp -Message $_.Exception.Message -SiteUrl "https://timesheets.example.com"
    #>
    param (
        [string]$Message,
        [string]$SiteUrl
    )

    $site = "the timesheet website"
    if ($SiteUrl)
    {
        $site = $SiteUrl
    }
    $isMac = (Get-Platform) -eq 'MacOS'
    $detailedLauncher = "Create Timesheet (detailed log).cmd"
    if ($isMac)
    {
        $detailedLauncher = "Create Timesheet (detailed log).command"
    }
    $sendLog = "If it keeps happening, double-click '$detailedLauncher', and send the log file named below to the person who gave you this program."

    $title = $null
    $steps = @()
    switch -Regex ($Message)
    {
        'username or password'
        {
            $title = "The website did not accept your email or password."
            $steps = @(
                "Open $site in your web browser and sign in, to check that your email and password are right.",
                "Run the program again. When it asks 'Enter username and password again?', type Y, press Enter, and type them again."
            )
            break
        }
        'Too many sign-in attempts'
        {
            $title = "The website has blocked sign-in for a while, after too many attempts."
            $steps = @(
                "Wait 15 minutes, then run the program again.",
                "If you are not sure about your password, reset it on $site first."
            )
            break
        }
        'authenticator code'
        {
            $title = "Too many wrong codes from the authenticator app."
            $steps = @(
                "Wait 15 minutes, then run the program again.",
                "Type the code that the app shows at that moment. Each code works for only about 30 seconds."
            )
            break
        }
        'set up an authenticator app'
        {
            $title = "Your account needs an authenticator app first."
            $steps = @(
                "Open $site in your web browser, sign in, and finish setting up the authenticator app.",
                "Then run the program again."
            )
            break
        }
        'Could not reach'
        {
            $title = "The program could not connect to the timesheet website."
            $steps = @(
                "Check that you are connected to the internet: open $site in your web browser.",
                "If the website is slow or down, try again in a few minutes.",
                "If the website opens in the browser but the program still cannot connect, a company network, firewall or VPN may be blocking it. Try another network, such as your home Wi-Fi, or ask your IT support."
            )
            break
        }
        'refused the API call'
        {
            $title = "The website ended the session while the hours were being downloaded."
            $steps = @(
                "Run the program again.",
                $sendLog
            )
            break
        }
        'sign-in token|did not start a session|user id|valid JSON|API call failed|answered with status'
        {
            $title = "The timesheet website answered in a way the program did not expect."
            $steps = @(
                "Check that $site works in your web browser, then try again in a few minutes.",
                "The website may have been updated. $sendLog"
            )
            break
        }
        'open in another program'
        {
            $title = "The timesheet file is open in Excel (or another program)."
            $steps = @(
                "Close the timesheet in Excel. If Excel is not open, restart the computer.",
                "Run the program again."
            )
            break
        }
        'No permission to write'
        {
            $title = "The program is not allowed to save the timesheet file."
            $steps = @(
                "Make sure the program folder was extracted from the ZIP file and is in your Documents folder, not inside the ZIP or in Downloads.",
                "If a timesheet with the same name in the 'timesheets' folder is marked read-only, delete it.",
                "Run the program again."
            )
            break
        }
        'only has room for'
        {
            $title = "There are more entries in this pay period than rows in your spreadsheet."
            $steps = @(
                "Ask the person who gave you this program to add rows to the spreadsheet and set excel.lastRow in config.json.",
                "Until then, enter the remaining days by hand."
            )
            break
        }
        'no sheet named|Not an existing .xlsx|No timesheet template chosen'
        {
            if ($Message -match 'no sheet named')
            {
                $title = "The spreadsheet you chose does not look like the timesheet template."
            }
            elseif ($Message -match 'No timesheet template chosen')
            {
                $title = "No spreadsheet was chosen."
            }
            else
            {
                $title = "The file you chose is not an Excel (.xlsx) spreadsheet."
            }
            $steps = @(
                "Open the 'config' folder inside the program folder and delete the file 'user-settings.json', if it is there.",
                "Run the program again. A window opens: choose your own timesheet .xlsx file and click Open."
            )
            break
        }
        'ImportExcel'
        {
            $title = "Part of the program is missing (the 'lib' folder)."
            $steps = @(
                "Download the program again and extract the whole ZIP file.",
                "Run the program from the new folder."
            )
            break
        }
        'Keychain'
        {
            $title = "Your login could not be saved in the Mac's Keychain."
            $steps = @(
                "Run the program again. If a window asks for your Mac password, type it and click Always Allow.",
                $sendLog
            )
            break
        }
        'Configuration file not found|Failed to load configuration|api\.baseUrl is missing'
        {
            $title = "The settings file (config.json) is missing or damaged."
            $steps = @(
                "Open the 'config' folder inside the program folder and delete the file 'config.json'. The program makes a new one.",
                "Run the program again."
            )
            break
        }
        '-Year, -Month and -Half'
        {
            $title = "The options -Year, -Month and -Half must be used together."
            $steps = @(
                "Give all three, for example: -Year 2026 -Month 12 -Half 1. Or leave all three out to choose from the menu."
            )
            break
        }
    }

    if (-not $title)
    {
        $title = "Something went wrong that the program did not expect."
        $steps = @(
            "Run the program again.",
            $sendLog
        )
    }
    return [PSCustomObject]@{
        Title = $title
        Steps = $steps
    }
}

function Format-WrappedText
{
    # Splits text into lines of at most $Width characters, breaking at spaces.
    param (
        [string]$Text,
        [int]$Width
    )
    $lines = [System.Collections.Generic.List[string]]::new()
    $current = ""
    foreach ($word in ($Text -split ' '))
    {
        if ($current -and ($current.Length + 1 + $word.Length) -gt $Width)
        {
            $lines.Add($current)
            $current = $word
        }
        elseif ($current)
        {
            $current = "$current $word"
        }
        else
        {
            $current = $word
        }
    }
    if ($current)
    {
        $lines.Add($current)
    }
    return $lines
}

function Show-ErrorMessage
{
    <#
    .SYNOPSIS
    Shows a red box that says what went wrong and how to fix it.

    .DESCRIPTION
    Uses Get-ErrorHelp for the plain-language text. The original error text and the
    log file's location are shown underneath, for whoever helps the user.
    Works the same in Windows PowerShell 5.1 and PowerShell 7, on Windows and macOS.

    .PARAMETER Message
    The error message (the exception's Message).

    .PARAMETER SiteUrl
    The timesheet website's address, used in the advice. Optional.

    .EXAMPLE
    Show-ErrorMessage -Message $_.Exception.Message -SiteUrl $baseUrl
    #>
    param (
        [string]$Message,
        [string]$SiteUrl
    )

    $help = Get-ErrorHelp -Message $Message -SiteUrl $SiteUrl
    $line = "=" * 64
    $width = 60

    Write-Host ""
    Write-Host $line -ForegroundColor Red
    Write-Host "  PROBLEM: the timesheet was not created." -ForegroundColor Red
    Write-Host $line -ForegroundColor Red
    Write-Host ""
    foreach ($text in (Format-WrappedText -Text $help.Title -Width ($width + 2)))
    {
        Write-Host "  $text" -ForegroundColor Red
    }
    Write-Host ""
    Write-Host "  What to do:" -ForegroundColor Yellow
    $number = 0
    foreach ($step in $help.Steps)
    {
        $number++
        $prefix = "  $number. "
        foreach ($text in (Format-WrappedText -Text $step -Width $width))
        {
            Write-Host "$prefix$text"
            $prefix = "     "
        }
    }
    Write-Host ""
    Write-Host "  Details (for support):" -ForegroundColor DarkGray
    foreach ($text in (Format-WrappedText -Text $Message -Width $width))
    {
        Write-Host "    $text" -ForegroundColor DarkGray
    }
    $logFile = Get-LogFilePath
    if ($logFile)
    {
        Write-Host "  Log file:" -ForegroundColor DarkGray
        Write-Host "    $logFile" -ForegroundColor DarkGray
    }
    Write-Host $line -ForegroundColor Red
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-ErrorHelp',
    'Show-ErrorMessage'
)
