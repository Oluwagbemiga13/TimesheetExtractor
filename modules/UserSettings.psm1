# UserSettings.psm1 - per-user choices that are not shared config, such as the path of the
# user's own Excel template. Stored in config/user-settings.json (kept out of git), so every
# colleague who copies the folder makes their own choice on the first run.

Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

$script:SettingsPath = Resolve-ProjectPath -Path "config/user-settings.json"

function Get-UserSetting
{
    <#
    .SYNOPSIS
    Returns all saved per-user settings (empty object if none yet).

    .OUTPUTS
    PSCustomObject
    #>
    if (Test-Path $script:SettingsPath)
    {
        try
        {
            return (Get-Content -Path $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json)
        }
        catch
        {
            Write-Log -Message "Could not read $( $script:SettingsPath ): $( $_.Exception.Message ). Starting with empty settings." -Level "WARN"
        }
    }
    return [PSCustomObject]@{}
}

function Set-UserSetting
{
    <#
    .SYNOPSIS
    Saves one per-user setting.

    .PARAMETER Name
    Setting name, e.g. "templatePath".

    .PARAMETER Value
    The value to store.

    .EXAMPLE
    Set-UserSetting -Name "templatePath" -Value "C:\Timesheets\Template.xlsx"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $true)]
        $Value
    )
    $settings = Get-UserSetting
    # Add-Member -Force adds the property or replaces an existing one.
    $settings | Add-Member -NotePropertyName $Name -NotePropertyValue $Value -Force
    New-Item -Path (Split-Path $script:SettingsPath -Parent) -ItemType Directory -Force | Out-Null
    Set-Content -Path $script:SettingsPath -Value (ConvertTo-Json -InputObject $settings -Depth 5) -Encoding UTF8
    Write-Log -Message "Saved setting '$Name' to $( $script:SettingsPath )" -Level "DEBUG"
}

function Show-MacOpenFileDialog
{
    # macOS: the standard Finder "Choose a file" window, through AppleScript (osascript ships
    # with every Mac). Returns $null when the user clicks Cancel.
    param (
        [string]$Title = "Select a file",
        [string]$Extension = "xlsx"
    )
    # Quotes and backslashes would end the AppleScript string early.
    $prompt = $Title.Replace('\', '').Replace('"', "'")
    $script = "POSIX path of (choose file with prompt `"$prompt`" of type {`"$Extension`"} default location (path to documents folder))"
    $result = & osascript -e $script 2>&1
    if ($LASTEXITCODE -ne 0)
    {
        # Exit code 1 with error -128 means "User canceled".
        if (($result -join ' ') -match '-128')
        {
            return $null
        }
        throw "The file window could not be shown: $( $result -join ' ' )"
    }
    return ([string]($result | Select-Object -First 1)).Trim()
}

function Show-OpenFileDialog
{
    <#
    .SYNOPSIS
    Shows the standard "Open file" window and returns the chosen path.

    .DESCRIPTION
    On macOS the Finder window is used (Show-MacOpenFileDialog); the rest of
    this description is about Windows. Windows Forms dialogs need a single-threaded apartment (STA) thread.
    Windows PowerShell 5.1 runs STA by default; PowerShell 7 may not, so then
    the dialog runs in a separate STA runspace. Returns $null when cancelled.

    .PARAMETER Title
    Window title.

    .PARAMETER Filter
    File type filter, e.g. "Excel files (*.xlsx)|*.xlsx".

    .PARAMETER InitialDirectory
    Folder the window opens in.

    .OUTPUTS
    System.String or $null
    #>
    param (
        [string]$Title = "Select a file",
        [string]$Filter = "All files (*.*)|*.*",
        [string]$InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    )

    if ((Get-Platform) -eq 'MacOS')
    {
        # The Windows-style filter "Name (*.xlsx)|*.xlsx" -> "xlsx".
        $extension = 'xlsx'
        $m = [regex]::Match($Filter, '\*\.([A-Za-z0-9]+)')
        if ($m.Success)
        {
            $extension = $m.Groups[1].Value
        }
        return (Show-MacOpenFileDialog -Title $Title -Extension $extension)
    }
    if ((Get-Platform) -ne 'Windows')
    {
        throw "No file window is available on this system."
    }

    $dialogScript = {
        param ($Title, $Filter, $InitialDirectory)
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = $Title
        $dialog.Filter = $Filter
        $dialog.InitialDirectory = $InitialDirectory
        $dialog.Multiselect = $false
        # An invisible top-most owner window keeps the dialog in front of the console.
        $owner = New-Object System.Windows.Forms.Form
        $owner.TopMost = $true
        try
        {
            if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK)
            {
                return $dialog.FileName
            }
            return $null
        }
        finally
        {
            $owner.Dispose()
            $dialog.Dispose()
        }
    }

    if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA)
    {
        return (& $dialogScript $Title $Filter $InitialDirectory)
    }

    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = [System.Threading.ApartmentState]::STA
    $runspace.Open()
    $ps = [powershell]::Create()
    try
    {
        $ps.Runspace = $runspace
        [void]$ps.AddScript($dialogScript).AddArgument($Title).AddArgument($Filter).AddArgument($InitialDirectory)
        $result = $ps.Invoke()
        if ($ps.Streams.Error.Count -gt 0)
        {
            throw $ps.Streams.Error[0].Exception
        }
        return ($result | Select-Object -First 1)
    }
    finally
    {
        $ps.Dispose()
        $runspace.Dispose()
    }
}

function Read-TemplateChoice
{
    # Opens the file window (or asks for a typed path when there is none) and returns the
    # chosen path, or $null when the user cancelled.
    Write-Host ""
    Write-Host "Please choose your timesheet Excel file (your own template with your name and rates)."
    try
    {
        return Show-OpenFileDialog -Title "Choose your timesheet template" -Filter "Excel workbook (*.xlsx)|*.xlsx"
    }
    catch
    {
        Write-Log -Message "Could not open the file window ($( $_.Exception.Message )). Asking for the path instead." -Level "WARN"
        # "$( ... )" gives an empty string, not $null, when there is no input at all.
        $path = "$( Read-Host "Full path of your timesheet .xlsx file (you can drag the file into this window)" )"
        # Dragging a file into a Mac terminal adds quotes or backslashes before spaces.
        $path = $path.Trim().Trim('"', "'")
        if (-not $path)
        {
            return $null
        }
        if ((Get-Platform) -ne 'Windows')
        {
            $path = $path -replace '\\(.)', '$1'
        }
        return (Resolve-ProjectPath -Path $path)
    }
}

function Show-TemplateProblem
{
    # Tells the user in red why a spreadsheet cannot be used, and waits for a key press
    # before the file window opens again.
    param (
        [string]$Path,
        [string]$Reason
    )
    $line = "=" * 64
    Write-Host ""
    Write-Host $line -ForegroundColor Red
    Write-Host "  This spreadsheet cannot be used." -ForegroundColor Red
    Write-Host $line -ForegroundColor Red
    if ($Path)
    {
        Write-Host "  File: $Path" -ForegroundColor DarkGray
    }
    # Wrap long sentences at about 60 characters, at spaces.
    foreach ($text in (($Reason -replace '(.{1,60})(\s+|$)', "`$1`n").TrimEnd() -split "`n"))
    {
        Write-Host "  $text" -ForegroundColor Red
    }
    Write-Host ""
    Write-Host "  Press any key to choose the right spreadsheet (your own timesheet .xlsx)." -ForegroundColor Yellow
    Write-Host "  To stop instead, close this window." -ForegroundColor Yellow
    Write-Host $line -ForegroundColor Red
    try
    {
        $null = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
    }
    catch
    {
        # No real console (input redirected, some editors): Enter works everywhere.
        $null = Read-Host "Press Enter"
    }
}

function Get-TemplatePath
{
    <#
    .SYNOPSIS
    Returns the user's Excel template, asking for it on the first run.

    .DESCRIPTION
    Uses the saved path from user-settings.json if that file can still be used.
    Otherwise (or with -Change) opens a file window so the user can pick their
    own timesheet template, then remembers the choice. Falls back to typing
    the path if no window can be shown.
    When the chosen (or saved) file cannot be used - it is missing, not an .xlsx
    file, or the -Validate check rejects it - the user is told why in red, presses
    a key, and chooses again. Only a usable file is saved.

    .PARAMETER Change
    Ask again even if a template is saved.

    .PARAMETER Validate
    Optional check run on the path. Returns $null when the file is fine, otherwise
    a sentence for the user that says what is wrong with it.

    .PARAMETER MaxAttempts
    How many times to ask before giving up (stops an endless loop when nobody
    is there to answer).

    .OUTPUTS
    System.String (full path of the .xlsx file)

    .EXAMPLE
    $template = Get-TemplatePath -Validate { param($p) Test-TimesheetTemplate -Path $p }
    #>
    param (
        [switch]$Change,
        [scriptblock]$Validate,
        [int]$MaxAttempts = 5
    )

    $path = $null
    $fromSettings = $false
    $settings = Get-UserSetting
    if (-not $Change -and $settings.PSObject.Properties['templatePath'] -and $settings.templatePath)
    {
        $path = [string]$settings.templatePath
        $fromSettings = $true
    }

    $attempt = 0
    while ($true)
    {
        if (-not $fromSettings)
        {
            $attempt++
            if ($attempt -gt $MaxAttempts)
            {
                throw "No timesheet template chosen."
            }
            $path = Read-TemplateChoice
        }

        $reason = $null
        if (-not $path)
        {
            $reason = "No file was chosen."
        }
        elseif (-not (Test-Path -LiteralPath $path -PathType Leaf))
        {
            if ($fromSettings)
            {
                $reason = "The spreadsheet you used last time was moved or deleted."
            }
            else
            {
                $reason = "The file does not exist."
            }
        }
        elseif ([System.IO.Path]::GetExtension($path).ToLowerInvariant() -ne '.xlsx')
        {
            $reason = "It is not an Excel .xlsx file. If your timesheet is an older .xls file, open it in Excel and save it as 'Excel Workbook (.xlsx)'."
        }
        else
        {
            $path = (Resolve-Path -LiteralPath $path).ProviderPath
            if ($Validate)
            {
                $reason = & $Validate $path
            }
        }

        if (-not $reason)
        {
            break
        }
        Write-Log -Message "Excel template not usable ($path): $reason" -Level "WARN" -NoConsole
        Show-TemplateProblem -Path $path -Reason $reason
        $fromSettings = $false
    }

    if ($fromSettings)
    {
        Write-Log -Message "Using Excel template $path" -Level "INFO"
    }
    else
    {
        Set-UserSetting -Name "templatePath" -Value $path
        Write-Log -Message "Excel template set to $path" -Level "INFO"
    }
    return $path
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-UserSetting',
    'Set-UserSetting',
    'Get-TemplatePath'
)
