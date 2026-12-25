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

function Get-TemplatePath
{
    <#
    .SYNOPSIS
    Returns the user's Excel template, asking for it on the first run.

    .DESCRIPTION
    Uses the saved path from user-settings.json if the file still exists.
    Otherwise (or with -Change) opens a file window so the user can pick their
    own timesheet template, then remembers the choice. Falls back to typing
    the path if no window can be shown.

    .PARAMETER Change
    Ask again even if a template is saved.

    .OUTPUTS
    System.String (full path of the .xlsx file)

    .EXAMPLE
    $template = Get-TemplatePath
    #>
    param (
        [switch]$Change
    )

    $settings = Get-UserSetting
    if (-not $Change -and $settings.PSObject.Properties['templatePath'] -and $settings.templatePath)
    {
        if (Test-Path -LiteralPath $settings.templatePath)
        {
            Write-Log -Message "Using Excel template $( $settings.templatePath )" -Level "INFO"
            return $settings.templatePath
        }
        Write-Log -Message "Saved Excel template no longer exists: $( $settings.templatePath ). Please choose it again." -Level "WARN"
    }

    Write-Host ""
    Write-Host "Please choose your timesheet Excel file (your own template with your name and rates)."
    $path = $null
    try
    {
        $path = Show-OpenFileDialog -Title "Choose your timesheet template" -Filter "Excel workbook (*.xlsx)|*.xlsx"
    }
    catch
    {
        Write-Log -Message "Could not open the file window ($( $_.Exception.Message )). Asking for the path instead." -Level "WARN"
        $path = [string](Read-Host "Full path of your timesheet .xlsx file (you can drag the file into this window)")
        # Dragging a file into a Mac terminal adds quotes or backslashes before spaces.
        $path = $path.Trim().Trim('"', "'")
        if ((Get-Platform) -ne 'Windows')
        {
            $path = $path -replace '\\(.)', '$1'
        }
        $path = Resolve-ProjectPath -Path $path
    }

    if (-not $path)
    {
        throw "No timesheet template chosen."
    }
    if (-not (Test-Path -LiteralPath $path) -or [System.IO.Path]::GetExtension($path).ToLowerInvariant() -ne '.xlsx')
    {
        throw "Not an existing .xlsx file: $path"
    }
    $path = (Resolve-Path -LiteralPath $path).ProviderPath
    Set-UserSetting -Name "templatePath" -Value $path
    Write-Log -Message "Excel template set to $path" -Level "INFO"
    return $path
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-UserSetting',
    'Set-UserSetting',
    'Show-OpenFileDialog',
    'Get-TemplatePath'
)
