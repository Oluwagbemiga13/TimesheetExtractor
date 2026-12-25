# Paths.psm1 has no dependencies, so every other module (Logger included) can import it.
#
# PowerShell note: $PSScriptRoot is the folder of the file that is running, here .\modules.
# The project root is its parent. Resolving paths against the project root (and not the
# current directory from Get-Location) means the script works no matter where it is started
# from: a double-click, a scheduled task, or a console in another folder.

$script:ProjectRoot = Split-Path -Path $PSScriptRoot -Parent

function Get-Platform
{
    <#
    .SYNOPSIS
    Returns the operating system: 'Windows', 'MacOS' or 'Linux'.

    .DESCRIPTION
    PowerShell 7 has the automatic variables $IsWindows, $IsMacOS and $IsLinux.
    Windows PowerShell 5.1 has none of them, but only runs on Windows; its
    edition is 'Desktop'.

    .OUTPUTS
    System.String

    .EXAMPLE
    if ((Get-Platform) -eq 'MacOS') { ... }
    #>
    if ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)
    {
        return 'Windows'
    }
    if ($IsMacOS)
    {
        return 'MacOS'
    }
    return 'Linux'
}

function Get-AppDataFolder
{
    <#
    .SYNOPSIS
    Returns this program's folder for per-user data outside the project folder.

    .DESCRIPTION
    Windows: %LOCALAPPDATA%\TimesheetExtractor
    macOS:   ~/Library/Application Support/TimesheetExtractor
    Linux:   ~/.local/share/TimesheetExtractor
    The folder is not created here.

    .OUTPUTS
    System.String
    #>
    switch (Get-Platform)
    {
        'Windows'
        {
            $base = [Environment]::GetFolderPath('LocalApplicationData')
        }
        'MacOS'
        {
            $base = Join-Path (Join-Path $HOME 'Library') 'Application Support'
        }
        default
        {
            $base = $env:XDG_DATA_HOME
            if (-not $base)
            {
                $base = Join-Path (Join-Path $HOME '.local') 'share'
            }
        }
    }
    if (-not $base)
    {
        $base = $script:ProjectRoot
    }
    return (Join-Path $base 'TimesheetExtractor')
}

function Get-ProjectRoot
{
    <#
    .SYNOPSIS
    Returns the absolute path of the project root folder.

    .OUTPUTS
    System.String

    .EXAMPLE
    $root = Get-ProjectRoot
    #>
    return $script:ProjectRoot
}

function Resolve-ProjectPath
{
    <#
    .SYNOPSIS
    Turns a path relative to the project root into an absolute path.

    .DESCRIPTION
    Absolute paths are returned unchanged. Relative paths, such as
    "config/config.json" or "./logs/timesheet.log", are resolved against the
    project root. The file does not need to exist.

    .PARAMETER Path
    The relative or absolute path.

    .OUTPUTS
    System.String

    .EXAMPLE
    Resolve-ProjectPath -Path "config/secret.json"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    # Settings may be written with Windows backslashes ("config\secret.json"). On macOS a
    # backslash is an ordinary character in a file name, so turn them into slashes there.
    if ((Get-Platform) -ne 'Windows')
    {
        $Path = $Path.Replace('\', '/')
        # "~/Documents/x.xlsx" means the home folder, as in a Mac terminal.
        if ($Path -eq '~' -or $Path.StartsWith('~/'))
        {
            $Path = $HOME + $Path.Substring(1)
        }
    }
    if ([System.IO.Path]::IsPathRooted($Path))
    {
        return $Path
    }
    # GetFullPath normalizes "./" and "..\" segments and mixed slashes.
    return [System.IO.Path]::GetFullPath((Join-Path $script:ProjectRoot $Path))
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-Platform',
    'Get-AppDataFolder',
    'Get-ProjectRoot',
    'Resolve-ProjectPath'
)
