# Paths.psm1 has no dependencies, so every other module (Logger included) can import it.
#
# PowerShell note: $PSScriptRoot is the folder of the file that is running, here .\modules.
# The project root is its parent. Resolving paths against the project root (and not the
# current directory from Get-Location) means the script works no matter where it is started
# from: a double-click, a scheduled task, or a console in another folder.

$script:ProjectRoot = Split-Path -Path $PSScriptRoot -Parent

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

    if ([System.IO.Path]::IsPathRooted($Path))
    {
        return $Path
    }
    # GetFullPath normalizes "./" and "..\" segments and mixed slashes.
    return [System.IO.Path]::GetFullPath((Join-Path $script:ProjectRoot $Path))
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-ProjectRoot',
    'Resolve-ProjectPath'
)
