# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

function Import-Config
{
    <#
    .SYNOPSIS
    Loads application configuration from a JSON file.

    .DESCRIPTION
    Reads and deserializes the TimesheetExtractor configuration file.
    If -ConfigPath is not provided, defaults to config\config.json
    under the project root.

    .PARAMETER ConfigPath
    Optional path to a configuration JSON file.

    .OUTPUTS
    PSCustomObject

    .EXAMPLE
    Import-Config

    .EXAMPLE
    Import-Config -ConfigPath "C:\TimesheetExtractor\config\config.json"
    #>
    param (
        [Parameter(Mandatory = $false)]
        [string]$ConfigPath
    )
    Write-Log -Message "Loading configuration.." -Level "INFO"

    if ($ConfigPath)
    {
        Write-Log -Message "Using provided configuration path: $ConfigPath" -Level "INFO"
    }
    else
    {
        Write-Log -Message "No configuration path provided. Using default path." -Level "INFO"
        $ConfigPath = Join-Path "config" "config.json"
    }

    $ConfigPath = Resolve-ProjectPath -Path $ConfigPath

    if (-Not (Test-Path $ConfigPath))
    {
        Write-Log -Message "Configuration file not found at path: $ConfigPath" -Level "ERROR"
        throw "Configuration file not found at path: $ConfigPath"
    }
    else
    {
        Write-Log -Message "Configuration file found." -Level "DEBUG"
    }
    try
    {
        # -Encoding UTF8: Windows PowerShell 5.1 would otherwise read the file as ANSI.
        $configContent = Get-Content -Path $ConfigPath -Raw -Encoding UTF8
        $config = $configContent | ConvertFrom-Json
        Write-Log -Message "Configuration loaded successfully." -Level "INFO"
        $config
    }
    catch
    {
        Write-Log -Message "Failed to load configuration: $_" -Level "ERROR"
        throw "Failed to load configuration: $_"
    }
}
