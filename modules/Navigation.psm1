# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')
Import-Module (Join-Path $PSScriptRoot 'Errors.psm1')
Import-Module (Join-Path $PSScriptRoot 'BrowserHandler.psm1')

# Navigation step: walks from the page after login to the timesheet page.
# The click path lives in config.json (navigation.steps), so it can change without code edits.
# Each step is one of:
#   { "action": "goto",    "url": "https://..." }
#   { "action": "click",   "selector": "css selector" }
#   { "action": "waitFor", "selector": "css selector" }
#   { "action": "wait",    "seconds": 2 }
# Every "click" first waits for its element to be visible.

function Invoke-NavigateToTimesheet
{
    <#
    .SYNOPSIS
    Runs the configured click path to reach the timesheet page.

    .DESCRIPTION
    Executes config.navigation.steps in order. Throws when no steps are
    configured yet, or when an element does not appear in time
    (ElementNotFoundException, usually a changed page layout).

    .PARAMETER Config
    The whole configuration object (uses the navigation section).

    .OUTPUTS
    None

    .EXAMPLE
    Invoke-NavigateToTimesheet -Config $config
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Config
    )

    # @( ... ) makes sure we always get an array, even for zero or one step.
    $steps = @($Config.navigation.steps | Where-Object { $_ })
    if ($steps.Count -eq 0)
    {
        throw "The click path to the timesheet is not configured yet (navigation.steps in config.json)."
    }

    $number = 0
    foreach ($step in $steps)
    {
        $number++
        $description = "step $number/$( $steps.Count ) ($( $step.action ))"
        switch ($step.action)
        {
            "goto" {
                Write-Log -Message "Navigation $( $description ): $( $step.url )" -Level "INFO"
                Open-BrowserUrl -Url $step.url
            }
            "click" {
                Write-Log -Message "Navigation $( $description ): $( $step.selector )" -Level "INFO"
                Wait-BrowserElement -Selector $step.selector
                Invoke-BrowserClick -Selector $step.selector
                Start-Sleep -Milliseconds 300
                Wait-BrowserReady
            }
            "waitFor" {
                Write-Log -Message "Navigation $( $description ): $( $step.selector )" -Level "INFO"
                Wait-BrowserElement -Selector $step.selector
            }
            "wait" {
                Write-Log -Message "Navigation $( $description ): $( $step.seconds ) s" -Level "INFO"
                Start-Sleep -Seconds ([double]$step.seconds)
            }
            default {
                throw "Unknown navigation action '$( $step.action )' in $description. Use goto, click, waitFor or wait."
            }
        }
    }
    Write-Log -Message "Reached timesheet page: $( Get-BrowserUrl )" -Level "INFO"
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Invoke-NavigateToTimesheet'
)
