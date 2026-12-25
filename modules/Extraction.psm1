# Extraction.psm1 - reads the timesheet from the site's JSON API, with the signed-in web
# session from WebSession.psm1.
#
# The site's own timesheet page calls /api/proxy/timesheets/days?user_id=..&date_from=..&date_to=..
# and /api/proxy/projects/get-active-projects; this module makes the same calls.

Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')
Import-Module (Join-Path $PSScriptRoot 'WebSession.psm1')

function Get-ApiPath
{
    # An API path from config.json (api.<Name>), or the default when it is not set.
    param (
        $Config,
        [string]$Name,
        [string]$Default
    )
    if ($Config.api -and $Config.api.$Name)
    {
        return [string]$Config.api.$Name
    }
    return $Default
}

function Get-TimesheetUserId
{
    <#
    .SYNOPSIS
    Finds the signed-in user's numeric id, needed by the timesheet API.

    .DESCRIPTION
    Uses api.userId from config.json if it is set, otherwise the id of the
    signed-in session (returned by Invoke-WebLogin).

    .PARAMETER Config
    The whole configuration object.

    .PARAMETER SessionInfo
    Result of Invoke-WebLogin.

    .OUTPUTS
    System.String
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Config,

        [Parameter(Mandatory = $false)]
        $SessionInfo
    )

    if ($Config.api -and $Config.api.userId)
    {
        Write-Log -Message "User id from config: $( $Config.api.userId )" -Level "DEBUG"
        return [string]$Config.api.userId
    }
    if ($SessionInfo -and $SessionInfo.user)
    {
        foreach ($name in @('id', 'user_id', 'userId'))
        {
            $property = $SessionInfo.user.PSObject.Properties[$name]
            if ($property -and [string]$property.Value -match '^\d+$')
            {
                Write-Log -Message "User id $( $property.Value ) taken from the signed-in session ($name)" -Level "DEBUG"
                return [string]$property.Value
            }
        }
    }
    throw "Could not find your user id. Set api.userId in config.json."
}

function Get-TimesheetDay
{
    <#
    .SYNOPSIS
    Downloads the timesheet days of a pay period from the API.

    .PARAMETER Period
    Object from Get-PayPeriod / Select-PayPeriod (Start, End).

    .PARAMETER Config
    The whole configuration object (api section).

    .PARAMETER Session
    Signed-in web session from New-WebSession / Invoke-WebLogin.

    .PARAMETER SessionInfo
    Result of Invoke-WebLogin, used to find the user id.

    .OUTPUTS
    PSCustomObject[] - the "data" array of the API response, one entry per day.

    .EXAMPLE
    $days = Get-TimesheetDay -Period $period -Config $config -Session $web -SessionInfo $info
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Period,

        [Parameter(Mandatory = $true)]
        $Config,

        [Parameter(Mandatory = $true)]
        $Session,

        [Parameter(Mandatory = $false)]
        $SessionInfo
    )

    $path = Get-ApiPath -Config $Config -Name 'daysPath' -Default '/api/proxy/timesheets/days'
    $userId = Get-TimesheetUserId -Config $Config -SessionInfo $SessionInfo
    $from = $Period.Start.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    $to = $Period.End.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)

    Write-Log -Message "Downloading timesheet days $from to $to" -Level "INFO"
    $response = Invoke-WebApiGet -Session $Session -Url "$( $path )?user_id=$userId&date_from=$from&date_to=$to"
    if ($response.PSObject.Properties['status'] -and $response.status -ne 'success')
    {
        throw "The timesheet API answered with status '$( $response.status )'."
    }
    # @() so one day still gives an array.
    $days = @($response.data | Where-Object { $_ })
    Write-Log -Message "Received $( $days.Count ) day(s)." -Level "INFO"
    return , $days
}

function ConvertFrom-LocalTimestamp
{
    # "2026-12-01T06:00:00" -> [datetime]. Invariant culture, no time zone conversion:
    # the API already gives local (site) time in the *_local fields.
    # PowerShell 7's ConvertFrom-Json already turns ISO date strings into [datetime];
    # Windows PowerShell 5.1 leaves them as text. Both are handled.
    param ($Value)
    if (-not $Value)
    {
        return $null
    }
    if ($Value -is [datetime])
    {
        return $Value
    }
    $text = [string]$Value
    return [datetime]::ParseExact($text.Substring(0, 19), 'yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
}

function ConvertTo-TimesheetRow
{
    <#
    .SYNOPSIS
    Flattens API days into one row per block of work, ready for Excel.

    .DESCRIPTION
    A day has blocks (continuous work), and a block has allocations (time per
    project and scope). Each block becomes one row. Start and end come from
    the block itself (started_at_local / ended_at_local), not from its
    allocations, whose times are not reliable. Project, rate and lunch also
    come from the block. The scope texts of the block's allocations are joined
    into one line. Rows are sorted by date and start time.

    .PARAMETER Days
    The array returned by Get-TimesheetDay.

    .OUTPUTS
    PSCustomObject[] with Date, Start, End, LunchHours, ProjectId, Scope,
    Rate, Loa, TravelMinutes.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Days
    )

    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($day in $Days)
    {
        if ($day.work_date -is [datetime])
        {
            $date = $day.work_date.Date
        }
        else
        {
            $date = [datetime]::ParseExact(([string]$day.work_date).Substring(0, 10), 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
        }
        foreach ($block in @($day.blocks | Where-Object { $_ }))
        {
            $allocations = @($block.allocations | Where-Object { $_ })

            $start = ConvertFrom-LocalTimestamp $block.started_at_local
            $end = ConvertFrom-LocalTimestamp $block.ended_at_local

            # Scope: every allocation's text (or scope name), each multi-line text on one line,
            # duplicates left out, joined with ", ".
            $scopes = New-Object System.Collections.Generic.List[string]
            foreach ($allocation in $allocations)
            {
                $text = $allocation.custom_scope_text
                if (-not $text)
                {
                    $text = $allocation.scope_name
                }
                foreach ($line in @(([string]$text) -split '\r?\n'))
                {
                    $line = $line.Trim()
                    if ($line -and -not $scopes.Contains($line))
                    {
                        $scopes.Add($line)
                    }
                }
            }
            $scope = $scopes -join ', '

            $rate = "Regular"
            if ($block.rate_type)
            {
                $rate = (Get-Culture).TextInfo.ToTitleCase(([string]$block.rate_type).ToLowerInvariant())
            }

            # The block's project; if the block has none, the first allocation's.
            $projectId = $block.project_id
            if (-not $projectId -and $allocations.Count -gt 0)
            {
                $projectId = $allocations[0].project_id
            }
            $otherProjects = @($allocations | Where-Object { $_.project_id -and $_.project_id -ne $projectId } | ForEach-Object { $_.project_id } | Sort-Object -Unique)
            if ($otherProjects.Count -gt 0)
            {
                Write-Log -Message "Block on $( $date.ToString('yyyy-MM-dd') ) also has time on project(s) $( $otherProjects -join ', ' ); the row uses the block's project $projectId." -Level "WARN"
            }

            $rows.Add([PSCustomObject]@{
                Date = $date
                Start = $start
                End = $end
                LunchHours = [double]$block.lunch_minutes / 60
                ProjectId = $projectId
                Scope = $scope
                Rate = $rate
                Loa = [bool]$day.loa
                TravelMinutes = [int]$block.travel_minutes
            })
        }
    }
    Write-Log -Message "Prepared $( $rows.Count ) timesheet row(s)." -Level "DEBUG"
    return , @($rows | Sort-Object -Property Date, Start)
}

function Get-ProjectName
{
    <#
    .SYNOPSIS
    Returns a lookup of project id -> project name from the site's API.

    .DESCRIPTION
    Reads /api/proxy/projects/get-active-projects (configurable as
    api.projectsPath). Names are trimmed. A failure is logged and an empty
    lookup returned, so the export still works with "Project <id>" names.

    .PARAMETER Config
    The whole configuration object (api section).

    .PARAMETER Session
    Signed-in web session.

    .OUTPUTS
    System.Collections.Hashtable (keys are ids as strings)
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Config,

        [Parameter(Mandatory = $true)]
        $Session
    )
    $path = Get-ApiPath -Config $Config -Name 'projectsPath' -Default '/api/proxy/projects/get-active-projects'

    $names = @{}
    try
    {
        $response = Invoke-WebApiGet -Session $Session -Url $path
        foreach ($project in @($response.data | Where-Object { $_ }))
        {
            $names[[string]$project.id] = ([string]$project.name_of_project).Trim()
        }
        Write-Log -Message "Loaded $( $names.Count ) project name(s)." -Level "DEBUG"
    }
    catch
    {
        Write-Log -Message "Could not load project names: $( $_.Exception.Message )" -Level "WARN"
    }
    return $names
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-TimesheetDay',
    'ConvertTo-TimesheetRow',
    'Get-ProjectName'
)
