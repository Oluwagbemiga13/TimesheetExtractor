# Extraction.psm1 - reads the timesheet from the site's JSON API.
#
# The site's own timesheet page calls /api/proxy/timesheets/days?user_id=..&date_from=..&date_to=..
# This module makes the same calls, either with plain HTTPS requests (a session from
# WebSession.psm1, the default) or from inside a logged-in Edge tab (browser mode).

Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')
Import-Module (Join-Path $PSScriptRoot 'Errors.psm1')
Import-Module (Join-Path $PSScriptRoot 'BrowserHandler.psm1')
Import-Module (Join-Path $PSScriptRoot 'WebSession.psm1')

function Invoke-ApiGet
{
    # One place that decides how an API call is made: with the web session when there is
    # one, otherwise from inside the browser tab.
    param (
        [string]$Url,
        $Session
    )
    if ($Session)
    {
        return Invoke-WebApiGet -Session $Session -Url $Url
    }
    return Invoke-BrowserFetch -Url $Url
}

function Invoke-BrowserFetch
{
    <#
    .SYNOPSIS
    GETs a URL from inside the browser tab and returns the parsed JSON.

    .DESCRIPTION
    Uses the page's session cookies. Throws TimesheetExtractor.BrowserException
    on an HTTP error; 401/403 usually means the login session expired.

    .PARAMETER Url
    Absolute URL, or a path relative to the current page's site.

    .OUTPUTS
    PSCustomObject (the JSON response)

    .EXAMPLE
    Invoke-BrowserFetch -Url "/api/proxy/auth/users/info"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Url
    )
    Write-Log -Message "API GET $Url" -Level "DEBUG"
    $urlJs = ConvertTo-Json -InputObject $Url -Compress
    # The page's JavaScript does the request; we get back the status and the raw text.
    $js = "fetch($urlJs, { credentials: 'include', headers: { 'Accept': 'application/json' } }).then(function (r) { return r.text().then(function (t) { return { status: r.status, body: t }; }); })"
    $response = Invoke-BrowserScript -Expression $js
    Write-Log -Message "API response: HTTP $( $response.status ), $( $response.body.Length ) characters" -Level "DEBUG"

    if ($response.status -eq 401 -or $response.status -eq 403)
    {
        throw [TimesheetExtractor.BrowserException]::new("The site refused the API call (HTTP $( $response.status )) for $Url. The login session may have expired.")
    }
    if ($response.status -lt 200 -or $response.status -ge 300)
    {
        throw [TimesheetExtractor.BrowserException]::new("API call failed with HTTP $( $response.status ): $Url")
    }
    try
    {
        return ($response.body | ConvertFrom-Json)
    }
    catch
    {
        throw [TimesheetExtractor.BrowserException]::new("The API did not return valid JSON for $( $Url ): $( $_.Exception.Message )")
    }
}

function Get-TimesheetUserId
{
    <#
    .SYNOPSIS
    Finds the logged-in user's numeric id, needed by the timesheet API.

    .DESCRIPTION
    Order: config api.userId if set; then the signed-in session (web mode);
    then the user_id the timesheet page itself sent in its API calls (browser
    mode); then the id from /api/proxy/auth/users/info.

    .PARAMETER Config
    The whole configuration object.

    .PARAMETER Session
    Web session from New-WebSession; leave out in browser mode.

    .PARAMETER SessionInfo
    Result of Invoke-WebLogin (the signed-in user), if available.

    .OUTPUTS
    System.String
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Config,

        [Parameter(Mandatory = $false)]
        $Session,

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
        $user = $SessionInfo.user
        foreach ($name in @('id', 'user_id', 'userId'))
        {
            $property = $user.PSObject.Properties[$name]
            if ($property -and [string]$property.Value -match '^\d+$')
            {
                Write-Log -Message "User id $( $property.Value ) taken from the signed-in session ($name)" -Level "DEBUG"
                return [string]$property.Value
            }
        }
    }

    # Browser mode: prefer the page's own timesheet call, then any other call with a user_id.
    $requests = @()
    if (-not $Session)
    {
        $requests = @(Get-BrowserJsonRequest)
    }
    $requests = @($requests | Where-Object { $_.Url -match 'timesheets/days' }) + @($requests | Where-Object { $_.Url -notmatch 'timesheets/days' })
    foreach ($request in $requests)
    {
        $m = [regex]::Match($request.Url, '[?&]user_id=(\d+)')
        if ($m.Success)
        {
            Write-Log -Message "User id $( $m.Groups[1].Value ) taken from the page's own request $( $request.Url )" -Level "DEBUG"
            return $m.Groups[1].Value
        }
    }

    $info = Invoke-ApiGet -Url "/api/proxy/auth/users/info" -Session $Session
    # Only a single user object counts; a list of users would give the wrong id.
    $data = $info.data
    if ($data -is [array])
    {
        $data = $null
    }
    foreach ($candidate in @($info.id, $info.user_id, $data.id, $data.user_id))
    {
        if ($candidate -and [string]$candidate -match '^\d+$')
        {
            Write-Log -Message "User id $candidate taken from users/info" -Level "DEBUG"
            return [string]$candidate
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
    Web session from New-WebSession; leave out in browser mode.

    .PARAMETER SessionInfo
    Result of Invoke-WebLogin, used to find the user id.

    .OUTPUTS
    PSCustomObject[] - the "data" array of the API response, one entry per day.

    .EXAMPLE
    $days = Get-TimesheetDay -Period $period -Config $config
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Period,

        [Parameter(Mandatory = $true)]
        $Config,

        [Parameter(Mandatory = $false)]
        $Session,

        [Parameter(Mandatory = $false)]
        $SessionInfo
    )

    $path = "/api/proxy/timesheets/days"
    if ($Config.api -and $Config.api.daysPath)
    {
        $path = $Config.api.daysPath
    }
    $base = ""
    if ($Config.api -and $Config.api.baseUrl)
    {
        $base = $Config.api.baseUrl.TrimEnd('/')
    }

    $userId = Get-TimesheetUserId -Config $Config -Session $Session -SessionInfo $SessionInfo
    $from = $Period.Start.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    $to = $Period.End.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    $url = "$base$( $path )?user_id=$userId&date_from=$from&date_to=$to"

    Write-Log -Message "Downloading timesheet days $from to $to" -Level "INFO"
    $response = Invoke-ApiGet -Url $url -Session $Session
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
    Flattens API days into one row per piece of work, ready for Excel.

    .DESCRIPTION
    A day has blocks (continuous work), and a block has allocations (time per
    project and scope). Each allocation becomes one row. Lunch belongs to the
    block, so it is put on the block's first row only. Rows are sorted by date
    and start time.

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
            if ($allocations.Count -eq 0)
            {
                # No split by project: treat the whole block as one piece.
                $allocations = @($block)
            }
            $first = $true
            foreach ($allocation in $allocations)
            {
                $start = ConvertFrom-LocalTimestamp $allocation.started_at_local
                $end = ConvertFrom-LocalTimestamp $allocation.ended_at_local
                if (-not $start)
                {
                    $start = ConvertFrom-LocalTimestamp $block.started_at_local
                }
                if (-not $end)
                {
                    $end = ConvertFrom-LocalTimestamp $block.ended_at_local
                }

                $lunchHours = 0
                $travelMinutes = 0
                if ($first)
                {
                    $lunchHours = [double]$block.lunch_minutes / 60
                    $travelMinutes = [int]$block.travel_minutes
                }

                $scope = $allocation.custom_scope_text
                if (-not $scope)
                {
                    $scope = $allocation.scope_name
                }
                if ($scope)
                {
                    # Several lines ("Cutting in panel\nInstalling conduit") -> one line.
                    $scope = (($scope -split '\r?\n') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join ', '
                }

                $rate = "Regular"
                if ($block.rate_type)
                {
                    $rate = (Get-Culture).TextInfo.ToTitleCase(([string]$block.rate_type).ToLowerInvariant())
                }

                $projectId = $allocation.project_id
                if (-not $projectId)
                {
                    $projectId = $block.project_id
                }

                $rows.Add([PSCustomObject]@{
                    Date = $date
                    Start = $start
                    End = $end
                    LunchHours = $lunchHours
                    ProjectId = $projectId
                    Scope = $scope
                    Rate = $rate
                    Loa = [bool]$day.loa
                    TravelMinutes = $travelMinutes
                })
                $first = $false
            }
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
    Web session from New-WebSession; leave out in browser mode.

    .OUTPUTS
    System.Collections.Hashtable (keys are ids as strings)
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Config,

        [Parameter(Mandatory = $false)]
        $Session
    )
    $path = "/api/proxy/projects/get-active-projects"
    if ($Config.api -and $Config.api.projectsPath)
    {
        $path = $Config.api.projectsPath
    }
    $base = ""
    if ($Config.api -and $Config.api.baseUrl)
    {
        $base = $Config.api.baseUrl.TrimEnd('/')
    }

    $names = @{}
    try
    {
        $response = Invoke-ApiGet -Url "$base$path" -Session $Session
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
    'Invoke-BrowserFetch',
    'Get-TimesheetUserId',
    'Get-TimesheetDay',
    'ConvertTo-TimesheetRow',
    'Get-ProjectName'
)
