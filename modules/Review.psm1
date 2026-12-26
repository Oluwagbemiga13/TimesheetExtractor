# Review.psm1 - a quick check of the timesheet before it is handed in: total hours, workdays
# without an entry, and entries that look odd (very long, times missing or overlapping, no
# project or task). Only reads the rows; changes nothing.

Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

function New-Issue
{
    # One finding of the quick check: the day it is about, the text, and a running number
    # that keeps the findings of one day in order when they are sorted by day.
    param ([datetime]$Date, [string]$Text)
    $script:IssueNumber++
    [PSCustomObject]@{ Date = $Date; Text = $Text; Number = $script:IssueNumber }
}

function Get-TimesheetReview
{
    <#
    .SYNOPSIS
    Checks the timesheet rows and returns totals and things worth a second look.

    .DESCRIPTION
    Workdays are Monday to Friday. Days after today are not checked, so a pay
    period that is still running does not show its future days as missing.
    Missing days are reported as something to check, not as an error: they may
    be holidays or days off.

    .PARAMETER Rows
    Rows from ConvertTo-TimesheetRow.

    .PARAMETER Period
    Object from Get-PayPeriod (Start and End dates).

    .PARAMETER ProjectNames
    Hashtable project id -> name, from Get-ProjectName.

    .PARAMETER LongShiftHours
    An entry longer than this is reported. Default 12.

    .PARAMETER Today
    The date to check up to. Default: today (for tests).

    .OUTPUTS
    PSCustomObject with TotalHours, DaysWorked, MissingDays ([datetime[]]) and
    Issues (string[]).

    .EXAMPLE
    $review = Get-TimesheetReview -Rows $rows -Period $period -ProjectNames $names
    #>
    param (
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Rows,

        [Parameter(Mandatory = $true)]
        $Period,

        [hashtable]$ProjectNames = @{},

        [double]$LongShiftHours = 12,

        [datetime]$Today = (Get-Date).Date
    )

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $issues = New-Object System.Collections.Generic.List[object]
    $total = 0.0

    foreach ($row in $Rows)
    {
        if (-not $row.Start -or -not $row.End)
        {
            $issues.Add((New-Issue $row.Date "an entry has no start or end time."))
        }
        elseif ($row.End -le $row.Start)
        {
            $issues.Add((New-Issue $row.Date "an entry ends before it starts ($( $row.Start.ToString('HH:mm', $inv) )-$( $row.End.ToString('HH:mm', $inv) ))."))
        }
        else
        {
            $hours = ($row.End - $row.Start).TotalHours - [double]$row.LunchHours
            $total += $hours
            if ($hours -gt $LongShiftHours)
            {
                $issues.Add((New-Issue $row.Date "$( $hours.ToString('0.##', $inv) ) hours in one entry ($( $row.Start.ToString('HH:mm', $inv) )-$( $row.End.ToString('HH:mm', $inv) )). Is that right?"))
            }
        }
        if (-not $row.ProjectId)
        {
            $issues.Add((New-Issue $row.Date "an entry has no project."))
        }
        elseif (-not $ProjectNames[[string]$row.ProjectId])
        {
            $issues.Add((New-Issue $row.Date "the project has no name in the timesheet app (shown as 'Project $( $row.ProjectId )')."))
        }
        if (-not $row.Scope)
        {
            $issues.Add((New-Issue $row.Date "an entry has no task description."))
        }
    }

    # Overlapping entries on the same day (rows are sorted by date and start time).
    $previous = $null
    foreach ($row in $Rows)
    {
        if ($previous -and $row.Start -and $previous.End -and $row.Date -eq $previous.Date -and $row.Start -lt $previous.End)
        {
            $issues.Add((New-Issue $row.Date "two entries overlap ($( $previous.Start.ToString('HH:mm', $inv) )-$( $previous.End.ToString('HH:mm', $inv) ) and $( $row.Start.ToString('HH:mm', $inv) )-$( $row.End.ToString('HH:mm', $inv) ))."))
        }
        $previous = $row
    }

    # Workdays (Monday to Friday) up to today without any entry.
    $worked = @{}
    foreach ($row in $Rows)
    {
        $worked[$row.Date.Date.ToString('yyyy-MM-dd')] = $true
    }
    $missing = New-Object System.Collections.Generic.List[datetime]
    $last = $Period.End.Date
    if ($Today -lt $last)
    {
        $last = $Today
    }
    for ($date = $Period.Start.Date; $date -le $last; $date = $date.AddDays(1))
    {
        if ($date.DayOfWeek -ne [System.DayOfWeek]::Saturday -and $date.DayOfWeek -ne [System.DayOfWeek]::Sunday -and -not $worked[$date.ToString('yyyy-MM-dd')])
        {
            $missing.Add($date)
        }
    }

    # Sorted by day, as "Wed 2/12: ..." text. (Sort-Object -Stable is PowerShell 7 only.)
    $issueTexts = @($issues | Sort-Object -Property Date, Number | ForEach-Object { "$( $_.Date.ToString('ddd d/M', $inv) ): $( $_.Text )" })
    foreach ($issue in $issueTexts)
    {
        Write-Log -Message "Check: $issue" -Level "WARN" -NoConsole
    }
    if ($missing.Count -gt 0)
    {
        Write-Log -Message "Check: workdays without entries: $( @($missing | ForEach-Object { $_.ToString('yyyy-MM-dd') }) -join ', ' )" -Level "INFO" -NoConsole
    }
    return [PSCustomObject]@{
        TotalHours = $total
        DaysWorked = $worked.Count
        MissingDays = $missing.ToArray()
        Issues = $issueTexts
    }
}

function Write-Bullet
{
    # Writes "  - text", wrapped at about 64 characters, with the following lines indented.
    param ([string]$Text, [string]$Color = "Gray")
    $prefix = "  - "
    # Keep "Mon 7/12" together: join day and date with "|" while wrapping, then undo it.
    $joined = $Text -replace '\b(Mon|Tue|Wed|Thu|Fri|Sat|Sun) (\d)', '$1|$2'
    foreach ($line in (($joined -replace '(.{1,62})(\s+|$)', "`$1`n").TrimEnd() -split "`n"))
    {
        Write-Host "$prefix$($line.Replace('|', ' '))" -ForegroundColor $Color
        $prefix = "    "
    }
}

function Show-TimesheetReview
{
    <#
    .SYNOPSIS
    Prints the quick check in a few short lines, for the end of the green DONE box.

    .PARAMETER Review
    Object from Get-TimesheetReview.

    .PARAMETER MaxLines
    How many odd entries to list before "and N more". Default 6.

    .EXAMPLE
    Show-TimesheetReview -Review $review
    #>
    param (
        [Parameter(Mandatory = $true)]
        $Review,
        [int]$MaxLines = 6
    )

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    Write-Host "  Quick check:" -ForegroundColor Cyan
    if ($Review.MissingDays.Count -eq 0 -and $Review.Issues.Count -eq 0)
    {
        Write-Bullet -Text "Nothing unusual found." -Color Green
        Write-Host ""
        return
    }

    if ($Review.MissingDays.Count -gt 0)
    {
        $shown = @($Review.MissingDays | ForEach-Object { $_.ToString('ddd d/M', $inv) }) -join ', '
        $count = $Review.MissingDays.Count
        $noun = 'workdays'
        if ($count -eq 1)
        {
            $noun = 'workday'
        }
        Write-Bullet -Text "No entry on $count ${noun}: $shown" -Color Yellow
        $fine = "Fine if those were holidays or days off. If not, add the hours"
        if ($count -eq 1)
        {
            $fine = "Fine if that was a holiday or day off. If not, add the hours"
        }
        Write-Host "    $fine"
        Write-Host "    in the timesheet app and run the program again."
    }

    $listed = 0
    foreach ($issue in $Review.Issues)
    {
        if ($listed -ge $MaxLines)
        {
            Write-Host "  - ... and $( $Review.Issues.Count - $MaxLines ) more (see the log file)." -ForegroundColor Yellow
            break
        }
        Write-Bullet -Text $issue -Color Yellow
        $listed++
    }
    Write-Host ""
}

# Only these functions are visible to code that imports this module.
Export-ModuleMember -Function @(
    'Get-TimesheetReview',
    'Show-TimesheetReview'
)
