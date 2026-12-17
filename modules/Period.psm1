# Period.psm1 - picking the pay period to export.
# Pay periods: 1st..FirstHalfEndDay and (FirstHalfEndDay+1)..last day of the month.
# All month arithmetic uses [datetime].AddMonths, so "previous month" in January is December
# of the previous year, and the last day of February is right in leap years.

Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

function Get-PayPeriod
{
    <#
    .SYNOPSIS
    Returns the start and end date of one pay period.

    .PARAMETER Year
    The year, e.g. 2026.

    .PARAMETER Month
    The month, 1-12.

    .PARAMETER Half
    1 for the first pay period of the month, 2 for the second.

    .PARAMETER FirstHalfEndDay
    Last day of the first pay period. Defaults to 15.

    .OUTPUTS
    PSCustomObject with Start, End (both [datetime], date only), Label ("1.12-15.12")
    and Description ("1/12/2026 - 15/12/2026").

    .EXAMPLE
    Get-PayPeriod -Year 2026 -Month 12 -Half 2
    #>
    param (
        [Parameter(Mandatory = $true)]
        [int]$Year,

        [Parameter(Mandatory = $true)]
        [ValidateRange(1, 12)]
        [int]$Month,

        [Parameter(Mandatory = $true)]
        [ValidateSet(1, 2)]
        [int]$Half,

        [Parameter(Mandatory = $false)]
        [ValidateRange(1, 27)]
        [int]$FirstHalfEndDay = 15
    )

    $firstOfMonth = New-Object DateTime -ArgumentList $Year, $Month, 1
    $lastOfMonth = $firstOfMonth.AddMonths(1).AddDays(-1)

    if ($Half -eq 1)
    {
        $start = $firstOfMonth
        $end = $firstOfMonth.AddDays($FirstHalfEndDay - 1)
    }
    else
    {
        $start = $firstOfMonth.AddDays($FirstHalfEndDay)
        $end = $lastOfMonth
    }

    # Invariant culture so the label looks the same on every Windows language.
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    return [PSCustomObject]@{
        Start = $start
        End = $end
        Label = "{0}.{1}-{2}.{3}" -f $start.Day, $start.Month, $end.Day, $end.Month
        Description = "{0} - {1}" -f $start.ToString('d/M/yyyy', $inv), $end.ToString('d/M/yyyy', $inv)
    }
}

function Read-MenuChoice
{
    # Shows numbered options and returns the chosen number. Enter picks the default.
    param (
        [string]$Title,
        [string[]]$Options,
        [int]$Default = 1
    )
    Write-Host ""
    Write-Host $Title
    for ($i = 0; $i -lt $Options.Count; $i++)
    {
        Write-Host ("  {0}) {1}" -f ($i + 1), $Options[$i])
    }
    while ($true)
    {
        $answer = Read-Host "Choice [$Default]"
        if ([string]::IsNullOrWhiteSpace($answer))
        {
            return $Default
        }
        $number = 0
        # [int]::TryParse fills $number through [ref] and returns $true on success.
        if ([int]::TryParse($answer.Trim(), [ref]$number) -and $number -ge 1 -and $number -le $Options.Count)
        {
            return $number
        }
        Write-Host "Please type a number from 1 to $( $Options.Count )."
    }
}

function Select-PayPeriod
{
    <#
    .SYNOPSIS
    Asks the user which pay period to export.

    .DESCRIPTION
    First asks for the month (current, previous or another one), then for the
    pay period within it. The defaults point at the pay period that ended most
    recently, which is usually the one to hand in.

    .PARAMETER FirstHalfEndDay
    Last day of the first pay period. Defaults to 15.

    .PARAMETER Today
    The date to count from. Only for testing; defaults to today.

    .OUTPUTS
    The object returned by Get-PayPeriod.

    .EXAMPLE
    $period = Select-PayPeriod
    #>
    param (
        [Parameter(Mandatory = $false)]
        [int]$FirstHalfEndDay = 15,

        [Parameter(Mandatory = $false)]
        [datetime]$Today = (Get-Date).Date
    )

    # English month names whatever the Windows language is.
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $current = New-Object DateTime -ArgumentList $Today.Year, $Today.Month, 1
    $previous = $current.AddMonths(-1)

    # Most recently finished period: in the first half of a month that is the previous
    # month's second half; later in the month it is this month's first half.
    if ($Today.Day -le $FirstHalfEndDay)
    {
        $defaultMonthChoice = 2
        $defaultHalf = 2
    }
    else
    {
        $defaultMonthChoice = 1
        $defaultHalf = 1
    }

    $monthChoice = Read-MenuChoice -Title "Which month?" -Default $defaultMonthChoice -Options @(
        "$( $current.ToString('MMMM yyyy', $inv) ) (current month)",
        "$( $previous.ToString('MMMM yyyy', $inv) ) (previous month)",
        "Other month"
    )

    switch ($monthChoice)
    {
        1 {
            $chosen = $current
        }
        2 {
            $chosen = $previous
        }
        3 {
            $chosen = $null
            while ($null -eq $chosen)
            {
                $text = Read-Host "Month and year, e.g. $( $previous.ToString('M/yyyy', $inv) ) (year optional, default $( $Today.Year ))"
                $m = [regex]::Match($text, '^\s*(\d{1,2})\s*(?:[/.\-\s]\s*(\d{4}))?\s*$')
                if ($m.Success)
                {
                    $month = [int]$m.Groups[1].Value
                    $year = $Today.Year
                    if ($m.Groups[2].Success)
                    {
                        $year = [int]$m.Groups[2].Value
                    }
                    if ($month -ge 1 -and $month -le 12)
                    {
                        $chosen = New-Object DateTime -ArgumentList $year, $month, 1
                    }
                }
                if ($null -eq $chosen)
                {
                    Write-Host "Please type the month as a number, for example 3 or 3/2026."
                }
            }
            $defaultHalf = 1
        }
    }

    $first = Get-PayPeriod -Year $chosen.Year -Month $chosen.Month -Half 1 -FirstHalfEndDay $FirstHalfEndDay
    $second = Get-PayPeriod -Year $chosen.Year -Month $chosen.Month -Half 2 -FirstHalfEndDay $FirstHalfEndDay
    $monthName = $chosen.ToString('MMMM', $inv)
    $half = Read-MenuChoice -Title "Which pay period of $( $chosen.ToString('MMMM yyyy', $inv) )?" -Default $defaultHalf -Options @(
        "$( $first.Start.Day )-$( $first.End.Day ) $monthName",
        "$( $second.Start.Day )-$( $second.End.Day ) $monthName"
    )

    $period = $first
    if ($half -eq 2)
    {
        $period = $second
    }
    Write-Log -Message "Pay period selected: $( $period.Description )" -Level "INFO"
    return $period
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Get-PayPeriod',
    'Select-PayPeriod'
)
