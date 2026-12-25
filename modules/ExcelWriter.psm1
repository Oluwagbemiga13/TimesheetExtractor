# ExcelWriter.psm1 - writes timesheet rows into a copy of the user's Excel template.
#
# Uses the ImportExcel module (EPPlus inside), bundled in lib\ImportExcel, so Excel does not
# need to be installed and nothing has to be downloaded. The template is never changed: each
# run copies it to a new file for the pay period and fills that copy. Running the same period
# again starts from a fresh copy, so rows are never duplicated.

Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

function Import-ImportExcel
{
    # Loads the bundled ImportExcel; falls back to an installed copy.
    if (Get-Module -Name ImportExcel)
    {
        return
    }
    $bundled = Resolve-ProjectPath -Path "lib/ImportExcel/ImportExcel.psd1"
    if (Test-Path $bundled)
    {
        Write-Log -Message "Loading bundled ImportExcel from $bundled" -Level "DEBUG"
        Import-Module $bundled -Global -DisableNameChecking
        return
    }
    if (Get-Module -ListAvailable -Name ImportExcel)
    {
        Write-Log -Message "Loading installed ImportExcel module." -Level "DEBUG"
        Import-Module ImportExcel -Global -DisableNameChecking
        return
    }
    throw "The ImportExcel module was not found (expected in lib\ImportExcel)."
}

function Get-TimesheetOutputPath
{
    <#
    .SYNOPSIS
    Works out the output file for a pay period.

    .DESCRIPTION
    Output goes to the "timesheets" folder in the project root (or
    excel.outputFolder from config), which is created if it does not exist.
    If the template's name contains a period such as "1.12-15.12", it is
    replaced by the new period; otherwise the period is appended. The result
    is never the template itself.

    .PARAMETER TemplatePath
    Full path of the template.

    .PARAMETER Period
    Object from Get-PayPeriod.

    .PARAMETER OutputFolder
    Folder for the output, relative to the project root. Defaults to "timesheets".

    .OUTPUTS
    System.String
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$TemplatePath,

        [Parameter(Mandatory = $true)]
        $Period,

        [Parameter(Mandatory = $false)]
        [string]$OutputFolder = "timesheets"
    )
    $folder = Resolve-ProjectPath -Path $OutputFolder
    if (-not (Test-Path -LiteralPath $folder))
    {
        New-Item -Path $folder -ItemType Directory -Force | Out-Null
        Write-Log -Message "Created output folder $folder" -Level "INFO"
    }
    $name = [System.IO.Path]::GetFileNameWithoutExtension($TemplatePath)
    $pattern = '\d{1,2}\.\d{1,2}\.?\s*-\s*\d{1,2}\.\d{1,2}\.?'
    if ($name -match $pattern)
    {
        $newName = [regex]::Replace($name, $pattern, $Period.Label)
    }
    else
    {
        $newName = "$name $( $Period.Label )"
    }
    $output = Join-Path $folder "$newName.xlsx"
    if ($output -eq $TemplatePath)
    {
        # Exporting the same period the template is named after: do not overwrite it.
        $output = Join-Path $folder "$newName (export).xlsx"
    }
    return $output
}

function Get-NormalizedName
{
    # "BF07484 (Sturgeon River)" -> "bf07484sturgeonriver", for loose name matching.
    param ([string]$Name)
    return ([regex]::Replace($Name, '[^\p{L}\p{N}]', '')).ToLowerInvariant()
}

function Resolve-ProjectListName
{
    # Finds the template dropdown entry for a project name from the API:
    # exact match, same letters/digits ignoring punctuation, or an entry that contains the
    # API name ("FTC (Field Triplex)" for "Field Triplex"). Returns $null if none.
    param (
        [string]$ApiName,
        [string[]]$ListNames
    )
    $target = Get-NormalizedName $ApiName
    if (-not $target)
    {
        return $null
    }
    foreach ($candidate in $ListNames)
    {
        if ($candidate -eq $ApiName)
        {
            return $candidate
        }
    }
    foreach ($candidate in $ListNames)
    {
        if ((Get-NormalizedName $candidate) -eq $target)
        {
            return $candidate
        }
    }
    foreach ($candidate in $ListNames)
    {
        if ((Get-NormalizedName $candidate).Contains($target))
        {
            return $candidate
        }
    }
    return $null
}

function Add-ProjectListEntry
{
    # Writes a name into the first empty cell of the template's project list (the source of
    # the project dropdown), with the same formatting as the entry above it. When the list is
    # full, it grows by one row and the dropdown's range is widened to include it.
    # Returns the (possibly new) last row of the list.
    param (
        $Support,
        $Sheet,
        [string]$Column,
        [int]$FirstRow,
        [int]$LastRow,
        [string]$Name
    )
    $target = $null
    for ($p = $FirstRow; $p -le $LastRow; $p++)
    {
        if (-not $Support.Cells["$Column$p"].Text)
        {
            $target = $p
            break
        }
    }
    if ($null -eq $target)
    {
        $target = $LastRow + 1
        $oldRange = "`$$Column`$$FirstRow`:`$$Column`$$LastRow"
        $newRange = "`$$Column`$$FirstRow`:`$$Column`$$target"
        foreach ($validation in $Sheet.DataValidations)
        {
            if ($validation.Formula -and $validation.Formula.ExcelFormula -and $validation.Formula.ExcelFormula.Contains($oldRange))
            {
                $validation.Formula.ExcelFormula = $validation.Formula.ExcelFormula.Replace($oldRange, $newRange)
            }
        }
        $LastRow = $target
        Write-Log -Message "Project list was full; extended it to row $target." -Level "DEBUG"
    }
    $cell = $Support.Cells["$Column$target"]
    if ($target -gt $FirstRow)
    {
        # Same font, fill and borders as the existing entries.
        $cell.StyleID = $Support.Cells["$Column$( $target - 1 )"].StyleID
    }
    $cell.Value = $Name
    return $LastRow
}

function Test-FileUnlocked
{
    # Throws a clear message when another program (usually Excel) has the file open.
    param ([string]$Path)
    if (-not (Test-Path -LiteralPath $Path))
    {
        return
    }
    try
    {
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $stream.Close()
    }
    catch [System.IO.IOException]
    {
        throw "The file is open in another program (Excel?). Close it and run again: $Path"
    }
    catch [System.UnauthorizedAccessException]
    {
        throw "No permission to write the file (is it read-only?): $Path"
    }
}

function Write-TimesheetExcel
{
    <#
    .SYNOPSIS
    Copies the template for a pay period and fills in the rows.

    .DESCRIPTION
    Clears the data rows of the copy, writes one row per entry (date, start,
    end, lunch, hours formula, project, scope, rate, LOA) and the period cell.
    Name, rates, the totals row, formatting and dropdowns are left as they are.
    All active project names from the app that are not yet in the template's
    project list (the source of the project dropdown) are added to it.

    .PARAMETER TemplatePath
    The user's template.

    .PARAMETER Period
    Object from Get-PayPeriod.

    .PARAMETER Rows
    Rows from ConvertTo-TimesheetRow.

    .PARAMETER ProjectNames
    Hashtable project id -> name, from Get-ProjectName.

    .PARAMETER Config
    The "excel" section of config.json (optional; defaults match the template).

    .OUTPUTS
    System.String - path of the written file.
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$TemplatePath,

        [Parameter(Mandatory = $true)]
        $Period,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Rows,

        [Parameter(Mandatory = $false)]
        [hashtable]$ProjectNames = @{},

        [Parameter(Mandatory = $false)]
        $Config
    )

    # Settings with defaults that match the current template layout.
    $sheetName = "Timesheet"
    $supportSheetName = "Supporting - do not delete"
    $projectColumn = "F"
    $projectFirstRow = 2
    $projectLastRow = 35
    $periodCell = "E1"
    $outputFolder = "timesheets"
    $firstRow = 6
    $lastRow = 28
    if ($Config)
    {
        if ($Config.sheet)
        {
            $sheetName = $Config.sheet
        }
        if ($Config.supportSheet)
        {
            $supportSheetName = $Config.supportSheet
        }
        if ($Config.outputFolder)
        {
            $outputFolder = $Config.outputFolder
        }
        if ($Config.periodCell)
        {
            $periodCell = $Config.periodCell
        }
        if ($Config.firstRow)
        {
            $firstRow = [int]$Config.firstRow
        }
        if ($Config.lastRow)
        {
            $lastRow = [int]$Config.lastRow
        }
    }

    $capacity = $lastRow - $firstRow + 1
    if ($Rows.Count -gt $capacity)
    {
        throw "There are $( $Rows.Count ) rows but the template only has room for $capacity (rows $firstRow-$lastRow)."
    }

    Import-ImportExcel

    $outputPath = Get-TimesheetOutputPath -TemplatePath $TemplatePath -Period $Period -OutputFolder $outputFolder
    Test-FileUnlocked -Path $outputPath
    Copy-Item -LiteralPath $TemplatePath -Destination $outputPath -Force
    # A read-only template would give a read-only copy that cannot be saved.
    (Get-Item -LiteralPath $outputPath).IsReadOnly = $false
    Write-Log -Message "Copied template to $outputPath" -Level "DEBUG"

    $package = Open-ExcelPackage -Path $outputPath
    $saved = $false
    try
    {
        $sheet = $package.Workbook.Worksheets[$sheetName]
        if ($null -eq $sheet)
        {
            throw "The template has no sheet named '$sheetName'."
        }
        $support = $package.Workbook.Worksheets[$supportSheetName]

        # Names already in the dropdown list.
        $listNames = @()
        if ($support)
        {
            for ($r = $projectFirstRow; $r -le $projectLastRow; $r++)
            {
                $value = $support.Cells["$projectColumn$r"].Text
                if ($value)
                {
                    $listNames += $value
                }
            }
        }

        # Add every active project from the app to the dropdown list, so projects can also be
        # picked by hand later. Names that already match an entry (see Resolve-ProjectListName)
        # are not added twice; existing entries keep their order and spelling.
        if ($support)
        {
            $added = 0
            foreach ($apiName in @($ProjectNames.Values | Where-Object { $_ } | Sort-Object -Unique))
            {
                if (-not (Resolve-ProjectListName -ApiName $apiName -ListNames $listNames))
                {
                    $projectLastRow = Add-ProjectListEntry -Support $support -Sheet $sheet -Column $projectColumn -FirstRow $projectFirstRow -LastRow $projectLastRow -Name $apiName
                    $listNames += $apiName
                    $added++
                }
            }
            Write-Log -Message "Project list: $( $listNames.Count ) entries, $added added from the app." -Level "INFO"
        }
        else
        {
            Write-Log -Message "The template has no sheet named '$supportSheetName'; the project list was not updated." -Level "WARN"
        }

        # Clear old data rows (values only; formats and dropdowns stay).
        for ($r = $firstRow; $r -le $lastRow; $r++)
        {
            foreach ($column in @('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'))
            {
                $cell = $sheet.Cells["$column$r"]
                $cell.Formula = $null
                $cell.Value = $null
            }
        }

        $sheet.Cells[$periodCell].Value = $Period.Description
        $inv = [System.Globalization.CultureInfo]::InvariantCulture

        $r = $firstRow
        foreach ($row in $Rows)
        {
            # Project name: API name, matched to the template's dropdown spelling if possible.
            $apiName = $ProjectNames[[string]$row.ProjectId]
            if (-not $apiName)
            {
                $apiName = "Project $( $row.ProjectId )"
                Write-Log -Message "No name found for project id $( $row.ProjectId )." -Level "WARN"
            }
            $projectName = Resolve-ProjectListName -ApiName $apiName -ListNames $listNames
            if (-not $projectName)
            {
                # Only happens for a project the app no longer lists as active.
                $projectName = $apiName
                if ($support)
                {
                    $projectLastRow = Add-ProjectListEntry -Support $support -Sheet $sheet -Column $projectColumn -FirstRow $projectFirstRow -LastRow $projectLastRow -Name $projectName
                    $listNames += $projectName
                    Write-Log -Message "Added project '$projectName' to the template's project list." -Level "INFO"
                }
            }

            # Date as text, like the template ("1/12/2026"); times as Excel time values
            # (a fraction of a day) so the h:mm format and the hours formula work.
            $sheet.Cells["A$r"].Value = $row.Date.ToString('d/M/yyyy', $inv)
            if ($row.Start)
            {
                $sheet.Cells["B$r"].Value = $row.Start.TimeOfDay.TotalDays
            }
            if ($row.End)
            {
                $sheet.Cells["C$r"].Value = $row.End.TimeOfDay.TotalDays
            }
            if ($row.LunchHours -gt 0)
            {
                $sheet.Cells["D$r"].Value = [double]$row.LunchHours
            }
            $sheet.Cells["E$r"].Formula = "(MOD((C$r-B$r),1)*24)-D$r"
            $sheet.Cells["F$r"].Value = $projectName
            $sheet.Cells["G$r"].Value = $row.Scope
            $sheet.Cells["H$r"].Value = $row.Rate
            $sheet.Cells["I$r"].Value = $(if ($row.Loa) { "Yes" } else { "No" })

            Write-Log -Message ("Row {0}: {1} {2}-{3} lunch {4} h, {5}, '{6}', {7}, LOA {8}" -f $r, $sheet.Cells["A$r"].Value, $row.Start.ToString('HH:mm'), $row.End.ToString('HH:mm'), $row.LunchHours, $projectName, $row.Scope, $row.Rate, $sheet.Cells["I$r"].Value) -Level "DEBUG"
            $r++
        }

        # Ask Excel to recalculate formulas (hours, totals) when the file is opened.
        $package.Workbook.FullCalcOnLoad = $true
        Close-ExcelPackage -ExcelPackage $package
        $saved = $true
    }
    finally
    {
        if (-not $saved)
        {
            Close-ExcelPackage -ExcelPackage $package -NoSave
        }
    }

    Write-Log -Message "Wrote $( $Rows.Count ) row(s) to $outputPath" -Level "INFO"
    return $outputPath
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Write-TimesheetExcel',
    'Get-TimesheetOutputPath'
)
