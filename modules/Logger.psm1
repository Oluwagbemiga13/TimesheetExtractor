# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')

$InformationPreference = 'Continue'

function Get-LoggerConfig
{
    <#
    .SYNOPSIS
    Loads logger settings from the application configuration file.

    .DESCRIPTION
    Reads config\config.json from the project root and returns
    the deserialized object consumed by the logging subsystem.
    Returns default logging settings when the file does not exist yet.
    (Logger cannot use Config.psm1 because Config.psm1 itself logs through Logger.)

    .OUTPUTS
    PSCustomObject

    .EXAMPLE
    $cfg = Get-LoggerConfig
    #>
    $configPath = Resolve-ProjectPath -Path (Join-Path "config" "config.json")
    if (-Not (Test-Path $configPath))
    {
        # Fresh copy without config.json yet: log with default settings so the start-up code
        # can create the file and explain what to do.
        Write-Verbose "Configuration file not found at path: $configPath. Using default logging settings."
        return [PSCustomObject]@{
            logging = [PSCustomObject]@{ level = "INFO"; file = "./logs/timesheet.log"; console = $true }
        }
    }
    try
    {
        # -Encoding UTF8: Windows PowerShell 5.1 would otherwise read the file as ANSI.
        $configContent = Get-Content -Path $configPath -Raw -Encoding UTF8
        $config = $configContent | ConvertFrom-Json
        Write-Verbose "Configuration loaded successfully."
        return $config
    }
    catch
    {
        Write-Error "Failed to load configuration: $_"
        throw "Failed to load configuration: $_"
    }

}

$script:config = Get-LoggerConfig

# Holds the active logger configuration, including the minimum log level and the target log file path.
class Logger
{
    [string]$LogLevel
    [string]$LogFile

    Logger([string]$LogLevel, [string]$LogFile)
    {
        $this.LogLevel = $LogLevel
        $this.LogFile = $LogFile
    }

}

# Represents a single structured log entry, including the invoker, severity level, timestamp, and message.
# Provides serialization to a formatted log line and deserialization from one via the static fromMessage method.
class Log
{
    [string]$Invoker
    [string]$Level
    [DateTime]$Timestamp
    [string]$Message

    Log([string]$Invoker, [string]$Level, [string]$Message)
    {
        $this.Invoker = $Invoker
        $this.Level = $Level
        $this.Timestamp = Get-Date
        $this.Message = $Message
    }

    [string]
    toMessage()
    {
        return "$($this.Timestamp.ToString('yyyy-MM-dd HH:mm:ss.fff') ) [$( $this.Level )] $( $this.Invoker ): $( $this.Message )"

    }

    [Log]
    static fromMessage([string]$logLine)
    {
        $pattern = '^(?<Timestamp>\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3}) \[(?<Level>\w+)\] (?<Invoker>[^:]+): (?<Message>.+)$'
        $match = [regex]::Match($logLine, $pattern)
        if ($match.Success)
        {
            return [Log]::new($match.Groups['Invoker'].Value, $match.Groups['Level'].Value, $match.Groups['Message'].Value)
        }
        throw "Failed to parse log line: $logLine"
    }
}


function Limit-LogFileSize
{
    <#
    .SYNOPSIS
    Shortens the log file when it has grown too big, keeping its newest part.

    .DESCRIPTION
    When the file is larger than MaxBytes, only its last KeepBytes are kept.
    The cut is moved forward to the start of the next line, so the file still
    begins with a whole log line. Only the part that is kept is read (the file
    is not loaded as a whole), so this is fast even for a very large file.
    The kept part is written to a temporary file first, which then replaces the
    log, so a failure halfway leaves the old log as it was.

    .PARAMETER Path
    Full path of the log file.

    .PARAMETER MaxBytes
    Size above which the file is shortened. Default 5 MB.

    .PARAMETER KeepBytes
    How much of the end of the file to keep. Default 1 MB.

    .OUTPUTS
    System.Boolean - $true when the file was shortened.

    .EXAMPLE
    Limit-LogFileSize -Path "C:\Tools\TimesheetExtractor\logs\timesheet.log"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [long]$MaxBytes = 5MB,
        [long]$KeepBytes = 1MB
    )

    $file = [System.IO.FileInfo]::new($Path)
    if (-not $file.Exists -or $file.Length -le $MaxBytes -or $KeepBytes -ge $file.Length)
    {
        return $false
    }

    $tempPath = "$Path.tmp"
    $source = $null
    $target = $null
    try
    {
        $source = [System.IO.FileStream]::new($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        [void]$source.Seek(-$KeepBytes, [System.IO.SeekOrigin]::End)

        # Skip the rest of the line that the cut falls into. Bytes after a line break (0x0A)
        # always start a whole UTF-8 character, so no character is cut in half either.
        $byte = $source.ReadByte()
        while ($byte -ne -1 -and $byte -ne 10)
        {
            $byte = $source.ReadByte()
        }

        $target = [System.IO.FileStream]::new($tempPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        # The kept text has no byte order mark; Add-Content and log readers do not need one.
        $source.CopyTo($target)
    }
    finally
    {
        if ($target)
        {
            $target.Dispose()
        }
        if ($source)
        {
            $source.Dispose()
        }
    }
    # Replace in one step (same folder, so it is a rename on every system). No backup file:
    # [NullString]::Value, because PowerShell would turn $null into "" for a string argument.
    try
    {
        [System.IO.File]::Replace($tempPath, $Path, [NullString]::Value)
    }
    catch
    {
        Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        throw
    }
    return $true
}

function New-Logger
{
    <#
    .SYNOPSIS
    Initializes the module-level logger instance.

    .DESCRIPTION
    Creates a Logger object and ensures the configured log file exists on disk.
    Called automatically by Write-Log when no logger has been initialized yet.

    .PARAMETER LogLevel
    Minimum severity level to record. One of: DEBUG, INFO, WARN, ERROR.

    .PARAMETER LogFile
    Path to the log file. Defaults to the value in config.logging.file.
    Relative paths are resolved against the project root.

    .OUTPUTS
    None

    .EXAMPLE
    New-Logger -LogLevel INFO -LogFile ".\logs\timesheet.log"
    #>
    [CmdletBinding()]
    param (
        [ValidateSet("DEBUG", "INFO", "WARN", "ERROR")]
        [string]$LogLevel = $script:config.logging.level,
        [string]$LogFile = $script:config.logging.file
    )
    if (-not $LogLevel)
    {
        $LogLevel = "INFO"
    }
    if (-not $LogFile)
    {
        $LogFile = "./logs/timesheet.log"
    }
    $LogFile = Resolve-ProjectPath -Path $LogFile
    Write-Verbose "Initializing logger with level: $LogLevel and file: $LogFile"
    [Logger]$script:Logger = [Logger]::new($LogLevel, $LogFile)

    if (-not (Test-Path -Path $LogFile))
    {
        Write-Verbose "Log file does not exist. Creating new log file at: $LogFile"
        New-Item -Path $LogFile -ItemType File -Force | Out-Null
    }
    elseif (-not $script:LogSizeChecked)
    {
        # Once per run, at start: keep the log from growing without end.
        $script:LogSizeChecked = $true
        $maxMB = 5
        $keepMB = 1
        if ($script:config.logging.PSObject.Properties['maxSizeMB'] -and $script:config.logging.maxSizeMB)
        {
            $maxMB = [double]$script:config.logging.maxSizeMB
        }
        if ($script:config.logging.PSObject.Properties['keepSizeMB'] -and $script:config.logging.keepSizeMB)
        {
            $keepMB = [double]$script:config.logging.keepSizeMB
        }
        try
        {
            if (Limit-LogFileSize -Path $LogFile -MaxBytes ([long]($maxMB * 1MB)) -KeepBytes ([long]($keepMB * 1MB)))
            {
                Write-Log -Message "The log file was larger than $maxMB MB; older entries were removed, the newest $keepMB MB were kept." -Level "INFO"
            }
        }
        catch
        {
            # A log that cannot be shortened (e.g. open in another program) must not stop the run.
            Write-Log -Message "Could not shorten the log file: $( $_.Exception.Message )" -Level "WARN"
        }
    }
}

function Write-ColoredInfo
{
    <#
    .SYNOPSIS
    Writes a colored message to the information stream.

    .DESCRIPTION
    On PowerShell 7.2+ the message goes to the information stream with ANSI
    color codes from $PSStyle. Windows PowerShell 5.1 has no $PSStyle, so there
    it falls back to Write-Host -ForegroundColor (which also writes to the
    information stream since PowerShell 5.0).
    Used internally by Write-Log to produce color-coded console output.

    .PARAMETER Message
    The text to display.

    .PARAMETER Color
    The foreground color to apply. Defaults to Cyan.
    Use a name that is valid both in $PSStyle.Foreground and in
    [System.ConsoleColor]: White, Yellow, Red, Cyan, Green, ...

    .OUTPUTS
    None

    .EXAMPLE
    Write-ColoredInfo -Message "Operation complete." -Color "Green"
    #>
    param([string]$Message, [string]$Color = "Cyan")
    if ($null -ne $PSStyle)
    {
        $ansiColor = $PSStyle.Foreground.$Color
        Write-Information "$ansiColor$Message$( $PSStyle.Reset )" -InformationAction Continue
    }
    else
    {
        Write-Host $Message -ForegroundColor $Color
    }
}

function Write-Log
{
    <#
    .SYNOPSIS
    Writes a structured log entry to file and optionally to the console.

    .DESCRIPTION
    Creates a timestamped log record, filters by the configured minimum level,
    appends to the log file, and writes color-coded console output when
    config.logging.console is enabled. Initializes the logger automatically
    if it has not been set up yet.

    .PARAMETER Message
    The log message text.

    .PARAMETER Level
    Severity level of the entry. One of: DEBUG, INFO, WARN, ERROR. Defaults to INFO.

    .PARAMETER NoConsole
    Write the entry to the log file only, e.g. when the user is shown the same thing in
    another form.

    .OUTPUTS
    None

    .EXAMPLE
    Write-Log -Message "Fetching complete." -Level INFO

    .EXAMPLE
    Write-Log -Message "Unexpected response code." -Level WARN
    #>
    param (
        [string]$Message,
        [ValidateSet("DEBUG", "INFO", "WARN", "ERROR")]
        [string]$Level = "INFO",
        [switch]$NoConsole
    )

    if (-not (Test-Path variable:script:Logger))
    {
        Write-Verbose "Logger not initialized. Initializing now."
        New-Logger
    }

    $logPriority = @{
        "DEBUG" = 1
        "INFO" = 2
        "WARN" = 3
        "ERROR" = 4
    }

    # Normalize "Debug" / "debug" to "DEBUG" so the file always shows one spelling.
    $Level = $Level.ToUpperInvariant()

    if ($logPriority[$Level] -lt $logPriority[$script:Logger.LogLevel])
    {
        return
    }

    $invoker =
    if ($MyInvocation.PSCommandPath)
    {
        Split-Path -Leaf $MyInvocation.PSCommandPath
    }
    elseif ($MyInvocation.ScriptName)
    {
        Split-Path -Leaf $MyInvocation.ScriptName
    }
    else
    {
        $MyInvocation.InvocationName
    }

    $logEntry = [Log]::new($invoker, $Level, $Message)
    $logLine = $logEntry.toMessage()
    Write-Verbose "Writing log entry: $logLine"
    Add-Content -Path $script:Logger.LogFile -Value $logLine -Encoding UTF8
    if ($script:config.logging.console -and -not $NoConsole)
    {
        switch ($Level)
        {
            "DEBUG" {
                Write-ColoredInfo -Message $logLine -Color "White"
            }
            "INFO" {
                Write-ColoredInfo -Message $logLine -Color "White"
            }
            "WARN" {
                Write-ColoredInfo -Message $logLine -Color "Yellow"
            }
            "ERROR" {
                Write-ColoredInfo -Message $logLine -Color "Red"
            }
        }
    }
}

function Get-LogFilePath
{
    <#
    .SYNOPSIS
    Returns the full path of the log file, or $null before the logger is set up.

    .EXAMPLE
    Write-Host "Log file: $( Get-LogFilePath )"
    #>
    if (Test-Path variable:script:Logger)
    {
        return $script:Logger.LogFile
    }
    return $null
}
