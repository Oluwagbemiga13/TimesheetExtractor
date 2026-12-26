# Updater.psm1 - keeps the program up to date without Git.
#
# At start, the version in version.json (in the program folder) is compared with version.json
# on GitHub. When GitHub has a higher version, the user is asked whether to update. The update
# downloads GitHub's ZIP of the repository, checks it, moves the current program files into
# backup\before-update-..., and copies the new ones in. If anything fails, the old files are
# put back. The user's own files are never touched: config.json, secret.json,
# user-settings.json, the timesheets, logs and backup folders (none of them are in the ZIP,
# and they are skipped even if they were).
#
# Nothing about the user is sent: the check is a plain download of a public file.
# A folder that is a Git checkout (has a .git folder) is never overwritten from the ZIP: the
# developer is told in orange and may let the program run "git pull --ff-only", which never
# merges or overwrites local work.
#
# Works on Windows PowerShell 5.1 and PowerShell 7, on Windows and macOS.

Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

Add-Type -AssemblyName System.Net.Http
Add-Type -AssemblyName System.IO.Compression.FileSystem

# Program-relative paths that belong to the user. An update never writes or removes these.
$script:UserPaths = @(
    'config/config.json',
    'config/secret.json',
    'config/user-settings.json'
)
$script:UserFolders = @('timesheets', 'logs', 'backup', 'data', 'browser-profile', '.git')

# Folders that are entirely the program's: files there that the new version no longer has
# are removed (moved to the backup), so old modules do not linger.
$script:ProgramFolders = @('modules', 'lib')

function Get-VersionInfo
{
    <#
    .SYNOPSIS
    Reads version.json in the program folder; $null if it is missing or unreadable.

    .OUTPUTS
    PSCustomObject with version, notes, repository, branch.
    #>
    param (
        [string]$Path = (Resolve-ProjectPath -Path 'version.json')
    )
    if (-not (Test-Path -LiteralPath $Path))
    {
        return $null
    }
    try
    {
        $info = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
        [void][version]$info.version
        return $info
    }
    catch
    {
        Write-Log -Message "Could not read $( $Path ): $( $_.Exception.Message )" -Level "DEBUG"
        return $null
    }
}

function New-UpdateClient
{
    # An HttpClient for GitHub's public files. It follows redirects and uses the system proxy.
    param ([int]$TimeoutSec)
    if ($PSVersionTable.PSEdition -ne 'Core')
    {
        # Windows PowerShell 5.1 may not offer TLS 1.2 by default; GitHub requires it.
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
    }
    $client = [System.Net.Http.HttpClient]::new()
    $client.Timeout = [TimeSpan]::FromSeconds($TimeoutSec)
    [void]$client.DefaultRequestHeaders.TryAddWithoutValidation('User-Agent', 'TimesheetExtractor-Updater')
    return $client
}

function Get-RemoteVersionInfo
{
    <#
    .SYNOPSIS
    Downloads version.json from GitHub; $null when it cannot be reached in time.
    #>
    param (
        [string]$Repository,
        [string]$Branch,
        [int]$TimeoutSec = 3
    )
    $url = "https://raw.githubusercontent.com/$Repository/$Branch/version.json"
    $client = New-UpdateClient -TimeoutSec $TimeoutSec
    try
    {
        $text = $client.GetStringAsync($url).GetAwaiter().GetResult()
        $info = $text | ConvertFrom-Json
        [void][version]$info.version
        return $info
    }
    catch
    {
        # Offline, blocked, slow or a bad file: never bother the user with it.
        Write-Log -Message "Update check: skipped, could not read $( $url ): $( $_.Exception.Message )" -Level "INFO"
        return $null
    }
    finally
    {
        $client.Dispose()
    }
}

function Get-RelativePath
{
    # Path of $Path below $Root, with forward slashes.
    param ([string]$Root, [string]$Path)
    $rootFull = [System.IO.Path]::GetFullPath($Root).TrimEnd('\', '/')
    $full = [System.IO.Path]::GetFullPath($Path)
    return $full.Substring($rootFull.Length + 1).Replace('\', '/')
}

function Test-UserPath
{
    # True for files that belong to the user and must never be replaced or removed.
    param ([string]$RelativePath)
    $rel = $RelativePath.ToLowerInvariant()
    if ($script:UserPaths -contains $rel)
    {
        return $true
    }
    $top = $rel.Split('/')[0]
    return ($script:UserFolders -contains $top)
}

function Test-UpdatePackage
{
    <#
    .SYNOPSIS
    Checks an unpacked update: right version, main files present, every script readable.
    Throws with a reason when something is wrong.
    #>
    param (
        [string]$Folder,
        [string]$ExpectedVersion
    )
    $info = Get-VersionInfo -Path (Join-Path $Folder 'version.json')
    if (-not $info)
    {
        throw "The download has no valid version.json."
    }
    if ([string]$info.version -ne $ExpectedVersion)
    {
        throw "The download is version $( $info.version ), expected $ExpectedVersion."
    }
    foreach ($required in @('Start-Extractor.ps1', 'modules', 'lib', 'config/config.json.example'))
    {
        if (-not (Test-Path -LiteralPath (Join-Path $Folder $required)))
        {
            throw "The download is incomplete: $required is missing."
        }
    }
    # Every script must parse: catches a cut-off or damaged download.
    foreach ($file in @(Get-ChildItem -LiteralPath $Folder -Recurse -File -Include '*.ps1', '*.psm1', '*.psd1'))
    {
        $tokens = $null
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
        if ($errors -and $errors.Count -gt 0)
        {
            throw "The download is damaged: $( $file.Name ) cannot be read ($( $errors[0].Message ))."
        }
    }
}

function Install-Update
{
    <#
    .SYNOPSIS
    Downloads and installs a version from GitHub, with a backup and roll-back.

    .PARAMETER Repository
    "owner/name" on GitHub.

    .PARAMETER Branch
    Branch to download, e.g. main.

    .PARAMETER ExpectedVersion
    The version that version.json on GitHub announced.

    .PARAMETER CurrentVersion
    The version being replaced (used in the backup folder's name).

    .PARAMETER ZipPath
    For tests: install from this ZIP instead of downloading.

    .OUTPUTS
    System.String - the backup folder.
    #>
    param (
        [string]$Repository,
        [string]$Branch,
        [string]$ExpectedVersion,
        [string]$CurrentVersion,
        [string]$ZipPath
    )

    $root = Get-ProjectRoot
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("TimesheetExtractor-update-" + [guid]::NewGuid().ToString('N'))
    New-Item -Path $temp -ItemType Directory -Force | Out-Null
    try
    {
        # 1. Download the ZIP of the branch (no Git needed).
        if (-not $ZipPath)
        {
            $ZipPath = Join-Path $temp 'update.zip'
            $url = "https://codeload.github.com/$Repository/zip/refs/heads/$Branch"
            Write-Log -Message "Downloading $url" -Level "DEBUG"
            $client = New-UpdateClient -TimeoutSec 120
            try
            {
                $response = $client.GetAsync($url, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
                if (-not $response.IsSuccessStatusCode)
                {
                    throw "GitHub answered HTTP $( [int]$response.StatusCode )."
                }
                $out = [System.IO.File]::Create($ZipPath)
                try
                {
                    $response.Content.CopyToAsync($out).GetAwaiter().GetResult()
                }
                finally
                {
                    $out.Dispose()
                }
            }
            finally
            {
                $client.Dispose()
            }
        }

        # 2. Unpack and check it before anything in the program folder is touched.
        $unpacked = Join-Path $temp 'unpacked'
        [System.IO.Compression.ZipFile]::ExtractToDirectory($ZipPath, $unpacked)
        # GitHub puts everything in one top folder, e.g. TimesheetExtractor-main.
        $tops = @(Get-ChildItem -LiteralPath $unpacked -Directory)
        $source = $unpacked
        if ($tops.Count -eq 1 -and @(Get-ChildItem -LiteralPath $unpacked -File).Count -eq 0)
        {
            $source = $tops[0].FullName
        }
        Test-UpdatePackage -Folder $source -ExpectedVersion $ExpectedVersion

        $newFiles = @(Get-ChildItem -LiteralPath $source -Recurse -File -Force | ForEach-Object {
            Get-RelativePath -Root $source -Path $_.FullName
        } | Where-Object { -not (Test-UserPath $_) })
        $newSet = @{}
        foreach ($rel in $newFiles)
        {
            $newSet[$rel.ToLowerInvariant()] = $true
        }

        # 3. Replace, keeping a record so that everything can be undone.
        $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
        $backup = Join-Path (Join-Path $root 'backup') "before-update-$CurrentVersion-$stamp"
        $moved = New-Object System.Collections.Generic.List[object]
        $added = New-Object System.Collections.Generic.List[string]
        try
        {
            # Old program files that the new version no longer has.
            foreach ($folder in $script:ProgramFolders)
            {
                $full = Join-Path $root $folder
                if (-not (Test-Path -LiteralPath $full))
                {
                    continue
                }
                foreach ($file in @(Get-ChildItem -LiteralPath $full -Recurse -File -Force))
                {
                    $rel = Get-RelativePath -Root $root -Path $file.FullName
                    if (-not $newSet[$rel.ToLowerInvariant()])
                    {
                        $moved.Add((Move-ToBackup -Root $root -Backup $backup -RelativePath $rel))
                    }
                }
            }
            # Every file of the new version. The old file is moved away first (a rename), so a
            # launcher that is running keeps reading its old copy.
            foreach ($rel in $newFiles)
            {
                $target = Join-Path $root $rel
                if (Test-Path -LiteralPath $target)
                {
                    $moved.Add((Move-ToBackup -Root $root -Backup $backup -RelativePath $rel))
                }
                $parent = Split-Path -Path $target -Parent
                if (-not (Test-Path -LiteralPath $parent))
                {
                    New-Item -Path $parent -ItemType Directory -Force | Out-Null
                }
                Copy-Item -LiteralPath (Join-Path $source $rel) -Destination $target -Force
                $added.Add($target)
            }
        }
        catch
        {
            $failure = $_
            Write-Log -Message "Update failed, restoring the previous version: $( $failure.Exception.Message )" -Level "ERROR" -NoConsole
            foreach ($target in $added)
            {
                Remove-Item -LiteralPath $target -Force -ErrorAction SilentlyContinue
            }
            foreach ($entry in $moved)
            {
                [System.IO.File]::Move($entry.Backup, $entry.Original)
            }
            # Only empty folders are left in the backup now.
            Remove-Item -LiteralPath $backup -Recurse -Force -ErrorAction SilentlyContinue
            throw $failure
        }

        # The Mac launchers must stay runnable (the ZIP's Unix permissions are not always kept).
        if ((Get-Platform) -ne 'Windows')
        {
            foreach ($launcher in @(Get-ChildItem -LiteralPath $root -Filter '*.command' -File))
            {
                & chmod +x $launcher.FullName
            }
        }

        Remove-OldBackup -Root $root -Keep 3
        Write-Log -Message "Updated from $CurrentVersion to $ExpectedVersion. Previous files: $backup" -Level "INFO"
        return $backup
    }
    finally
    {
        Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Move-ToBackup
{
    # Moves one program file into the backup folder, keeping its relative path.
    param ([string]$Root, [string]$Backup, [string]$RelativePath)
    $original = Join-Path $Root $RelativePath
    $destination = Join-Path $Backup $RelativePath
    $parent = Split-Path -Path $destination -Parent
    if (-not (Test-Path -LiteralPath $parent))
    {
        New-Item -Path $parent -ItemType Directory -Force | Out-Null
    }
    [System.IO.File]::Move($original, $destination)
    return [PSCustomObject]@{ Original = $original; Backup = $destination }
}

function Remove-OldBackup
{
    # Keeps the newest $Keep update backups and deletes older ones.
    param ([string]$Root, [int]$Keep)
    $folder = Join-Path $Root 'backup'
    if (-not (Test-Path -LiteralPath $folder))
    {
        return
    }
    $old = @(Get-ChildItem -LiteralPath $folder -Directory -Filter 'before-update-*' |
        Sort-Object -Property CreationTime -Descending | Select-Object -Skip $Keep)
    foreach ($dir in $old)
    {
        Remove-Item -LiteralPath $dir.FullName -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Write-Notice
{
    # A framed notice in orange (dark yellow; consoles have no orange) for developers.
    param ([string[]]$Lines)
    $line = "=" * 64
    Write-Host ""
    Write-Host $line -ForegroundColor DarkYellow
    foreach ($text in $Lines)
    {
        Write-Host "  $text" -ForegroundColor Yellow
    }
    Write-Host $line -ForegroundColor DarkYellow
}

function Invoke-GitUpdate
{
    <#
    .SYNOPSIS
    Updates a Git checkout with "git pull --ff-only", only when that is safe.

    .DESCRIPTION
    Never merges, rebases or overwrites local work. Refuses (and changes nothing)
    when Git is missing, a different branch is checked out, there are
    uncommitted changes to tracked files, or the pull cannot fast-forward.

    .OUTPUTS
    PSCustomObject with Success (bool) and Reason (string, plain words).
    #>
    param (
        [string]$Root,
        [string]$Branch
    )

    if (-not (Get-Command -Name git -CommandType Application -ErrorAction SilentlyContinue))
    {
        return [PSCustomObject]@{ Success = $false; Reason = "Git is not installed, or not on the PATH." }
    }

    # (No "| Select-Object -First 1" on git: it stops git early and makes its exit code fail.)
    $output = @(& git -C $Root rev-parse --abbrev-ref HEAD 2>&1)
    if ($LASTEXITCODE -ne 0)
    {
        return [PSCustomObject]@{ Success = $false; Reason = "Git could not read this folder: $( $output -join ' ' )" }
    }
    $current = ([string]$output[0]).Trim()
    if ($current -ne $Branch)
    {
        return [PSCustomObject]@{ Success = $false; Reason = "Branch '$current' is checked out; updates come from '$Branch'." }
    }

    # Uncommitted changes to tracked files would mix with the update: refuse.
    $changes = @(& git -C $Root status --porcelain --untracked-files=no 2>&1)
    if ($LASTEXITCODE -ne 0)
    {
        return [PSCustomObject]@{ Success = $false; Reason = "Git could not read this folder: $( $changes -join ' ' )" }
    }
    if ($changes.Count -gt 0)
    {
        $names = @($changes | Select-Object -First 5 | ForEach-Object { ([string]$_).Substring(3) }) -join ', '
        if ($changes.Count -gt 5)
        {
            $names += " and $( $changes.Count - 5 ) more"
        }
        return [PSCustomObject]@{ Success = $false; Reason = "You have changes that are not committed: $names. Commit or stash them first." }
    }

    # Fast-forward only: Git refuses rather than merging. No password prompts: a remote that
    # needs signing in fails at once instead of waiting for input.
    $previousPrompt = $env:GIT_TERMINAL_PROMPT
    $env:GIT_TERMINAL_PROMPT = '0'
    try
    {
        $output = @(& git -C $Root pull --ff-only 2>&1 | ForEach-Object { [string]$_ })
        $exit = $LASTEXITCODE
    }
    finally
    {
        $env:GIT_TERMINAL_PROMPT = $previousPrompt
    }
    Write-Log -Message "git pull --ff-only (exit $exit): $( $output -join ' | ' )" -Level "DEBUG"
    if ($exit -eq 0)
    {
        return [PSCustomObject]@{ Success = $true; Reason = "" }
    }

    $text = $output -join ' '
    $reason = switch -Regex ($text)
    {
        'fast-forward|diverg' { "Your branch has commits that are not on GitHub (it has diverged), so it cannot simply move forward."; break }
        'would be overwritten|untracked working tree' { "Files in the folder that Git does not track would be overwritten by the update."; break }
        'Authentication|could not read Username|Permission denied|terminal prompts disabled' { "Git needs you to sign in to GitHub."; break }
        'Could not resolve host|unable to access|Connection|timed out' { "Git could not reach GitHub."; break }
        'no tracking information|no such ref' { "This branch is not connected to the branch on GitHub."; break }
        default { "git pull failed: $( @($output | Where-Object { $_ } | Select-Object -First 1) )"; break }
    }
    return [PSCustomObject]@{ Success = $false; Reason = $reason }
}

function Read-UpdateChoice
{
    # Menu for a Git checkout: 1 = git pull, 2 = continue, 3 = quit.
    $answer = "2"
    try
    {
        $answer = Read-Host "  Choice [1]"
    }
    catch
    {
        Write-Log -Message "Cannot ask about the update here (non-interactive run)." -Level "DEBUG"
        return "2"
    }
    if ($null -eq $answer)
    {
        return "2"
    }
    $answer = ([string]$answer).Trim()
    if (-not $answer)
    {
        return "1"
    }
    return $answer
}

function Invoke-UpdateCheck
{
    <#
    .SYNOPSIS
    Checks GitHub for a newer version and, if the user agrees, installs it.

    .DESCRIPTION
    Silent when the check is turned off (update.checkAtStart = false), when
    version.json is missing, or when GitHub cannot be reached within a few
    seconds. Every outcome is written to the log.
    In a normal copy it asks "Update now? (Y/N)" and installs the ZIP from GitHub.
    In a Git checkout (a developer's folder) it shows an orange notice with three
    choices: update now with "git pull --ff-only", continue with the current
    version, or quit. A pull that is not safe is not done (see Invoke-GitUpdate).

    .PARAMETER Config
    The configuration from Import-Config.

    .OUTPUTS
    System.String - "Updated" (start the new version), "Quit" (the user chose to
    stop) or "None" (carry on).
    #>
    param (
        $Config
    )

    if ($Config -and $Config.PSObject.Properties['update'] -and $Config.update -and
        $Config.update.PSObject.Properties['checkAtStart'] -and $Config.update.checkAtStart -eq $false)
    {
        Write-Log -Message "Update check: skipped, turned off in config.json (update.checkAtStart)." -Level "INFO"
        return "None"
    }
    $root = Get-ProjectRoot
    $local = Get-VersionInfo
    if (-not $local -or -not $local.repository -or -not $local.branch)
    {
        Write-Log -Message "Update check: skipped, version.json is missing or incomplete." -Level "INFO"
        return "None"
    }

    $timeoutSec = 3
    if ($Config -and $Config.PSObject.Properties['update'] -and $Config.update -and
        $Config.update.PSObject.Properties['timeoutSec'] -and $Config.update.timeoutSec)
    {
        $timeoutSec = [int]$Config.update.timeoutSec
    }
    $remote = Get-RemoteVersionInfo -Repository $local.repository -Branch $local.branch -TimeoutSec $timeoutSec
    if (-not $remote)
    {
        # Get-RemoteVersionInfo has logged why.
        return "None"
    }
    if ([version]$remote.version -le [version]$local.version)
    {
        Write-Log -Message "Update check: version $( $local.version ) is up to date (GitHub has $( $remote.version ))." -Level "INFO"
        return "None"
    }
    Write-Log -Message "Update check: version $( $remote.version ) is available, this is $( $local.version )." -Level "INFO"

    $isGit = Test-Path -LiteralPath (Join-Path $root '.git')
    if ($isGit)
    {
        $lines = @(
            "A NEW VERSION IS AVAILABLE: $( $remote.version ) (this folder has $( $local.version ))."
        )
        if ($remote.notes)
        {
            $lines += "What's new: $( $remote.notes )"
        }
        $lines += @(
            "",
            "This folder is a Git checkout, so it is updated with git pull.",
            "",
            "  1) Update now (git pull)",
            "  2) Continue with the current version",
            "  3) Quit"
        )
        Write-Notice -Lines $lines
        $choice = Read-UpdateChoice
        switch ($choice)
        {
            '1'
            {
                Write-Host "  Running git pull --ff-only ..."
                $result = Invoke-GitUpdate -Root $root -Branch ([string]$local.branch)
                if ($result.Success)
                {
                    Write-Log -Message "Update check: updated with git pull to $( $remote.version )." -Level "INFO"
                    Write-Host "  Updated with git pull." -ForegroundColor Green
                    Write-Host ""
                    return "Updated"
                }
                Write-Log -Message "Update check: git pull not done: $( $result.Reason )" -Level "WARN" -NoConsole
                Write-Notice -Lines @(
                    "The update was not done, nothing was changed:",
                    $result.Reason,
                    "",
                    "To update by hand, run:",
                    "  cd `"$root`"",
                    "  git pull"
                )
                $again = $null
                try
                {
                    $again = Read-Host "  Continue with the current version? (Y/N) [Y]"
                }
                catch
                {
                    $again = "y"
                }
                if ($null -ne $again -and ([string]$again).Trim() -match '^(n|no)$')
                {
                    Write-Log -Message "Update check: user quit after a failed git pull." -Level "INFO"
                    return "Quit"
                }
                return "None"
            }
            '3'
            {
                Write-Log -Message "Update check: user chose to quit." -Level "INFO"
                return "Quit"
            }
            default
            {
                Write-Log -Message "Update check: user continued with $( $local.version )." -Level "INFO"
                return "None"
            }
        }
    }

    Write-Host ""
    Write-Host "  A new version of the program is available: $( $remote.version ) (you have $( $local.version ))." -ForegroundColor Cyan
    if ($remote.notes)
    {
        Write-Host "  What's new: $( $remote.notes )"
    }
    $answer = "n"
    try
    {
        $answer = Read-Host "  Update now? (Y/N)"
    }
    catch
    {
        Write-Log -Message "Cannot ask about the update here (non-interactive run)." -Level "DEBUG"
    }
    if ($answer -notmatch '^\s*(y|yes)\s*$')
    {
        Write-Log -Message "Update check: update to $( $remote.version ) declined; running $( $local.version )." -Level "INFO"
        return "None"
    }

    Write-Host "  Downloading and installing version $( $remote.version )..."
    try
    {
        [void](Install-Update -Repository $local.repository -Branch $local.branch -ExpectedVersion ([string]$remote.version) -CurrentVersion ([string]$local.version))
    }
    catch
    {
        Write-Log -Message "Update check: update failed: $( $_.Exception.Message )" -Level "WARN" -NoConsole
        Write-Host ""
        Write-Host "  The update did not work, so nothing was changed:" -ForegroundColor Yellow
        Write-Host "  $( $_.Exception.Message )" -ForegroundColor Yellow
        Write-Host "  The program continues with your current version. It will offer the update again next time."
        Write-Host ""
        return "None"
    }
    Write-Host "  Updated to version $( $remote.version ). Your settings, login and timesheets were kept." -ForegroundColor Green
    Write-Host ""
    return "Updated"
}

# Only these functions are visible to code that imports this module; the rest are helpers.
Export-ModuleMember -Function @(
    'Invoke-UpdateCheck',
    'Install-Update',
    'Get-VersionInfo'
)
