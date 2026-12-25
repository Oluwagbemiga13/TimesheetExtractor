# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

# Where the credentials are kept depends on the operating system (Get-Platform, Paths.psm1):
#
# Windows: config/secret.json. ConvertFrom-SecureString without -Key uses Windows DPAPI. The
#   encrypted text can only be decrypted by the same Windows user on the same machine. Copying
#   secret.json to another PC (or another user) is harmless, but it will not decrypt there:
#   Import-Credentials then asks for the credentials again and overwrites the file.
#
# macOS: the user's login Keychain, through Apple's 'security' command-line tool. Nothing is
#   written to the project folder. (On macOS and Linux, ConvertFrom-SecureString does NOT
#   encrypt; DPAPI exists only on Windows. That is why the Keychain is used there.)
#
# Linux: there is no standard secret store that is always available, so secret.json is used,
#   with a warning that it is not encrypted. Linux is not an officially supported platform.

# Name of the Keychain entries on macOS (one entry each for the username and the password).
$script:KeychainService = 'TimesheetExtractor'

class SecureCredentials
{
    [SecureString]$Username
    [SecureString]$Password

    SecureCredentials([SecureString]$username, [SecureString]$password)
    {
        $this.Username = $username
        $this.Password = $password
    }

    # Plain-text access, needed only at the moment the value is typed into the login form.
    # NetworkCredential works on Windows PowerShell 5.1 and PowerShell 7
    # (ConvertFrom-SecureString -AsPlainText exists only in PowerShell 7).
    # Never log the returned values.
    [string]
    GetPlainUsername()
    {
        return [System.Net.NetworkCredential]::new('', $this.Username).Password
    }

    [string]
    GetPlainPassword()
    {
        return [System.Net.NetworkCredential]::new('', $this.Password).Password
    }
}

function Set-KeychainValue
{
    # Stores one value in the macOS login Keychain (replacing an older one, -U).
    # The value is Base64-encoded so that any characters survive, and it is passed to
    # 'security' on standard input (interactive mode, -i) so that it never appears in the
    # process list, where other programs could read command lines.
    param (
        [string]$Account,
        [string]$Value
    )
    $encoded = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($Value))
    $command = "add-generic-password -U -s $script:KeychainService -a $Account -w $encoded"
    $output = $command | & security -i 2>&1
    $encoded = $null
    $command = $null
    if ((Get-KeychainValue -Account $Account) -ne $Value)
    {
        throw "Could not save the $Account in the Keychain: $( $output -join ' ' )"
    }
}

function Get-KeychainValue
{
    # Reads one value from the macOS login Keychain; $null if there is none.
    param ([string]$Account)
    $encoded = & security find-generic-password -s $script:KeychainService -a $Account -w 2>$null
    if ($LASTEXITCODE -ne 0 -or -not $encoded)
    {
        return $null
    }
    try
    {
        return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(([string]$encoded).Trim()))
    }
    catch
    {
        return $null
    }
}

function Export-EncryptedCredentials
{
    <#
    .SYNOPSIS
    Saves the credentials: encrypted secret file on Windows, Keychain on macOS.

    .DESCRIPTION
    On Windows (and Linux), serializes a SecureCredentials object using
    ConvertFrom-SecureString and writes the result to the secret file path,
    creating the file and its folder if needed. On macOS, stores both values in
    the login Keychain instead and does not write a file.

    .PARAMETER SecureCredentials
    A SecureCredentials object containing the username and password to encrypt.

    .PARAMETER RelativeFilePath
    Path to the secret file, relative to the project root. Defaults to config/secret.json.

    .OUTPUTS
    None

    .EXAMPLE
    Export-EncryptedCredentials -SecureCredentials $creds

    .EXAMPLE
    Export-EncryptedCredentials -SecureCredentials $creds -RelativeFilePath "config/my-secret.json"
    #>
    param (
        [Parameter(Mandatory = $true)]
        [SecureCredentials]$SecureCredentials,

        [Parameter(Mandatory = $false)]
        [string]$RelativeFilePath = "config/secret.json"
    )

    if ((Get-Platform) -eq 'MacOS')
    {
        # Plain text exists only for the moment it is handed to the Keychain.
        Set-KeychainValue -Account 'username' -Value $SecureCredentials.GetPlainUsername()
        Set-KeychainValue -Account 'password' -Value $SecureCredentials.GetPlainPassword()
        Write-Log -Message "Credentials stored in the macOS Keychain ($script:KeychainService)" -Level "INFO"
        return
    }
    if ((Get-Platform) -eq 'Linux')
    {
        Write-Log -Message "On Linux the saved password is NOT encrypted (no Windows DPAPI). Protect $( $RelativeFilePath ) yourself." -Level "WARN"
    }

    $filePath = Resolve-ProjectPath -Path $RelativeFilePath

    if (-not (Test-Path $filePath))
    {
        # -Force also creates any missing parent folders.
        New-Item -Path $filePath -ItemType File -Force | Out-Null
        Write-Log -Message "Secret file did not exist. Created new one at $( $filePath )" -Level "INFO"
    }

    $encryptedUsername = ConvertFrom-SecureString $SecureCredentials.Username
    $encryptedPassword = ConvertFrom-SecureString $SecureCredentials.Password
    $json = [PSCustomObject]@{
        username = $encryptedUsername
        password = $encryptedPassword
    }

    $jsonString = ConvertTo-Json $json
    Set-Content -Path $filePath -Value $jsonString -Encoding UTF8
    Write-Log -Message "Credentials stored" -Level "INFO"
}

function Get-CredentialFromInput
{
    <#
    .SYNOPSIS
    Prompts interactively for login credentials.

    .DESCRIPTION
    Reads a username and password from the console and returns a
    SecureCredentials object with both values stored as SecureStrings.
    Asks again while either value is empty.

    .PARAMETER Purpose
    Text shown to the user, saying what the credentials are for.

    .OUTPUTS
    SecureCredentials

    .EXAMPLE
    $creds = Get-CredentialFromInput -Purpose "the timesheet website"
    #>
    param (
        [Parameter(Mandatory = $false)]
        [string]$Purpose = "the website"
    )

    Write-Host ""
    Write-Host "Please enter your login for $Purpose."
    switch (Get-Platform)
    {
        'Windows' { Write-Host "It is saved encrypted on this computer, for your Windows user only." }
        'MacOS' { Write-Host "It is saved in your Mac's Keychain, for your user only." }
        default { Write-Host "It is saved on this computer (not encrypted on Linux)." }
    }

    # Read-Host adds ": " after the prompt by itself.
    do
    {
        $username = Read-Host "Username"
    } while ([string]::IsNullOrWhiteSpace($username))

    do
    {
        $password = Read-Host "Password" -AsSecureString
    } while ($password.Length -eq 0)

    # The username is not secret (it was typed visibly); it is stored as a SecureString only so
    # both values can be saved the same way. The password never exists as plain text here.
    $securedUsername = ConvertTo-SecureString $username.Trim() -AsPlainText -Force
    return [SecureCredentials]::new($securedUsername, $password)
}

function Import-Credentials
{
    <#
    .SYNOPSIS
    Loads the saved credentials, or asks for new ones interactively.

    .DESCRIPTION
    Reads credentials from the secret file (Windows) or the Keychain (macOS),
    see the notes at the top of this file, and converts values back to
    SecureStrings. Prompts for new credentials (and saves them) when the file
    does not exist or cannot be decrypted, for example when it was copied from
    another computer or user. Use -New to force prompting for fresh credentials
    and overwrite the existing secret file.

    .PARAMETER RelativeFilePath
    Path to the secret file, relative to the project root. Defaults to config/secret.json.

    .PARAMETER Purpose
    Text shown in the prompt, saying what the credentials are for.

    .PARAMETER New
    Forces creation of new credentials via interactive prompt.

    .OUTPUTS
    SecureCredentials

    .EXAMPLE
    $creds = Import-Credentials

    .EXAMPLE
    $creds = Import-Credentials -New
    #>
    param(
        [Parameter(Mandatory = $false)]
        [string]$RelativeFilePath = "config/secret.json",

        [Parameter(Mandatory = $false)]
        [string]$Purpose = "the website",

        [switch]$New
    )

    if ((Get-Platform) -eq 'MacOS' -and -not $New)
    {
        Write-Log -Message "Reading credentials from the macOS Keychain ($script:KeychainService)" -Level "DEBUG"
        $plainUsername = Get-KeychainValue -Account 'username'
        $plainPassword = Get-KeychainValue -Account 'password'
        if ($plainUsername -and $plainPassword)
        {
            $credentials = [SecureCredentials]::new(
                (ConvertTo-SecureString $plainUsername -AsPlainText -Force),
                (ConvertTo-SecureString $plainPassword -AsPlainText -Force))
            $plainPassword = $null
            Write-Log -Message "Credentials successfully imported." -Level "INFO"
            return $credentials
        }
        Write-Log -Message "No saved credentials in the Keychain yet." -Level "DEBUG"
    }

    $filePath = Resolve-ProjectPath -Path $RelativeFilePath

    if ((Get-Platform) -ne 'MacOS' -and -not $New -and (Test-Path $filePath))
    {
        Write-Log -Message "Importing credentials from $( $filePath )" -Level "DEBUG"
        try
        {
            $json = Get-Content $filePath -Raw -Encoding UTF8 | ConvertFrom-Json
            $secureUsername = ConvertTo-SecureString $json.username
            $securePassword = ConvertTo-SecureString $json.password
            Write-Log -Message "Credentials successfully imported." -Level "INFO"
            return [SecureCredentials]::new($secureUsername, $securePassword)
        }
        catch
        {
            # Typical cause: the file was encrypted by another Windows user or on another PC.
            Write-Log -Message "Saved credentials could not be read ($( $_.Exception.Message )). Asking for them again." -Level "WARN"
        }
    }

    $credentials = Get-CredentialFromInput -Purpose $Purpose
    Export-EncryptedCredentials -SecureCredentials $credentials -RelativeFilePath $RelativeFilePath
    return $credentials
}
