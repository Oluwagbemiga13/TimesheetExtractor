# Modules are loaded with Import-Module and $PSScriptRoot (this file's folder) instead of
# 'using module': in Windows PowerShell 5.1, 'using module ./X.psm1' inside a module looks for
# X.psm1 next to the calling script, not next to this file.
Import-Module (Join-Path $PSScriptRoot 'Paths.psm1')
Import-Module (Join-Path $PSScriptRoot 'Logger.psm1')

# How the secret file is protected:
# ConvertFrom-SecureString without -Key uses Windows DPAPI. The encrypted text can only be
# decrypted by the same Windows user on the same machine. Copying secret.json to another PC
# (or another user) is harmless, but it will not decrypt there: Import-Credentials then asks
# for the credentials again and overwrites the file.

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

function Export-EncryptedCredentials
{
    <#
    .SYNOPSIS
    Saves encrypted credentials to a JSON secret file.

    .DESCRIPTION
    Serializes a SecureCredentials object using ConvertFrom-SecureString and
    writes the result to the secret file path. Creates the file, and its
    folder, if they do not already exist.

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
    Write-Host "It is saved encrypted on this computer, for your Windows user only."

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
    Loads encrypted credentials from disk, or creates new ones interactively.

    .DESCRIPTION
    Reads credentials from the secret file and converts values back to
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

    $filePath = Resolve-ProjectPath -Path $RelativeFilePath

    if (-not $New -and (Test-Path $filePath))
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
