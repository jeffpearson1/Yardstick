<#
.SYNOPSIS
Secure storage and lifecycle management for the Intune app-registration
credentials (TenantID / ClientID / ClientSecret) used by Yardstick.

.DESCRIPTION
Credentials live in Windows Credential Manager as a single generic credential
rather than in plaintext inside preferences.yaml. The credential is stored under
a configurable target name (preferences key `credentialTarget`, default
"Yardstick:IntuneGraph") with the ClientID as the credential user name and a
small JSON document as the credential blob:

    { "tenantId": "...", "clientSecret": "...", "secretExpiresOn": "...", "lastNotifiedOn": "..." }

A certificate credential stores the certificate's thumbprint instead of a secret
("clientSecret": null, "certificateThumbprint": "..."), and its expiration is the
certificate's NotAfter date. The certificate itself, with its private key, stays
in the Windows certificate store; see YardstickCertificate.psm1.

Generic credentials are encrypted by Windows under the storing user's profile,
so only that user (on that machine) can read them back.

An expiration entered at setup time is used as-is. When none is stored, it is
discovered from Microsoft Graph if the app registration has Application.Read.All,
matching the secret to its passwordCredential by hint.

An optional SMTP account for emailDeliveryMethod 'smtp' is stored the same way,
under `smtpCredentialTarget` (default "Yardstick:Smtp"), with the SMTP user name
as the credential user name and the password as the blob.

An optional GitHub API token (a fine-grained personal access token) is stored
under "Yardstick:GitHub" with "github" as the credential user name and the token
as the blob. YardstickGitHub.psm1 attaches it to api.github.com calls only.

Recipe secret vaults (read by Get-Secrets) are stored one per credential, under
"Yardstick:Secret:<VaultName>", with the vault name as the credential user name
and the vault's key/value pairs as a JSON object in the blob.
#>

$Script:DefaultCredentialTarget = 'Yardstick:IntuneGraph'
$Script:DefaultSmtpCredentialTarget = 'Yardstick:Smtp'
$Script:DefaultGitHubCredentialTarget = 'Yardstick:GitHub'
$Script:SecretVaultTargetPrefix = 'Yardstick:Secret:'
$Script:DefaultExpirationWarningDays = 30
$Script:DefaultNotificationIntervalHours = 24

# ERROR_NOT_FOUND from CredReadW when no credential exists for the target.
$Script:CredNotFound = 1168


# No -Force, so an already-loaded copy is reused.
Import-Module (Join-Path $PSScriptRoot 'YardstickLog.psm1')
Import-Module (Join-Path $PSScriptRoot 'YardstickFederation.psm1')
Import-Module (Join-Path $PSScriptRoot 'YardstickCertificate.psm1')


function Get-YardstickCredentialKind {
    # What the credential signs in with, for operator-facing messages.
    param($InputObject)
    if (Test-YardstickCertificateCredential $InputObject) { return 'certificate' }
    return 'client secret'
}


function Write-CredentialLog {
    <#
    .SYNOPSIS
    Logs a credential message through Write-Log.
    #>
    param(
        [string]$Content,
        [switch]$Warning
    )

    Write-Log $Content -Level $(if ($Warning) { 'Warning' } else { 'Info' })
}


function Initialize-YardstickCredentialType {
    <#
    .SYNOPSIS
    Compiles the advapi32 Credential Manager P/Invoke wrapper once per session.

    .DESCRIPTION
    Windows Credential Manager has no built-in PowerShell cmdlets, and the
    third-party modules that wrap it are optional in this repo. Compiling the
    interop here keeps credential storage dependency-free.
    #>
    if ('YardstickCredentialNative' -as [type]) { return }

    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;

public static class YardstickCredentialNative
{
    private const uint CRED_TYPE_GENERIC = 1;
    private const uint CRED_PERSIST_LOCAL_MACHINE = 2;
    public const int MAX_CREDENTIAL_BLOB_SIZE = 2560;
    public const int ERROR_NOT_FOUND = 1168;

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct CREDENTIAL
    {
        public uint Flags;
        public uint Type;
        public IntPtr TargetName;
        public IntPtr Comment;
        public long LastWritten;
        public uint CredentialBlobSize;
        public IntPtr CredentialBlob;
        public uint Persist;
        public uint AttributeCount;
        public IntPtr Attributes;
        public IntPtr TargetAlias;
        public IntPtr UserName;
    }

    [DllImport("advapi32.dll", EntryPoint = "CredReadW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CredRead(string target, uint type, uint reservedFlag, out IntPtr credentialPtr);

    [DllImport("advapi32.dll", EntryPoint = "CredWriteW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CredWrite([In] ref CREDENTIAL userCredential, uint flags);

    [DllImport("advapi32.dll", EntryPoint = "CredDeleteW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CredDelete(string target, uint type, uint flags);

    [DllImport("advapi32.dll", EntryPoint = "CredFree")]
    private static extern void CredFree(IntPtr cred);

    public static bool Read(string target, out string userName, out string secret)
    {
        userName = null;
        secret = null;

        IntPtr credPtr = IntPtr.Zero;
        if (!CredRead(target, CRED_TYPE_GENERIC, 0, out credPtr))
        {
            int err = Marshal.GetLastWin32Error();
            if (err == ERROR_NOT_FOUND) { return false; }
            throw new InvalidOperationException("CredReadW failed for target '" + target + "' with Win32 error " + err + ".");
        }

        try
        {
            CREDENTIAL cred = (CREDENTIAL)Marshal.PtrToStructure(credPtr, typeof(CREDENTIAL));
            if (cred.UserName != IntPtr.Zero)
            {
                userName = Marshal.PtrToStringUni(cred.UserName);
            }
            if (cred.CredentialBlob != IntPtr.Zero && cred.CredentialBlobSize > 1)
            {
                secret = Marshal.PtrToStringUni(cred.CredentialBlob, (int)(cred.CredentialBlobSize / 2));
            }
            return true;
        }
        finally
        {
            CredFree(credPtr);
        }
    }

    public static void Write(string target, string userName, string secret, string comment)
    {
        byte[] blob = Encoding.Unicode.GetBytes(secret == null ? string.Empty : secret);
        if (blob.Length > MAX_CREDENTIAL_BLOB_SIZE)
        {
            throw new ArgumentException("Credential blob is " + blob.Length + " bytes, which exceeds the Windows limit of " + MAX_CREDENTIAL_BLOB_SIZE + " bytes.");
        }

        IntPtr blobPtr = Marshal.AllocHGlobal(blob.Length == 0 ? 1 : blob.Length);
        IntPtr targetPtr = Marshal.StringToHGlobalUni(target);
        IntPtr userPtr = Marshal.StringToHGlobalUni(string.IsNullOrEmpty(userName) ? " " : userName);
        IntPtr commentPtr = string.IsNullOrEmpty(comment) ? IntPtr.Zero : Marshal.StringToHGlobalUni(comment);

        try
        {
            Marshal.Copy(blob, 0, blobPtr, blob.Length);

            CREDENTIAL cred = new CREDENTIAL();
            cred.Flags = 0;
            cred.Type = CRED_TYPE_GENERIC;
            cred.TargetName = targetPtr;
            cred.Comment = commentPtr;
            cred.CredentialBlobSize = (uint)blob.Length;
            cred.CredentialBlob = blobPtr;
            cred.Persist = CRED_PERSIST_LOCAL_MACHINE;
            cred.AttributeCount = 0;
            cred.Attributes = IntPtr.Zero;
            cred.TargetAlias = IntPtr.Zero;
            cred.UserName = userPtr;

            if (!CredWrite(ref cred, 0))
            {
                throw new InvalidOperationException("CredWriteW failed for target '" + target + "' with Win32 error " + Marshal.GetLastWin32Error() + ".");
            }
        }
        finally
        {
            Array.Clear(blob, 0, blob.Length);
            for (int i = 0; i < blob.Length; i++) { Marshal.WriteByte(blobPtr, i, 0); }
            Marshal.FreeHGlobal(blobPtr);
            Marshal.FreeHGlobal(targetPtr);
            Marshal.FreeHGlobal(userPtr);
            if (commentPtr != IntPtr.Zero) { Marshal.FreeHGlobal(commentPtr); }
        }
    }

    public static bool Delete(string target)
    {
        if (CredDelete(target, CRED_TYPE_GENERIC, 0)) { return true; }
        int err = Marshal.GetLastWin32Error();
        if (err == ERROR_NOT_FOUND) { return false; }
        throw new InvalidOperationException("CredDeleteW failed for target '" + target + "' with Win32 error " + err + ".");
    }
}
'@
}


function Get-YardstickCredentialTarget {
    <#
    .SYNOPSIS
    Resolves the Credential Manager target name from preferences.

    .PARAMETER Preferences
    Parsed preferences.yaml hashtable. Optional.
    #>
    param(
        $Preferences
    )

    if ($Preferences -and -not [string]::IsNullOrWhiteSpace([string]$Preferences.credentialTarget)) {
        return [string]$Preferences.credentialTarget
    }
    return $Script:DefaultCredentialTarget
}


function ConvertTo-PlainSecret {
    <#
    .SYNOPSIS
    Normalizes a SecureString or String secret to a plain String.
    #>
    param($Secret)

    if ($null -eq $Secret) { return $null }
    if ($Secret -is [System.Security.SecureString]) {
        $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secret)
        try {
            return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
        } finally {
            [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        }
    }
    return [string]$Secret
}


function ConvertTo-CredentialDateTime {
    <#
    .SYNOPSIS
    Parses a stored or Graph-supplied timestamp into a local DateTime, or $null.
    #>
    param($Value)

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) { return $null }

    # ConvertFrom-Json hydrates ISO 8601 strings into DateTime already, in UTC.
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq [System.DateTimeKind]::Utc) { return $Value.ToLocalTime() }
        return $Value
    }

    [datetime]$parsed = [datetime]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::RoundtripKind
    if ([datetime]::TryParse([string]$Value, [cultureinfo]::InvariantCulture, $styles, [ref]$parsed)) {
        # Stored and Graph timestamps carry a Z; a bare date typed by an operator does not.
        if ($parsed.Kind -eq [System.DateTimeKind]::Utc) { return $parsed.ToLocalTime() }
        return $parsed
    }
    return $null
}


function Get-YardstickIntuneCredential {
    <#
    .SYNOPSIS
    Reads the stored Intune credential from Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name. Defaults to "Yardstick:IntuneGraph".

    .OUTPUTS
    PSCustomObject with Target, TenantID, ClientID, AuthType ('Secret' or
    'Certificate'), ClientSecret, CertificateThumbprint, SecretExpiresOn and
    LastNotifiedOn, or $null when no credential is stored. SecretExpiresOn is the
    certificate's expiry for a certificate credential.
    #>
    [CmdletBinding()]
    param(
        [string]$Target = $Script:DefaultCredentialTarget
    )

    Initialize-YardstickCredentialType

    $userName = $null
    $blob = $null
    if (-not [YardstickCredentialNative]::Read($Target, [ref]$userName, [ref]$blob)) {
        return $null
    }

    $tenantId = $null
    $clientSecret = $null
    $thumbprint = $null
    $expiresOn = $null
    $lastNotified = $null

    if (-not [string]::IsNullOrWhiteSpace($blob)) {
        $payload = $null
        try {
            $payload = $blob | ConvertFrom-Json -ErrorAction Stop
        } catch {
            $payload = $null
        }

        if ($payload -and ($payload.PSObject.Properties['clientSecret'] -or $payload.PSObject.Properties['certificateThumbprint'])) {
            $tenantId = [string]$payload.tenantId
            $clientSecret = if ($payload.PSObject.Properties['clientSecret'] -and $payload.clientSecret) { [string]$payload.clientSecret } else { $null }
            $thumbprint = if ($payload.PSObject.Properties['certificateThumbprint'] -and $payload.certificateThumbprint) { [string]$payload.certificateThumbprint } else { $null }
            $expiresOn = ConvertTo-CredentialDateTime $payload.secretExpiresOn
            $lastNotified = ConvertTo-CredentialDateTime $payload.lastNotifiedOn
        } else {
            # Credential written by hand or by an older layout: the blob is the raw secret.
            $clientSecret = $blob
        }
    }

    return [PSCustomObject]@{
        Target                = $Target
        TenantID              = $tenantId
        ClientID              = if ([string]::IsNullOrWhiteSpace($userName)) { $null } else { $userName.Trim() }
        AuthType              = if ($thumbprint) { 'Certificate' } else { 'Secret' }
        ClientSecret          = $clientSecret
        CertificateThumbprint = $thumbprint
        SecretExpiresOn       = $expiresOn
        LastNotifiedOn        = $lastNotified
    }
}


function Set-YardstickIntuneCredential {
    <#
    .SYNOPSIS
    Writes the Intune credential to Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name.

    .PARAMETER TenantID
    Entra tenant GUID (or domain name).

    .PARAMETER ClientID
    App registration application (client) ID.

    .PARAMETER ClientSecret
    Client secret value. Accepts a String or SecureString. Give this or
    -CertificateThumbprint, not both.

    .PARAMETER CertificateThumbprint
    Thumbprint of the certificate to sign in with instead of a client secret.

    .PARAMETER SecretExpiresOn
    Optional expiration date of the client secret. For a certificate it defaults to
    the certificate's NotAfter date when the certificate is in the store.

    .PARAMETER LastNotifiedOn
    Optional timestamp of the last expiration notification, used to throttle email.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [string]$Target = $Script:DefaultCredentialTarget,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$TenantID,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ClientID,

        $ClientSecret,

        [string]$CertificateThumbprint,

        [Nullable[datetime]]$SecretExpiresOn,

        [Nullable[datetime]]$LastNotifiedOn
    )

    Initialize-YardstickCredentialType

    $plainSecret = ConvertTo-PlainSecret $ClientSecret
    $hasSecret = -not [string]::IsNullOrWhiteSpace($plainSecret)
    $hasThumbprint = -not [string]::IsNullOrWhiteSpace($CertificateThumbprint)
    if ($hasSecret -and $hasThumbprint) {
        throw "Give either a ClientSecret or a CertificateThumbprint, not both."
    }
    if (-not $hasSecret -and -not $hasThumbprint) {
        throw "ClientSecret cannot be empty (or give a CertificateThumbprint)."
    }

    $thumbprint = $null
    if ($hasThumbprint) {
        $plainSecret = $null
        $thumbprint = ConvertTo-YardstickCertificateThumbprint $CertificateThumbprint
        if (-not $SecretExpiresOn) {
            try {
                $SecretExpiresOn = (Find-YardstickCertificate -Thumbprint $thumbprint -AllowExpired).NotAfter
            } catch {
                Write-CredentialLog "Could not read the expiry date of certificate ${thumbprint}: $($_.Exception.Message)" -Warning
            }
        }
    }

    $payload = [ordered]@{
        tenantId              = $TenantID.Trim()
        clientSecret          = $plainSecret
        certificateThumbprint = $thumbprint
        secretExpiresOn       = if ($SecretExpiresOn) { ([datetime]$SecretExpiresOn).ToUniversalTime().ToString('o') } else { $null }
        lastNotifiedOn        = if ($LastNotifiedOn) { ([datetime]$LastNotifiedOn).ToUniversalTime().ToString('o') } else { $null }
    }

    $blob = $payload | ConvertTo-Json -Compress

    if ($PSCmdlet.ShouldProcess($Target, "Write Yardstick Intune credential to Windows Credential Manager")) {
        [YardstickCredentialNative]::Write($Target, $ClientID.Trim(), $blob, "Yardstick Intune Graph credentials")
        Write-CredentialLog "Stored Intune credentials in Windows Credential Manager under target '$Target'."
    }
}


function Remove-YardstickIntuneCredential {
    <#
    .SYNOPSIS
    Deletes the stored Intune credential from Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [string]$Target = $Script:DefaultCredentialTarget
    )

    Initialize-YardstickCredentialType

    if ($PSCmdlet.ShouldProcess($Target, "Delete Yardstick Intune credential from Windows Credential Manager")) {
        if ([YardstickCredentialNative]::Delete($Target)) {
            Write-CredentialLog "Removed Intune credentials stored under target '$Target'."
            return $true
        }
        Write-CredentialLog "No Intune credentials were stored under target '$Target'."
        return $false
    }
}


function Register-YardstickIntuneCredential {
    <#
    .SYNOPSIS
    Prompts for the Intune app-registration credentials and stores them securely.

    .DESCRIPTION
    Interactive setup used the first time Yardstick runs on a machine, or any
    time the credentials need to be rotated. The client secret is collected as a
    SecureString so it never appears in the console or in PSReadLine history.

    .PARAMETER Target
    Credential Manager target name.

    .PARAMETER TenantID
    Pre-fills the tenant prompt (used when migrating values out of preferences.yaml).

    .PARAMETER ClientID
    Pre-fills the client ID prompt.

    .PARAMETER CertificateThumbprint
    Store a certificate credential with this thumbprint instead of asking whether
    to use a client secret or a certificate.

    .OUTPUTS
    The stored credential object.
    #>
    [CmdletBinding()]
    param(
        [string]$Target = $Script:DefaultCredentialTarget,
        [string]$TenantID,
        [string]$ClientID,
        [string]$CertificateThumbprint
    )

    Write-Host ""
    Write-Host "Yardstick needs Intune (Microsoft Graph) app-registration credentials." -ForegroundColor Cyan
    Write-Host "They will be stored in Windows Credential Manager under target '$Target'," -ForegroundColor Cyan
    Write-Host "encrypted for the current Windows user. Nothing is written to preferences.yaml." -ForegroundColor Cyan
    Write-Host ""

    $tenantPrompt = if ($TenantID) { "Tenant ID [$TenantID]" } else { "Tenant ID" }
    $tenantInput = Read-Host $tenantPrompt
    if ([string]::IsNullOrWhiteSpace($tenantInput)) { $tenantInput = $TenantID }
    if ([string]::IsNullOrWhiteSpace($tenantInput)) { throw "A Tenant ID is required." }

    $clientPrompt = if ($ClientID) { "Client ID [$ClientID]" } else { "Client ID" }
    $clientInput = Read-Host $clientPrompt
    if ([string]::IsNullOrWhiteSpace($clientInput)) { $clientInput = $ClientID }
    if ([string]::IsNullOrWhiteSpace($clientInput)) { throw "A Client ID is required." }

    if (-not $CertificateThumbprint) {
        $method = Read-Host "Sign in with a client secret (S) or a certificate (C)? [S]"
        if ($method -match '^\s*c') {
            $candidates = @(Get-YardstickClientCertificate)
            if ($candidates.Count -gt 0) {
                Write-Host "Certificates with a private key in Cert:\CurrentUser\My:" -ForegroundColor DarkGray
                foreach ($candidate in $candidates) {
                    Write-Host ("  {0}  {1}  (expires {2})" -f $candidate.Thumbprint, $candidate.Subject, $candidate.NotAfter.ToString('yyyy-MM-dd')) -ForegroundColor DarkGray
                }
            }
            $CertificateThumbprint = Read-Host "Certificate thumbprint"
            if ([string]::IsNullOrWhiteSpace($CertificateThumbprint)) { throw "A certificate thumbprint is required." }
        }
    }

    if ($CertificateThumbprint) {
        $certificate = Find-YardstickCertificate -Thumbprint $CertificateThumbprint
        Write-Host "Using certificate $(Get-YardstickCertificateLocation -Certificate $certificate)." -ForegroundColor DarkGray
        Set-YardstickIntuneCredential -Target $Target -TenantID $tenantInput -ClientID $clientInput -CertificateThumbprint $certificate.Thumbprint -SecretExpiresOn $certificate.NotAfter
        Write-Host ""
        return Get-YardstickIntuneCredential -Target $Target
    }

    $secureSecret = Read-Host "Client Secret" -AsSecureString
    if (-not $secureSecret -or $secureSecret.Length -eq 0) { throw "A Client Secret is required." }

    Write-Host "Client secret expiration date (e.g. 2027-01-31). Leave blank to detect it from Graph." -ForegroundColor DarkGray
    $expiryInput = Read-Host "Expires On"
    $expiresOn = $null
    if (-not [string]::IsNullOrWhiteSpace($expiryInput)) {
        $expiresOn = ConvertTo-CredentialDateTime $expiryInput
        if (-not $expiresOn) {
            Write-CredentialLog "Could not parse '$expiryInput' as a date. Expiration will be detected from Graph instead." -Warning
        }
    }

    Set-YardstickIntuneCredential -Target $Target -TenantID $tenantInput -ClientID $clientInput -ClientSecret $secureSecret -SecretExpiresOn $expiresOn
    Write-Host ""

    return Get-YardstickIntuneCredential -Target $Target
}


function Initialize-YardstickIntuneCredential {
    <#
    .SYNOPSIS
    Loads the Intune credentials for a Yardstick run and publishes them as globals.

    .DESCRIPTION
    Resolution order:
      0. Workload identity federation, when its environment variables are set.
         Nothing is read from Credential Manager or preferences.yaml; see
         Docs/FederatedIdentity.md.
      1. Windows Credential Manager (the supported location).
      2. Legacy TenantID / ClientId / ClientSecret keys in preferences.yaml, which
         are migrated into Credential Manager and then flagged for removal.
      3. An interactive prompt, unless -NoPrompt is specified.

    Sets $Global:TenantID, $Global:ClientID and $Global:ClientSecret (or, for a
    certificate credential, $Global:CertificateThumbprint) so
    Connect-YardstickGraph keeps working unchanged.

    .PARAMETER Preferences
    Parsed preferences.yaml hashtable.

    .PARAMETER NoPrompt
    Fail instead of prompting when no credential is stored. Use for scheduled runs.

    .PARAMETER Force
    Always prompt and overwrite the stored credential.

    .OUTPUTS
    The credential object in use.
    #>
    [CmdletBinding()]
    param(
        $Preferences,
        [switch]$NoPrompt,
        [switch]$Force
    )

    $federatedCredential = Get-YardstickFederatedCredential
    if ($federatedCredential) { return $federatedCredential }

    $target = Get-YardstickCredentialTarget -Preferences $Preferences

    $legacyTenant = if ($Preferences) { [string]$Preferences.TenantID } else { $null }
    $legacyClient = if ($Preferences) { [string]$Preferences.ClientID } else { $null }
    $legacySecret = if ($Preferences) { [string]$Preferences.ClientSecret } else { $null }
    $hasLegacy = -not ([string]::IsNullOrWhiteSpace($legacyTenant) -or [string]::IsNullOrWhiteSpace($legacyClient) -or [string]::IsNullOrWhiteSpace($legacySecret))

    if ($Force) {
        $credential = Register-YardstickIntuneCredential -Target $target -TenantID $legacyTenant -ClientID $legacyClient
    } else {
        $credential = Get-YardstickIntuneCredential -Target $target
    }

    if ($credential -and $hasLegacy) {
        Write-CredentialLog "preferences.yaml still contains TenantID/ClientId/ClientSecret values. Windows Credential Manager takes precedence - clear those keys from preferences.yaml." -Warning
    }

    if (-not $credential -and $hasLegacy) {
        Write-CredentialLog "Migrating Intune credentials from preferences.yaml into Windows Credential Manager..."
        Set-YardstickIntuneCredential -Target $target -TenantID $legacyTenant -ClientID $legacyClient -ClientSecret $legacySecret
        $credential = Get-YardstickIntuneCredential -Target $target
        Write-CredentialLog "Migration complete. Remove TenantID, ClientId and ClientSecret from preferences.yaml - they are no longer read once credentials are stored." -Warning
    }

    if (-not $credential) {
        if ($NoPrompt) {
            throw "No Intune credentials found in Windows Credential Manager under target '$target'. Run .\Set-YardstickCredential.ps1 to store them before running unattended."
        }
        $credential = Register-YardstickIntuneCredential -Target $target
    }

    # A hand-written credential (raw secret blob, no JSON) has no tenant of its own.
    if ([string]::IsNullOrWhiteSpace($credential.TenantID) -and -not [string]::IsNullOrWhiteSpace($legacyTenant)) {
        $credential.TenantID = $legacyTenant
    }

    $isCertificate = Test-YardstickCertificateCredential $credential
    $missing = @()
    if ([string]::IsNullOrWhiteSpace($credential.TenantID)) { $missing += 'TenantID' }
    if ([string]::IsNullOrWhiteSpace($credential.ClientID)) { $missing += 'ClientID' }
    if (-not $isCertificate -and [string]::IsNullOrWhiteSpace($credential.ClientSecret)) { $missing += 'ClientSecret' }
    if ($missing.Count -gt 0) {
        throw "Stored credential '$target' is incomplete (missing: $($missing -join ', ')). Run .\Set-YardstickCredential.ps1 to re-enter it."
    }

    $source = 'Windows Credential Manager'
    if ($isCertificate) {
        # Fail here, before any packaging work, rather than at the first Graph call.
        $certificate = Find-YardstickCertificate -Thumbprint $credential.CertificateThumbprint
        $source += ", signing in with certificate $(Get-YardstickCertificateLocation -Certificate $certificate)"
    }

    $Global:TenantID = $credential.TenantID
    $Global:ClientID = $credential.ClientID
    $Global:ClientSecret = if ($isCertificate) { $null } else { $credential.ClientSecret }
    $Global:CertificateThumbprint = if ($isCertificate) { $credential.CertificateThumbprint } else { $null }
    $Global:YardstickCredential = $credential

    Write-CredentialLog "Loaded Intune credentials for client $($credential.ClientID) from $source."
    return $credential
}


function Update-YardstickSecretExpiration {
    <#
    .SYNOPSIS
    Refreshes the stored client secret expiration date from Microsoft Graph.

    .DESCRIPTION
    For a certificate credential, records the certificate's NotAfter date; no Graph
    call is needed.

    For a client secret, does nothing when an expiration date is already stored. Otherwise reads the
    app registration's passwordCredentials and matches the one whose hint (first
    three characters) equals the stored secret's. Requires the app registration
    to hold Application.Read.All; if the call is denied the expiration stays
    unset, which is not an error.

    .PARAMETER Credential
    Credential object from Get-YardstickIntuneCredential.

    .OUTPUTS
    The credential object, with SecretExpiresOn refreshed when discovery succeeded.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Credential
    )

    if (Test-YardstickFederatedCredential $Credential) { return $Credential }
    if (Test-YardstickCertificateCredential $Credential) {
        try {
            $expiresOn = (Find-YardstickCertificate -Thumbprint $Credential.CertificateThumbprint -AllowExpired).NotAfter
            if ($Credential.SecretExpiresOn -ne $expiresOn) {
                Set-YardstickIntuneCredential -Target $Credential.Target `
                    -TenantID $Credential.TenantID `
                    -ClientID $Credential.ClientID `
                    -CertificateThumbprint $Credential.CertificateThumbprint `
                    -SecretExpiresOn $expiresOn `
                    -LastNotifiedOn $Credential.LastNotifiedOn
                $Credential.SecretExpiresOn = $expiresOn
            }
        } catch {
            Write-CredentialLog "Could not read the expiry date of certificate $($Credential.CertificateThumbprint): $($_.Exception.Message)" -Warning
        }
        return $Credential
    }
    if ($Credential.SecretExpiresOn) {
        return $Credential
    }

    if (-not (Get-Command -Name Invoke-YardstickGraphRequest -ErrorAction SilentlyContinue)) {
        return $Credential
    }

    try {
        $filter = [uri]::EscapeDataString("appId eq '$($Credential.ClientID)'")
        $apps = Invoke-YardstickGraphRequest -ApiVersion 'v1.0' -Resource "applications?`$filter=$filter&`$select=id,displayName,passwordCredentials"
        $app = @($apps) | Select-Object -First 1
        if (-not $app -or -not $app.passwordCredentials) {
            Write-CredentialLog "Graph returned no password credentials for client $($Credential.ClientID); using the stored expiration date."
            return $Credential
        }

        $hint = if ($Credential.ClientSecret.Length -ge 3) { $Credential.ClientSecret.Substring(0, 3) } else { $null }
        $match = $null
        if ($hint) {
            $match = @($app.passwordCredentials | Where-Object { $_.hint -eq $hint }) | Select-Object -First 1
        }
        if (-not $match) {
            # Fall back to the credential that stays valid longest, which is the
            # one an operator most likely just rotated to.
            $match = @($app.passwordCredentials | Sort-Object { [datetime]$_.endDateTime } -Descending) | Select-Object -First 1
        }
        if (-not $match) { return $Credential }

        $expiresOn = ConvertTo-CredentialDateTime $match.endDateTime
        if (-not $expiresOn) { return $Credential }

        if ($Credential.SecretExpiresOn -ne $expiresOn) {
            Set-YardstickIntuneCredential -Target $Credential.Target `
                -TenantID $Credential.TenantID `
                -ClientID $Credential.ClientID `
                -ClientSecret $Credential.ClientSecret `
                -CertificateThumbprint $Credential.CertificateThumbprint `
                -SecretExpiresOn $expiresOn `
                -LastNotifiedOn $Credential.LastNotifiedOn
            $Credential.SecretExpiresOn = $expiresOn
        }
    } catch {
        Write-CredentialLog "Could not read the client secret expiration from Graph ($($_.Exception.Message)). Grant Application.Read.All to the app registration for automatic expiration tracking, or set the date with .\Set-YardstickCredential.ps1."
    }

    return $Credential
}


function Test-YardstickSecretExpiration {
    <#
    .SYNOPSIS
    Warns (and optionally emails) when the Intune client secret or certificate
    expires soon.

    .PARAMETER Credential
    Credential object from Get-YardstickIntuneCredential.

    .PARAMETER Preferences
    Parsed preferences.yaml hashtable. Supplies credentialExpirationWarningDays
    (default 30) and the admin email address.

    .PARAMETER NoEmail
    Log the warning but do not send email.

    .OUTPUTS
    PSCustomObject with ExpiresOn, DaysRemaining, IsExpired, IsExpiring and Notified.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Credential,

        $Preferences,

        [switch]$NoEmail
    )

    $warningDays = $Script:DefaultExpirationWarningDays
    if ($Preferences -and ($Preferences.credentialExpirationWarningDays -as [int]) -gt 0) {
        $warningDays = [int]$Preferences.credentialExpirationWarningDays
    }

    $result = [PSCustomObject]@{
        ExpiresOn     = $Credential.SecretExpiresOn
        DaysRemaining = $null
        IsExpired     = $false
        IsExpiring    = $false
        Notified      = $false
    }

    if (Test-YardstickFederatedCredential $Credential) { return $result }
    $kind = Get-YardstickCredentialKind $Credential
    $rotate = if ($kind -eq 'certificate') {
        'Create a new certificate, upload it to the app registration and run .\Set-YardstickCredential.ps1 -CertificateThumbprint <new thumbprint>.'
    } else {
        'Rotate it and run .\Set-YardstickCredential.ps1.'
    }
    if (-not $Credential.SecretExpiresOn) {
        $remedy = if ($kind -eq 'certificate') { 'Check that the certificate is in the certificate store and run .\Set-YardstickCredential.ps1 -RefreshExpiration.' } else { 'Grant Application.Read.All to the app registration or record the date with .\Set-YardstickCredential.ps1.' }
        Write-CredentialLog "The expiration date of the Intune $kind is unknown. $remedy" -Warning
        return $result
    }

    # Whole calendar days, so "expires in 30 days" means the same thing to an
    # operator regardless of the time of day the run happens.
    $daysRemaining = ($Credential.SecretExpiresOn.Date - (Get-Date).Date).Days
    $result.DaysRemaining = $daysRemaining
    $result.IsExpired = $Credential.SecretExpiresOn -lt (Get-Date)
    $result.IsExpiring = $result.IsExpired -or ($daysRemaining -le $warningDays)

    if (-not $result.IsExpiring) {
        Write-CredentialLog "Intune $kind is valid for $daysRemaining more day(s) (expires $($Credential.SecretExpiresOn.ToString('yyyy-MM-dd')))."
        return $result
    }

    $message = if ($result.IsExpired) {
        "The Intune $kind for client $($Credential.ClientID) EXPIRED on $($Credential.SecretExpiresOn.ToString('yyyy-MM-dd')). Yardstick cannot authenticate until it is rotated."
    } else {
        "The Intune $kind for client $($Credential.ClientID) expires in $daysRemaining day(s) on $($Credential.SecretExpiresOn.ToString('yyyy-MM-dd')). $rotate"
    }
    Write-CredentialLog $message -Warning

    if ($NoEmail) { return $result }

    $intervalHours = $Script:DefaultNotificationIntervalHours
    if ($Preferences -and ($Preferences.credentialExpirationEmailIntervalHours -as [int]) -gt 0) {
        $intervalHours = [int]$Preferences.credentialExpirationEmailIntervalHours
    }
    if ($Credential.LastNotifiedOn -and $Credential.LastNotifiedOn.AddHours($intervalHours) -gt (Get-Date)) {
        Write-CredentialLog "Expiration email already sent within the last $intervalHours hour(s); skipping."
        return $result
    }

    if (Send-YardstickCredentialExpiryEmail -Preferences $Preferences -Credential $Credential -DaysRemaining $daysRemaining -IsExpired:$result.IsExpired) {
        $result.Notified = $true
        $now = Get-Date
        try {
            Set-YardstickIntuneCredential -Target $Credential.Target `
                -TenantID $Credential.TenantID `
                -ClientID $Credential.ClientID `
                -ClientSecret $Credential.ClientSecret `
                -CertificateThumbprint $Credential.CertificateThumbprint `
                -SecretExpiresOn $Credential.SecretExpiresOn `
                -LastNotifiedOn $now
            $Credential.LastNotifiedOn = $now
        } catch {
            Write-CredentialLog "Failed to record the expiration notification timestamp: $($_.Exception.Message)" -Warning
        }
    }

    return $result
}


function Get-YardstickAdminEmailRecipient {
    <#
    .SYNOPSIS
    Resolves the admin notification address, falling back to the report recipient.
    #>
    param($Preferences)

    if (-not $Preferences) { return @() }
    $recipients = if ($Preferences.adminEmailRecipient) { $Preferences.adminEmailRecipient } else { $Preferences.emailRecipient }
    return @($recipients | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
}


function Send-YardstickCredentialExpiryEmail {
    <#
    .SYNOPSIS
    Emails the Yardstick administrator that the Intune client secret or
    certificate is expiring.

    .DESCRIPTION
    Delivers through the same transport as Send-YardstickEmailReport (Outlook COM,
    or SMTP when emailDeliveryMethod is 'smtp'). Sending is gated
    on credentialExpirationEmailEnabled when present, otherwise on
    emailNotificationEnabled.

    .OUTPUTS
    Boolean indicating whether the email was sent.
    #>
    [CmdletBinding()]
    param(
        $Preferences,

        [Parameter(Mandatory = $true)]
        $Credential,

        [int]$DaysRemaining,

        [switch]$IsExpired
    )

    if (-not $Preferences) { return $false }

    $enabled = if ($null -ne $Preferences.credentialExpirationEmailEnabled) {
        [bool]$Preferences.credentialExpirationEmailEnabled
    } else {
        [bool]$Preferences.emailNotificationEnabled
    }
    if (-not $enabled) {
        Write-CredentialLog "Credential expiration email notifications are disabled in preferences."
        return $false
    }

    $recipients = Get-YardstickAdminEmailRecipient -Preferences $Preferences
    if ($recipients.Count -eq 0) {
        Write-CredentialLog "No adminEmailRecipient or emailRecipient configured; cannot send the expiration notice." -Warning
        return $false
    }

    $expiresOn = $Credential.SecretExpiresOn.ToString('yyyy-MM-dd')
    $kind = Get-YardstickCredentialKind $Credential
    $headline = if ($IsExpired) { "Intune $kind has EXPIRED" } else { "Intune $kind expires in $DaysRemaining day(s)" }
    $instructions = if ($kind -eq 'certificate') {
        @"
            <p>Create a new certificate on the Yardstick host, upload its public key (.cer) to the app
               registration in Entra ID, then store its thumbprint by running:</p>
            <pre style="background-color:#ffffff; padding:10px; border:1px solid #dee2e6;">.\Set-YardstickCredential.ps1 -CertificateThumbprint &lt;new thumbprint&gt;</pre>
"@
    } else {
        @"
            <p>Create a new client secret on the app registration in Entra ID, then store it on the
               Yardstick host by running:</p>
            <pre style="background-color:#ffffff; padding:10px; border:1px solid #dee2e6;">.\Set-YardstickCredential.ps1</pre>
"@
    }
    $accent = if ($IsExpired) { '#dc3545' } else { '#e0a800' }

    $body = @"
<html>
<body style="font-family: Segoe UI, Arial, sans-serif; background-color:#e9ecef; margin:0; padding:20px;">
    <div style="max-width:640px; margin:0 auto; background-color:#f8f9fa; border:1px solid #dee2e6;">
        <div style="background-color:#46C4DD; color:#ffffff; padding:15px;">
            <h2 style="margin:0;">Yardstick Credential Alert</h2>
        </div>
        <div style="padding:20px;">
            <p style="border-left:4px solid $accent; background-color:#ffffff; padding:12px; margin:0 0 16px 0;">
                <strong>$headline</strong>
            </p>
            <table cellpadding="6" cellspacing="0" style="border-collapse:collapse;">
                <tr><td><strong>Tenant ID</strong></td><td>$($Credential.TenantID)</td></tr>
                <tr><td><strong>Client ID</strong></td><td>$($Credential.ClientID)</td></tr>
                <tr><td><strong>$(if ($kind -eq 'certificate') { 'Certificate expires' } else { 'Secret expires' })</strong></td><td>$expiresOn</td></tr>
                <tr><td><strong>Days remaining</strong></td><td>$DaysRemaining</td></tr>
                <tr><td><strong>Machine</strong></td><td>$env:COMPUTERNAME</td></tr>
                <tr><td><strong>Credential target</strong></td><td>$($Credential.Target)</td></tr>
            </table>
$instructions
            <p style="color:#6c757d; font-size:0.9em;">Generated automatically by Yardstick.</p>
        </div>
    </div>
</body>
</html>
"@

    try {
        $method = if (Get-Command -Name Get-YardstickEmailDeliveryMethod -ErrorAction SilentlyContinue) {
            Get-YardstickEmailDeliveryMethod -Preferences $Preferences
        } elseif ($Preferences.emailDeliveryMethod) {
            ([string]$Preferences.emailDeliveryMethod).Trim().ToLowerInvariant()
        } else {
            'outlook'
        }

        if ($method -eq 'smtp') {
            if (-not (Get-Command -Name Send-YardstickSmtpMessage -ErrorAction SilentlyContinue)) {
                Write-CredentialLog "SMTP delivery requires YardstickSupport.psm1; cannot send the credential expiration notice." -Warning
                return $false
            }
            Send-YardstickSmtpMessage -Preferences $Preferences -To $recipients -Subject "Yardstick: $headline" -HtmlBody $body
            Write-CredentialLog "Credential expiration notice sent via SMTP to $($recipients -join ', ')."
            return $true
        }

        if ((Get-Command -Name Test-OutlookAvailability -ErrorAction SilentlyContinue) -and -not (Test-OutlookAvailability)) {
            Write-CredentialLog "Outlook is not available; cannot send the credential expiration notice." -Warning
            return $false
        }

        $outlook = New-Object -ComObject "Outlook.Application"
        $mail = $outlook.CreateItem(0)
        $mail.To = ($recipients -join "; ")
        $mail.Subject = "Yardstick: $headline"
        if ($Preferences.emailSendFromAddress) {
            $mail.SentOnBehalfOfName = $Preferences.emailSendFromAddress
        }
        $mail.HTMLBody = $body
        $mail.Send()

        Write-CredentialLog "Credential expiration notice sent to $($recipients -join ', ')."
        return $true
    } catch {
        Write-CredentialLog "Failed to send the credential expiration notice: $($_.Exception.Message)" -Warning
        return $false
    } finally {
        $mail = $null
        $outlook = $null
        [System.GC]::Collect()
    }
}


function Get-YardstickSmtpCredentialTarget {
    <#
    .SYNOPSIS
    Resolves the Credential Manager target name for the SMTP credential from preferences.

    .PARAMETER Preferences
    Parsed preferences.yaml hashtable. Optional.
    #>
    param(
        $Preferences
    )

    if ($Preferences -and -not [string]::IsNullOrWhiteSpace([string]$Preferences.smtpCredentialTarget)) {
        return [string]$Preferences.smtpCredentialTarget
    }
    return $Script:DefaultSmtpCredentialTarget
}


function Get-YardstickSmtpCredential {
    <#
    .SYNOPSIS
    Reads the stored SMTP credential from Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name. Defaults to "Yardstick:Smtp".

    .OUTPUTS
    PSCredential, or $null when no SMTP credential is stored.
    #>
    [CmdletBinding()]
    param(
        [string]$Target = $Script:DefaultSmtpCredentialTarget
    )

    Initialize-YardstickCredentialType

    $userName = $null
    $password = $null
    if (-not [YardstickCredentialNative]::Read($Target, [ref]$userName, [ref]$password)) {
        return $null
    }
    if ([string]::IsNullOrWhiteSpace($userName) -or [string]::IsNullOrEmpty($password)) {
        return $null
    }

    $securePassword = [System.Net.NetworkCredential]::new('', $password).SecurePassword
    return [System.Management.Automation.PSCredential]::new($userName.Trim(), $securePassword)
}


function Set-YardstickSmtpCredential {
    <#
    .SYNOPSIS
    Writes the SMTP credential to Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name.

    .PARAMETER UserName
    SMTP account user name.

    .PARAMETER Password
    SMTP account password. Accepts a String or SecureString.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '',
        Justification = 'Password takes a SecureString or a String; the value is written straight to Credential Manager.')]
    param(
        [string]$Target = $Script:DefaultSmtpCredentialTarget,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$UserName,

        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        $Password
    )

    Initialize-YardstickCredentialType

    $plainPassword = ConvertTo-PlainSecret $Password
    if ([string]::IsNullOrEmpty($plainPassword)) {
        throw "Password cannot be empty."
    }

    if ($PSCmdlet.ShouldProcess($Target, "Write Yardstick SMTP credential to Windows Credential Manager")) {
        [YardstickCredentialNative]::Write($Target, $UserName.Trim(), $plainPassword, "Yardstick SMTP credentials")
        Write-CredentialLog "Stored SMTP credentials in Windows Credential Manager under target '$Target'."
    }
}


function Remove-YardstickSmtpCredential {
    <#
    .SYNOPSIS
    Deletes the stored SMTP credential from Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [string]$Target = $Script:DefaultSmtpCredentialTarget
    )

    Initialize-YardstickCredentialType

    if ($PSCmdlet.ShouldProcess($Target, "Delete Yardstick SMTP credential from Windows Credential Manager")) {
        if ([YardstickCredentialNative]::Delete($Target)) {
            Write-CredentialLog "Removed SMTP credentials stored under target '$Target'."
            return $true
        }
        Write-CredentialLog "No SMTP credentials were stored under target '$Target'."
        return $false
    }
}


function Register-YardstickSmtpCredential {
    <#
    .SYNOPSIS
    Prompts for the SMTP account credentials and stores them securely.

    .DESCRIPTION
    Only needed when the SMTP server requires authentication. Without a stored
    credential, Yardstick relays anonymously. The password is collected as a
    SecureString so it never appears in the console or in PSReadLine history.

    .PARAMETER Target
    Credential Manager target name.

    .OUTPUTS
    The stored PSCredential.
    #>
    [CmdletBinding()]
    param(
        [string]$Target = $Script:DefaultSmtpCredentialTarget
    )

    Write-Host ""
    Write-Host "SMTP credentials will be stored in Windows Credential Manager under target '$Target'," -ForegroundColor Cyan
    Write-Host "encrypted for the current Windows user. Nothing is written to preferences.yaml." -ForegroundColor Cyan
    Write-Host ""

    $userInput = Read-Host "SMTP user name"
    if ([string]::IsNullOrWhiteSpace($userInput)) { throw "An SMTP user name is required." }

    $securePassword = Read-Host "SMTP password" -AsSecureString
    if (-not $securePassword -or $securePassword.Length -eq 0) { throw "An SMTP password is required." }

    Set-YardstickSmtpCredential -Target $Target -UserName $userInput -Password $securePassword
    Write-Host ""

    return Get-YardstickSmtpCredential -Target $Target
}


function Get-YardstickGitHubToken {
    <#
    .SYNOPSIS
    Reads the stored GitHub API token from Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name. Defaults to "Yardstick:GitHub".

    .OUTPUTS
    The token as a string, or $null when none is stored.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string]$Target = $Script:DefaultGitHubCredentialTarget
    )

    Initialize-YardstickCredentialType

    $userName = $null
    $token = $null
    if (-not [YardstickCredentialNative]::Read($Target, [ref]$userName, [ref]$token)) {
        return $null
    }
    if ([string]::IsNullOrWhiteSpace($token)) {
        return $null
    }
    return $token.Trim()
}


function Set-YardstickGitHubToken {
    <#
    .SYNOPSIS
    Writes the GitHub API token to Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name.

    .PARAMETER Token
    The personal access token. Accepts a String or SecureString.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [string]$Target = $Script:DefaultGitHubCredentialTarget,

        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        $Token
    )

    Initialize-YardstickCredentialType

    $plainToken = ConvertTo-PlainSecret $Token
    if ([string]::IsNullOrWhiteSpace($plainToken)) {
        throw "Token cannot be empty."
    }

    if ($PSCmdlet.ShouldProcess($Target, "Write Yardstick GitHub token to Windows Credential Manager")) {
        [YardstickCredentialNative]::Write($Target, 'github', $plainToken.Trim(), "Yardstick GitHub API token")
        Write-CredentialLog "Stored the GitHub API token in Windows Credential Manager under target '$Target'."
    }
}


function Remove-YardstickGitHubToken {
    <#
    .SYNOPSIS
    Deletes the stored GitHub API token from Windows Credential Manager.

    .PARAMETER Target
    Credential Manager target name.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [string]$Target = $Script:DefaultGitHubCredentialTarget
    )

    Initialize-YardstickCredentialType

    if ($PSCmdlet.ShouldProcess($Target, "Delete Yardstick GitHub token from Windows Credential Manager")) {
        if ([YardstickCredentialNative]::Delete($Target)) {
            Write-CredentialLog "Removed the GitHub API token stored under target '$Target'."
            return $true
        }
        Write-CredentialLog "No GitHub API token was stored under target '$Target'."
        return $false
    }
}


function Register-YardstickGitHubToken {
    <#
    .SYNOPSIS
    Prompts for a GitHub API token and stores it securely.

    .DESCRIPTION
    Optional. Without a token, Yardstick calls the GitHub API anonymously, which
    GitHub limits to 60 requests an hour per IP address - about one full run. A
    token raises that to 5,000. The token is collected as a SecureString so it
    never appears in the console or in PSReadLine history.

    .PARAMETER Target
    Credential Manager target name.

    .OUTPUTS
    The stored token.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string]$Target = $Script:DefaultGitHubCredentialTarget
    )

    Write-Host ""
    Write-Host "Create a fine-grained personal access token at https://github.com/settings/personal-access-tokens/new" -ForegroundColor Cyan
    Write-Host "with Repository access 'Public repositories (read-only)', no permissions, and an expiration date." -ForegroundColor Cyan
    Write-Host "GitHub's terms allow one token per installation: do not share it with other Yardstick servers." -ForegroundColor Cyan
    Write-Host ""
    Write-Host "The token will be stored in Windows Credential Manager under target '$Target'," -ForegroundColor Cyan
    Write-Host "encrypted for the current Windows user. Store it as the account that runs Yardstick." -ForegroundColor Cyan
    Write-Host ""

    $secureToken = Read-Host "GitHub token" -AsSecureString
    if (-not $secureToken -or $secureToken.Length -eq 0) { throw "A GitHub token is required." }

    Set-YardstickGitHubToken -Target $Target -Token $secureToken
    Write-Host ""

    return Get-YardstickGitHubToken -Target $Target
}


function Get-YardstickSecretVaultTarget {
    <#
    .SYNOPSIS
    Returns the Credential Manager target name that holds a recipe secret vault.

    .PARAMETER VaultName
    Name of the vault, as passed to Get-Secrets.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$VaultName
    )

    return "$($Script:SecretVaultTargetPrefix)$($VaultName.Trim())"
}


function Get-YardstickSecretVault {
    <#
    .SYNOPSIS
    Reads a recipe secret vault from Windows Credential Manager.

    .PARAMETER VaultName
    Name of the vault.

    .OUTPUTS
    Hashtable of the vault's secrets, or $null when the vault is not stored.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$VaultName
    )

    Initialize-YardstickCredentialType

    $target = Get-YardstickSecretVaultTarget -VaultName $VaultName
    $userName = $null
    $blob = $null
    if (-not [YardstickCredentialNative]::Read($target, [ref]$userName, [ref]$blob)) {
        return $null
    }
    if ([string]::IsNullOrWhiteSpace($blob)) {
        return @{}
    }

    try {
        $secrets = $blob | ConvertFrom-Json -AsHashtable -ErrorAction Stop
    } catch {
        throw "The secret vault stored under target '$target' is not valid JSON. Re-enter it with .\Set-YardstickCredential.ps1 -Secret $VaultName."
    }
    if ($secrets -isnot [hashtable]) {
        throw "The secret vault stored under target '$target' is not a set of named secrets. Re-enter it with .\Set-YardstickCredential.ps1 -Secret $VaultName."
    }
    return $secrets
}


function Set-YardstickSecretVault {
    <#
    .SYNOPSIS
    Writes a recipe secret vault to Windows Credential Manager, replacing any stored copy.

    .PARAMETER VaultName
    Name of the vault.

    .PARAMETER Secrets
    Hashtable of secret names to values. Values may be Strings or SecureStrings.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$VaultName,

        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Secrets
    )

    Initialize-YardstickCredentialType

    if ($Secrets.Count -eq 0) {
        throw "A secret vault needs at least one secret."
    }

    $payload = [ordered]@{}
    foreach ($key in $Secrets.Keys) {
        $payload[[string]$key] = ConvertTo-PlainSecret $Secrets[$key]
    }
    $blob = $payload | ConvertTo-Json -Compress

    $target = Get-YardstickSecretVaultTarget -VaultName $VaultName
    if ($PSCmdlet.ShouldProcess($target, "Write Yardstick secret vault to Windows Credential Manager")) {
        [YardstickCredentialNative]::Write($target, $VaultName.Trim(), $blob, "Yardstick recipe secrets")
        Write-CredentialLog "Stored secret vault '$VaultName' in Windows Credential Manager under target '$target'."
    }
}


function Remove-YardstickSecretVault {
    <#
    .SYNOPSIS
    Deletes a recipe secret vault from Windows Credential Manager.

    .PARAMETER VaultName
    Name of the vault.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$VaultName
    )

    Initialize-YardstickCredentialType

    $target = Get-YardstickSecretVaultTarget -VaultName $VaultName
    if ($PSCmdlet.ShouldProcess($target, "Delete Yardstick secret vault from Windows Credential Manager")) {
        if ([YardstickCredentialNative]::Delete($target)) {
            Write-CredentialLog "Removed secret vault '$VaultName' stored under target '$target'."
            return $true
        }
        Write-CredentialLog "No secret vault '$VaultName' was stored under target '$target'."
        return $false
    }
}


function Register-YardstickSecretVault {
    <#
    .SYNOPSIS
    Prompts for the secrets in a recipe vault and stores them securely.

    .DESCRIPTION
    Starts from the vault's stored secrets, if any, so a single secret can be
    rotated without re-entering the rest. Each value is collected as a
    SecureString so it never appears in the console or in PSReadLine history.

    .PARAMETER VaultName
    Name of the vault.

    .OUTPUTS
    Hashtable of the stored secrets.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$VaultName
    )

    $target = Get-YardstickSecretVaultTarget -VaultName $VaultName
    $secrets = Get-YardstickSecretVault -VaultName $VaultName
    if (-not $secrets) { $secrets = @{} }

    Write-Host ""
    Write-Host "Secrets for vault '$VaultName' will be stored in Windows Credential Manager under" -ForegroundColor Cyan
    Write-Host "target '$target', encrypted for the current Windows user." -ForegroundColor Cyan
    if ($secrets.Count -gt 0) {
        Write-Host "Already stored: $(@($secrets.Keys | Sort-Object) -join ', '). Enter a stored name to replace its value." -ForegroundColor Cyan
    }
    Write-Host "Leave the name blank when you are done." -ForegroundColor Cyan
    Write-Host ""

    while ($true) {
        $name = Read-Host "Secret name"
        if ([string]::IsNullOrWhiteSpace($name)) { break }
        $value = Read-Host "Value for $($name.Trim())" -AsSecureString
        if (-not $value -or $value.Length -eq 0) {
            Write-Host "No value entered; '$($name.Trim())' left unchanged." -ForegroundColor Yellow
            continue
        }
        $secrets[$name.Trim()] = $value
    }

    if ($secrets.Count -eq 0) { throw "No secrets were entered for vault '$VaultName'." }

    Set-YardstickSecretVault -VaultName $VaultName -Secrets $secrets
    Write-Host ""

    return Get-YardstickSecretVault -VaultName $VaultName
}


function Get-Secrets {
    <#
    .SYNOPSIS
    Retrieves a recipe secret vault from Windows Credential Manager.

    .DESCRIPTION
    Reads the vault stored under "Yardstick:Secret:<VaultName>". A vault that is
    not in Credential Manager yet but still exists as a plaintext
    <SecretsDir>\<VaultName>.yaml file is moved into Credential Manager, and the
    log asks for the file to be deleted.

    .PARAMETER VaultName
    The name of the vault to read.

    .PARAMETER SecretsDir
    Folder holding legacy plaintext YAML vaults. Only read when the vault is not
    in Credential Manager. Defaults to Local\Secrets, or the root Secrets folder
    on installations that predate the Local\ layout.

    .OUTPUTS
    Hashtable of retrieved secrets.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$VaultName,
        [string]$SecretsDir
    )

    $target = Get-YardstickSecretVaultTarget -VaultName $VaultName
    Write-Log "Reading secret vault $VaultName from Windows Credential Manager..." -Level Detail
    $secrets = Get-YardstickSecretVault -VaultName $VaultName
    if ($null -ne $secrets) {
        Write-Log "Read secret vault $VaultName." -Level Detail
        return $secrets
    }

    if (-not $SecretsDir) {
        $yardstickRoot = Split-Path -Parent $PSScriptRoot
        $localSecrets = Join-Path $yardstickRoot 'Local\Secrets'
        $legacySecrets = Join-Path $yardstickRoot 'Secrets'
        $SecretsDir = if (Test-Path -LiteralPath $localSecrets -PathType Container) {
            $localSecrets
        } else {
            $legacySecrets
        }
    }

    $legacyFile = Join-Path $SecretsDir "$VaultName.yaml"
    if (-not (Test-Path -LiteralPath $legacyFile -PathType Leaf)) {
        throw "No secret vault '$VaultName' found in Windows Credential Manager under target '$target'. Run .\Set-YardstickCredential.ps1 -Secret $VaultName to store it."
    }

    Write-Log "Moving secret vault $VaultName from $legacyFile into Windows Credential Manager..."
    $legacySecrets = Get-Content -LiteralPath $legacyFile -Raw | ConvertFrom-Yaml
    if ($legacySecrets -isnot [System.Collections.IDictionary] -or $legacySecrets.Count -eq 0) {
        throw "$legacyFile does not contain any named secrets."
    }
    Set-YardstickSecretVault -VaultName $VaultName -Secrets $legacySecrets
    Write-Log "Moved secret vault $VaultName into Windows Credential Manager. Delete $legacyFile - it is no longer read and still holds the secrets in plaintext." -Level Warning

    return Get-YardstickSecretVault -VaultName $VaultName
}


Export-ModuleMember -Function @(
    'Get-YardstickCredentialTarget',
    'Get-YardstickIntuneCredential',
    'Set-YardstickIntuneCredential',
    'Remove-YardstickIntuneCredential',
    'Register-YardstickIntuneCredential',
    'Initialize-YardstickIntuneCredential',
    'Update-YardstickSecretExpiration',
    'Test-YardstickSecretExpiration',
    'Send-YardstickCredentialExpiryEmail',
    'Get-YardstickAdminEmailRecipient',
    'Get-YardstickSmtpCredentialTarget',
    'Get-YardstickSmtpCredential',
    'Set-YardstickSmtpCredential',
    'Remove-YardstickSmtpCredential',
    'Register-YardstickSmtpCredential',
    'Get-YardstickGitHubToken',
    'Set-YardstickGitHubToken',
    'Remove-YardstickGitHubToken',
    'Register-YardstickGitHubToken',
    'Get-YardstickSecretVaultTarget',
    'Get-YardstickSecretVault',
    'Set-YardstickSecretVault',
    'Remove-YardstickSecretVault',
    'Register-YardstickSecretVault',
    'Get-Secrets'
)
