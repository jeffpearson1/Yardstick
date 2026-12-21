<#
.SYNOPSIS
Certificate credentials: signing in to Microsoft Graph with a certificate instead
of a client secret.

.DESCRIPTION
The app registration holds the certificate's public key. Yardstick finds the
certificate (with its private key) by thumbprint in Cert:\CurrentUser\My, then
Cert:\LocalMachine\My, signs a short-lived JWT with it and sends that JWT as
client_assertion in the same client-credentials request the secret flow makes.
The private key never leaves the certificate store, so it can be non-exportable.

The thumbprint is stored in the Intune credential in Windows Credential Manager in
place of a client secret. See Docs/CertificateAuth.md.
#>

Set-StrictMode -Version 3.0

Import-Module (Join-Path $PSScriptRoot 'YardstickFederation.psm1')

$script:ClientAssertionType = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'
# Entra accepts an assertion for at most an hour; a fresh one is made per token.
$script:AssertionLifetimeMinutes = 10
$script:CertificateStoreLocations = @('CurrentUser', 'LocalMachine')


function ConvertTo-YardstickCertificateThumbprint {
    <#
    .SYNOPSIS
    Normalizes a thumbprint as pasted from certlm.msc, the portal or PowerShell.

    .DESCRIPTION
    Removes spaces, colons and the invisible left-to-right mark the certificate
    dialog puts in front of a copied thumbprint, and upper-cases the rest. Throws
    unless 40 hex digits (a SHA-1 thumbprint) remain.
    #>
    param([string]$Thumbprint)

    $normalized = ([string]$Thumbprint -replace '[\s:\u200E\u200F\uFEFF-]', '').ToUpperInvariant()
    if ($normalized -notmatch '^[0-9A-F]{40}$') {
        throw "'$Thumbprint' is not a certificate thumbprint (40 hexadecimal characters)."
    }
    return $normalized
}


function ConvertTo-Base64Url {
    param([Parameter(Mandatory)][byte[]]$Bytes)
    return [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}


function Get-YardstickStoreCertificate {
    # One seam for the certificate store, so tests can mock it.
    param(
        [Parameter(Mandatory)][string]$Thumbprint,
        [Parameter(Mandatory)][string]$StoreLocation
    )

    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', $StoreLocation)
    try {
        $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]'ReadOnly, OpenExistingOnly')
        $found = $store.Certificates.Find([System.Security.Cryptography.X509Certificates.X509FindType]::FindByThumbprint, $Thumbprint, $false)
        if ($found.Count -gt 0) { return $found[0] }
    } catch {
        $null = $_
    } finally {
        $store.Close()
    }
    return $null
}


function Get-YardstickCertificateLocation {
    <#
    .SYNOPSIS
    Describes a certificate for logs and the health check: subject, thumbprint,
    store and expiry.
    #>
    param([Parameter(Mandatory)]$Certificate)

    $store = if ($Certificate.PSObject.Properties['StoreLocation']) { "Cert:\$($Certificate.StoreLocation)\My" } else { 'certificate store' }
    return "$($Certificate.Subject) ($($Certificate.Thumbprint), $store, expires $($Certificate.NotAfter.ToString('yyyy-MM-dd')))"
}


function Find-YardstickCertificate {
    <#
    .SYNOPSIS
    Finds the certificate Yardstick signs in with, and checks it can be used.

    .DESCRIPTION
    Looks in Cert:\CurrentUser\My, then Cert:\LocalMachine\My. Throws when the
    certificate is missing, has no private key, is not RSA, is outside its
    validity period, or its private key cannot be opened by the current user.
    The returned certificate carries a StoreLocation note property.

    .PARAMETER AllowExpired
    Return an expired certificate instead of throwing, so its expiry date can be
    reported. A certificate that is not valid yet is still rejected.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Thumbprint,
        [switch]$AllowExpired
    )

    $normalized = ConvertTo-YardstickCertificateThumbprint $Thumbprint

    $certificate = $null
    foreach ($location in $script:CertificateStoreLocations) {
        $candidate = Get-YardstickStoreCertificate -Thumbprint $normalized -StoreLocation $location
        if (-not $candidate) { continue }
        $candidate | Add-Member -NotePropertyName StoreLocation -NotePropertyValue $location -Force
        if (-not $certificate) { $certificate = $candidate }
        if ($candidate.HasPrivateKey) {
            $certificate = $candidate
            break
        }
    }

    if (-not $certificate) {
        throw "Certificate $normalized was not found in Cert:\CurrentUser\My or Cert:\LocalMachine\My for $env:USERDOMAIN\$env:USERNAME. Import the certificate with its private key (.pfx) for the account that runs Yardstick."
    }

    $where = "Certificate $normalized in Cert:\$($certificate.StoreLocation)\My"
    if (-not $certificate.HasPrivateKey) {
        throw "$where has no private key. Import the .pfx (not the .cer) on this computer."
    }
    $now = Get-Date
    if (-not $AllowExpired -and $certificate.NotAfter -lt $now) {
        throw "$where expired on $($certificate.NotAfter.ToString('yyyy-MM-dd')). Create a new certificate, upload it to the app registration and run .\Set-YardstickCredential.ps1 -CertificateThumbprint <new thumbprint>."
    }
    if ($certificate.NotBefore -gt $now) {
        throw "$where is not valid until $($certificate.NotBefore.ToString('yyyy-MM-dd HH:mm'))."
    }

    $rsa = $null
    try {
        $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
    } catch {
        throw "$where has a private key that $env:USERNAME cannot open: $($_.Exception.Message). For a Cert:\LocalMachine certificate, grant this account read access with 'Manage Private Keys' in certlm.msc."
    }
    if (-not $rsa) {
        throw "$where does not have an RSA key. Entra certificate credentials need an RSA certificate."
    }
    $rsa.Dispose()

    return $certificate
}


function New-YardstickCertificateAssertion {
    <#
    .SYNOPSIS
    Builds and signs the client assertion JWT for a certificate credential.

    .DESCRIPTION
    RS256 with an x5t (SHA-1 thumbprint) header. Entra also accepts PS256 with
    x5t#S256, but PSS signing fails for keys held by the legacy CSP providers that
    some certificate tools still use, and RS256 works with every provider.

    .OUTPUTS
    The signed JWT as a string. Callers must not log it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Certificate,
        [Parameter(Mandatory)][string]$ClientID,
        # The tenant's token endpoint, which Entra requires as the audience.
        [Parameter(Mandatory)][string]$Audience
    )

    $now = [datetimeoffset]::UtcNow
    $header = [ordered]@{
        alg = 'RS256'
        typ = 'JWT'
        x5t = ConvertTo-Base64Url -Bytes $Certificate.GetCertHash()
    }
    $claims = [ordered]@{
        aud = $Audience
        iss = $ClientID
        sub = $ClientID
        jti = [guid]::NewGuid().ToString()
        nbf = $now.AddMinutes(-1).ToUnixTimeSeconds()
        iat = $now.ToUnixTimeSeconds()
        exp = $now.AddMinutes($script:AssertionLifetimeMinutes).ToUnixTimeSeconds()
    }

    $utf8 = [Text.Encoding]::UTF8
    $unsigned = '{0}.{1}' -f (ConvertTo-Base64Url -Bytes $utf8.GetBytes(($header | ConvertTo-Json -Compress))),
        (ConvertTo-Base64Url -Bytes $utf8.GetBytes(($claims | ConvertTo-Json -Compress)))

    $rsa = $null
    try {
        $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
        if (-not $rsa) { throw 'the certificate has no RSA private key' }
        $signature = $rsa.SignData($utf8.GetBytes($unsigned),
            [System.Security.Cryptography.HashAlgorithmName]::SHA256,
            [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    } catch {
        throw "Signing the client assertion with certificate $($Certificate.Thumbprint) failed: $($_.Exception.Message)"
    } finally {
        if ($rsa) { $rsa.Dispose() }
    }

    return "$unsigned.$(ConvertTo-Base64Url -Bytes $signature)"
}


function Invoke-YardstickCertificateTokenRequest {
    <#
    .SYNOPSIS
    Signs a client assertion with the certificate and exchanges it with Entra ID
    for a Graph token.

    .DESCRIPTION
    Used by Connect-YardstickGraph in place of the client-secret request. Returns
    Entra's token response unchanged, so the caller caches it exactly as it does
    in the secret flow.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TokenUri,
        [Parameter(Mandatory)][string]$ClientID,
        [Parameter(Mandatory)][string]$CertificateThumbprint,
        [string]$Scope = 'https://graph.microsoft.com/.default'
    )

    $certificate = Find-YardstickCertificate -Thumbprint $CertificateThumbprint
    $assertion = New-YardstickCertificateAssertion -Certificate $certificate -ClientID $ClientID -Audience $TokenUri

    try {
        return Invoke-FederationRestMethod -Parameters @{
            Uri         = $TokenUri
            Method      = 'Post'
            ContentType = 'application/x-www-form-urlencoded'
            Body        = @{
                client_id             = $ClientID
                client_assertion_type = $script:ClientAssertionType
                client_assertion      = $assertion
                scope                 = $Scope
                grant_type            = 'client_credentials'
            }
        }
    } catch {
        $status = Get-FederationErrorStatusCode -ErrorRecord $_
        $detail = Get-FederationErrorDetail -ErrorRecord $_
        $statusText = if ($status) { "HTTP $status" } else { 'no response' }
        $codes = @($statusText, $detail.AadSts | Where-Object { $_ }) -join ', '
        $hint = switch ($detail.AadSts) {
            'AADSTS700027' { " Certificate $($certificate.Thumbprint) is not uploaded to app registration $ClientID, or was removed from it. Upload the public key (.cer) under Certificates & secrets." }
            'AADSTS700024' { ' The assertion was outside its valid time range; check that the clock on this computer is correct.' }
            default { '' }
        }
        throw "Certificate sign-in with Entra ID failed ($codes). $($detail.Message)$hint"
    } finally {
        $assertion = $null
    }
}


function Get-YardstickClientCertificate {
    <#
    .SYNOPSIS
    Lists the certificates in Cert:\CurrentUser\My that could sign Yardstick in:
    RSA, with a private key, and currently valid. Used by the interactive setup.
    #>
    [CmdletBinding()]
    param()

    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
    try {
        $store.Open('ReadOnly')
        $now = Get-Date
        @($store.Certificates | Where-Object {
                $_.HasPrivateKey -and $_.NotAfter -gt $now -and $_.NotBefore -le $now -and
                $_.PublicKey.Oid.Value -eq '1.2.840.113549.1.1.1'
            } | Sort-Object NotAfter -Descending)
    } finally {
        $store.Close()
    }
}


function Test-YardstickCertificateCredential {
    <#
    .SYNOPSIS
    True when a credential object signs in with a certificate.
    #>
    param($InputObject)

    return [bool]($InputObject -and $InputObject.PSObject.Properties['AuthType'] -and $InputObject.AuthType -eq 'Certificate')
}


Export-ModuleMember -Function @(
    'ConvertTo-YardstickCertificateThumbprint',
    'Find-YardstickCertificate',
    'Get-YardstickCertificateLocation',
    'New-YardstickCertificateAssertion',
    'Invoke-YardstickCertificateTokenRequest',
    'Get-YardstickClientCertificate',
    'Test-YardstickCertificateCredential'
)
