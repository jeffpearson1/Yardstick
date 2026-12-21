BeforeAll {
    $Global:LogLocation = $TestDrive
    $Global:LogFile = "test.log"
    # Mock -ModuleName refuses to pick between copies, so start from one fresh copy of each.
    Get-Module -Name YardstickSupport, YardstickSetup, YardstickIntune, YardstickGraph, YardstickCredential, YardstickCertificate -All |
        Remove-Module -Force -ErrorAction SilentlyContinue
    Import-Module "$PSScriptRoot\..\..\Modules\YardstickCertificate.psm1" -Force -Global
    Import-Module "$PSScriptRoot\..\..\Modules\YardstickGraph.psm1" -Force
    Import-Module "$PSScriptRoot\..\..\Modules\YardstickCredential.psm1" -Force

    $script:Target = "Yardstick:PesterTest-$([guid]::NewGuid().ToString('N').Substring(0,8))"

    function New-TestCertificate {
        # In memory only: nothing is written to a certificate store.
        param([int]$ValidFromDays = -1, [int]$ValidToDays = 30)
        $rsa = [System.Security.Cryptography.RSA]::Create(2048)
        $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
            'CN=Yardstick Pester', $rsa,
            [System.Security.Cryptography.HashAlgorithmName]::SHA256,
            [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $request.CreateSelfSigned([datetimeoffset]::UtcNow.AddDays($ValidFromDays), [datetimeoffset]::UtcNow.AddDays($ValidToDays))
    }

    function ConvertFrom-Base64Url {
        param([string]$Text)
        $padded = $Text.Replace('-', '+').Replace('_', '/')
        switch ($padded.Length % 4) { 2 { $padded += '==' } 3 { $padded += '=' } }
        [Convert]::FromBase64String($padded)
    }

    function New-HttpErrorRecord {
        param([int]$StatusCode, [string]$Body)
        $response = [System.Net.Http.HttpResponseMessage]::new([System.Net.HttpStatusCode]$StatusCode)
        $exception = [Microsoft.PowerShell.Commands.HttpResponseException]::new("Response status code does not indicate success: $StatusCode", $response)
        $record = [System.Management.Automation.ErrorRecord]::new($exception, 'WebCmdletWebResponseException', 'InvalidOperation', $null)
        $record.ErrorDetails = [System.Management.Automation.ErrorDetails]::new($Body)
        $record
    }

    $script:Certificate = New-TestCertificate
    $script:Thumbprint = $script:Certificate.Thumbprint
}

AfterAll {
    Remove-YardstickIntuneCredential -Target $script:Target -ErrorAction SilentlyContinue | Out-Null
    Remove-Variable TenantID, ClientID, ClientSecret, CertificateThumbprint, Token, AuthenticationHeader, YardstickCredential -Scope Global -ErrorAction SilentlyContinue
}

Describe 'ConvertTo-YardstickCertificateThumbprint' {
    It 'removes spaces and the invisible mark the certificate dialog copies, and upper-cases' {
        $pasted = "$([char]0x200E)1f 2e 3d 4c 5b 6a 79 88 1f 2e 3d 4c 5b 6a 79 88 1f 2e 3d 4c"
        ConvertTo-YardstickCertificateThumbprint $pasted | Should -Be '1F2E3D4C5B6A79881F2E3D4C5B6A79881F2E3D4C'
    }

    It 'rejects anything that is not a SHA-1 thumbprint' {
        { ConvertTo-YardstickCertificateThumbprint 'abc123' } | Should -Throw '*not a certificate thumbprint*'
    }
}

Describe 'Find-YardstickCertificate' {
    It 'finds the certificate in the current user store first' {
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate -ParameterFilter { $StoreLocation -eq 'CurrentUser' } { $script:Certificate }
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate -ParameterFilter { $StoreLocation -eq 'LocalMachine' } { throw 'should not look here' }
        $found = Find-YardstickCertificate -Thumbprint $script:Thumbprint.ToLowerInvariant()
        $found.Thumbprint | Should -Be $script:Thumbprint
        $found.StoreLocation | Should -Be 'CurrentUser'
    }

    It 'falls back to the local machine store' {
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate -ParameterFilter { $StoreLocation -eq 'CurrentUser' } { $null }
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate -ParameterFilter { $StoreLocation -eq 'LocalMachine' } { $script:Certificate }
        (Find-YardstickCertificate -Thumbprint $script:Thumbprint).StoreLocation | Should -Be 'LocalMachine'
    }

    It 'says where it looked when the certificate is missing' {
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate { $null }
        { Find-YardstickCertificate -Thumbprint $script:Thumbprint } | Should -Throw '*was not found in Cert:\CurrentUser\My or Cert:\LocalMachine\My*'
    }

    It 'rejects a certificate without its private key' {
        $publicOnly = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($script:Certificate.RawData)
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate { $publicOnly }
        { Find-YardstickCertificate -Thumbprint $script:Thumbprint } | Should -Throw '*has no private key*'
    }

    It 'rejects an expired certificate unless asked to allow it' {
        $expired = New-TestCertificate -ValidFromDays -60 -ValidToDays -1
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate { $expired }
        { Find-YardstickCertificate -Thumbprint $expired.Thumbprint } | Should -Throw '*expired on*'
        (Find-YardstickCertificate -Thumbprint $expired.Thumbprint -AllowExpired).Thumbprint | Should -Be $expired.Thumbprint
    }

    It 'rejects a certificate that is not valid yet, even when expired ones are allowed' {
        $future = New-TestCertificate -ValidFromDays 2 -ValidToDays 30
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate { $future }
        { Find-YardstickCertificate -Thumbprint $future.Thumbprint } | Should -Throw '*is not valid until*'
        { Find-YardstickCertificate -Thumbprint $future.Thumbprint -AllowExpired } | Should -Throw '*is not valid until*'
    }
}

Describe 'New-YardstickCertificateAssertion' {
    BeforeAll {
        $script:Audience = 'https://login.microsoftonline.com/tenant/oauth2/v2.0/token'
        $script:Assertion = New-YardstickCertificateAssertion -Certificate $script:Certificate -ClientID 'client-id' -Audience $script:Audience
        $script:Parts = $script:Assertion.Split('.')
        $script:Header = [Text.Encoding]::UTF8.GetString((ConvertFrom-Base64Url $script:Parts[0])) | ConvertFrom-Json
        $script:Claims = [Text.Encoding]::UTF8.GetString((ConvertFrom-Base64Url $script:Parts[1])) | ConvertFrom-Json
    }

    It 'names the certificate by its SHA-1 thumbprint in an RS256 header' {
        $script:Header.alg | Should -Be 'RS256'
        $script:Header.typ | Should -Be 'JWT'
        # BitConverter rather than Convert.ToHexString, which needs .NET 5 (PowerShell 7.1+).
        [BitConverter]::ToString((ConvertFrom-Base64Url $script:Header.x5t)).Replace('-', '') | Should -Be $script:Thumbprint
    }

    It 'carries the claims Entra requires for a client assertion' {
        $script:Claims.aud | Should -Be $script:Audience
        $script:Claims.iss | Should -Be 'client-id'
        $script:Claims.sub | Should -Be 'client-id'
        { [guid]::Parse($script:Claims.jti) } | Should -Not -Throw
        ($script:Claims.exp - $script:Claims.iat) | Should -BeLessOrEqual 600
        $script:Claims.nbf | Should -BeLessOrEqual $script:Claims.iat
    }

    It 'is signed by the certificate' {
        $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($script:Certificate)
        $rsa.VerifyData([Text.Encoding]::UTF8.GetBytes("$($script:Parts[0]).$($script:Parts[1])"), (ConvertFrom-Base64Url $script:Parts[2]),
            [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1) | Should -BeTrue
    }

    It 'uses a new token ID every time' {
        $again = New-YardstickCertificateAssertion -Certificate $script:Certificate -ClientID 'client-id' -Audience $script:Audience
        $againClaims = [Text.Encoding]::UTF8.GetString((ConvertFrom-Base64Url $again.Split('.')[1])) | ConvertFrom-Json
        $againClaims.jti | Should -Not -Be $script:Claims.jti
    }
}

Describe 'Invoke-YardstickCertificateTokenRequest' {
    BeforeEach {
        Mock Get-YardstickStoreCertificate -ModuleName YardstickCertificate { $script:Certificate }
        Mock Start-Sleep -ModuleName YardstickFederation {}
    }

    It 'sends a signed client assertion and never a secret' {
        Mock Invoke-RestMethod -ModuleName YardstickFederation { [pscustomobject]@{ access_token = 'graph-token'; expires_in = 3599 } }
        $tokenUri = 'https://login.microsoftonline.com/tenant/oauth2/v2.0/token'
        (Invoke-YardstickCertificateTokenRequest -TokenUri $tokenUri -ClientID 'client-id' -CertificateThumbprint $script:Thumbprint).access_token | Should -Be 'graph-token'
        Should -Invoke Invoke-RestMethod -ModuleName YardstickFederation -Times 1 -Exactly -ParameterFilter {
            $Uri -eq $tokenUri -and
            $Method -eq 'Post' -and
            $Body.client_id -eq 'client-id' -and
            $Body.client_assertion_type -eq 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer' -and
            $Body.client_assertion -match '^eyJ[\w-]+\.[\w-]+\.[\w-]+$' -and
            $Body.grant_type -eq 'client_credentials' -and
            $Body.scope -eq 'https://graph.microsoft.com/.default' -and
            -not $Body.ContainsKey('client_secret')
        }
    }

    It 'explains a certificate Entra does not know, without echoing the assertion' {
        Mock Invoke-RestMethod -ModuleName YardstickFederation {
            $body = @{ error = 'invalid_client'; error_description = "AADSTS700027: The certificate with identifier used to sign the client assertion is not registered on application.`r`nTrace ID: abc" } | ConvertTo-Json
            throw (New-HttpErrorRecord -StatusCode 401 -Body $body)
        }
        $message = $null
        try {
            Invoke-YardstickCertificateTokenRequest -TokenUri 'https://login.microsoftonline.com/t/oauth2/v2.0/token' -ClientID 'client-id' -CertificateThumbprint $script:Thumbprint
        } catch { $message = $_.Exception.Message }
        $message | Should -Match 'Certificate sign-in with Entra ID failed \(HTTP 401, AADSTS700027\)'
        $message | Should -Match 'is not uploaded to app registration client-id'
        $message | Should -Not -Match 'Trace ID'
        $message | Should -Not -Match 'eyJ'
    }
}

Describe 'Connect-YardstickGraph with a certificate' {
    BeforeEach {
        Remove-Variable TenantID, ClientID, ClientSecret, CertificateThumbprint, Token, AuthenticationHeader -Scope Global -ErrorAction SilentlyContinue
        InModuleScope YardstickGraph { $script:AccessToken = $null }
        Mock Get-YardstickFederatedIdentity -ModuleName YardstickGraph { $null }
        Mock Invoke-YardstickCertificateTokenRequest -ModuleName YardstickGraph { [pscustomobject]@{ access_token = 'cert-token'; token_type = 'Bearer'; expires_in = 3599 } }
        Mock Invoke-RestMethod -ModuleName YardstickGraph { [pscustomobject]@{ access_token = 'secret-token'; token_type = 'Bearer'; expires_in = 3599 } }
    }

    It 'signs in with the certificate passed in' {
        Connect-YardstickGraph -TenantID 'tenant' -ClientID 'client' -CertificateThumbprint $script:Thumbprint
        $Global:AuthenticationHeader.Authorization | Should -Be 'Bearer cert-token'
        Should -Invoke Invoke-YardstickCertificateTokenRequest -ModuleName YardstickGraph -Times 1 -Exactly -ParameterFilter {
            $TokenUri -eq 'https://login.microsoftonline.com/tenant/oauth2/v2.0/token' -and $ClientID -eq 'client' -and $CertificateThumbprint -eq $script:Thumbprint
        }
        Should -Invoke Invoke-RestMethod -ModuleName YardstickGraph -Times 0 -Exactly
    }

    It 'uses the thumbprint Initialize-YardstickIntuneCredential publishes' {
        $Global:TenantID = 'tenant'
        $Global:ClientID = 'client'
        $Global:CertificateThumbprint = $script:Thumbprint
        Connect-YardstickGraph
        $Global:AuthenticationHeader.Authorization | Should -Be 'Bearer cert-token'
    }

    It 'uses an explicit client secret even when a thumbprint is published' {
        $Global:CertificateThumbprint = $script:Thumbprint
        Connect-YardstickGraph -TenantID 'tenant' -ClientID 'client' -ClientSecret 'secret'
        $Global:AuthenticationHeader.Authorization | Should -Be 'Bearer secret-token'
        Should -Invoke Invoke-YardstickCertificateTokenRequest -ModuleName YardstickGraph -Times 0 -Exactly
    }

    It 'gets a new token when the sign-in method changes' {
        Connect-YardstickGraph -TenantID 'tenant' -ClientID 'client' -ClientSecret 'secret'
        Connect-YardstickGraph -TenantID 'tenant' -ClientID 'client' -CertificateThumbprint $script:Thumbprint
        $Global:AuthenticationHeader.Authorization | Should -Be 'Bearer cert-token'
    }

    It 'needs no client secret' {
        $Global:TenantID = 'tenant'
        $Global:ClientID = 'client'
        { Connect-YardstickGraph } | Should -Throw '*ClientSecret (or CertificateThumbprint)*'
    }

    It 'forgets the thumbprint on disconnect' {
        $Global:CertificateThumbprint = $script:Thumbprint
        Disconnect-YardstickGraph
        Get-Variable CertificateThumbprint -Scope Global -ErrorAction SilentlyContinue | Should -BeNullOrEmpty
    }
}

Describe 'Certificate credentials in Credential Manager' {
    BeforeEach {
        $script:NotAfter = (Get-Date).Date.AddDays(200)
        Mock Find-YardstickCertificate -ModuleName YardstickCredential {
            [pscustomobject]@{ Thumbprint = $script:Thumbprint; Subject = 'CN=Yardstick Pester'; NotAfter = $script:NotAfter; StoreLocation = 'CurrentUser' }
        }
        Mock Get-YardstickFederatedCredential -ModuleName YardstickCredential { $null }
    }

    AfterEach {
        Remove-YardstickIntuneCredential -Target $script:Target -ErrorAction SilentlyContinue | Out-Null
        Remove-Variable TenantID, ClientID, ClientSecret, CertificateThumbprint, YardstickCredential -Scope Global -ErrorAction SilentlyContinue
    }

    It 'stores the thumbprint in place of a secret, with the certificate expiry' {
        Set-YardstickIntuneCredential -Target $script:Target -TenantID 't' -ClientID 'c' -CertificateThumbprint $script:Thumbprint.ToLowerInvariant()
        $credential = Get-YardstickIntuneCredential -Target $script:Target
        $credential.AuthType | Should -Be 'Certificate'
        $credential.CertificateThumbprint | Should -Be $script:Thumbprint
        $credential.ClientSecret | Should -BeNullOrEmpty
        $credential.SecretExpiresOn.Date | Should -Be $script:NotAfter
    }

    It 'still reads a secret credential stored before certificate support' {
        Set-YardstickIntuneCredential -Target $script:Target -TenantID 't' -ClientID 'c' -ClientSecret 's'
        $credential = Get-YardstickIntuneCredential -Target $script:Target
        $credential.AuthType | Should -Be 'Secret'
        $credential.ClientSecret | Should -Be 's'
        $credential.CertificateThumbprint | Should -BeNullOrEmpty
    }

    It 'refuses a secret and a certificate together' {
        { Set-YardstickIntuneCredential -Target $script:Target -TenantID 't' -ClientID 'c' -ClientSecret 's' -CertificateThumbprint $script:Thumbprint } |
            Should -Throw '*not both*'
    }

    It 'publishes the thumbprint, and no secret, for the run' {
        Set-YardstickIntuneCredential -Target $script:Target -TenantID 't' -ClientID 'c' -CertificateThumbprint $script:Thumbprint
        $Global:ClientSecret = 'left-over'
        $credential = Initialize-YardstickIntuneCredential -Preferences @{ credentialTarget = $script:Target } -NoPrompt
        $credential.AuthType | Should -Be 'Certificate'
        $Global:CertificateThumbprint | Should -Be $script:Thumbprint
        $Global:ClientSecret | Should -BeNullOrEmpty
        Should -Invoke Find-YardstickCertificate -ModuleName YardstickCredential -ParameterFilter { $Thumbprint -eq $script:Thumbprint }
    }

    It 'fails the run early when the certificate is missing' {
        Set-YardstickIntuneCredential -Target $script:Target -TenantID 't' -ClientID 'c' -CertificateThumbprint $script:Thumbprint
        Mock Find-YardstickCertificate -ModuleName YardstickCredential { throw 'Certificate was not found' }
        { Initialize-YardstickIntuneCredential -Preferences @{ credentialTarget = $script:Target } -NoPrompt } | Should -Throw '*was not found*'
    }

    It 'takes the expiry from the certificate, not from Graph' {
        Set-YardstickIntuneCredential -Target $script:Target -TenantID 't' -ClientID 'c' -CertificateThumbprint $script:Thumbprint -SecretExpiresOn (Get-Date).AddDays(5)
        Mock Invoke-YardstickGraphRequest -ModuleName YardstickCredential { throw 'Graph should not be called' }
        $credential = Update-YardstickSecretExpiration -Credential (Get-YardstickIntuneCredential -Target $script:Target)
        $credential.SecretExpiresOn.Date | Should -Be $script:NotAfter
        (Get-YardstickIntuneCredential -Target $script:Target).SecretExpiresOn.Date | Should -Be $script:NotAfter
        (Get-YardstickIntuneCredential -Target $script:Target).CertificateThumbprint | Should -Be $script:Thumbprint
    }

    It 'warns about an expiring certificate in certificate terms' {
        Mock Write-CredentialLog -ModuleName YardstickCredential {}
        $credential = [pscustomobject]@{
            Target = $script:Target; TenantID = 't'; ClientID = 'c'; AuthType = 'Certificate'; ClientSecret = $null
            CertificateThumbprint = $script:Thumbprint; SecretExpiresOn = (Get-Date).AddDays(5); LastNotifiedOn = $null
        }
        $result = Test-YardstickSecretExpiration -Credential $credential -NoEmail
        $result.IsExpiring | Should -BeTrue
        Should -Invoke Write-CredentialLog -ModuleName YardstickCredential -ParameterFilter {
            $Content -match 'Intune certificate for client c expires in' -and $Content -match '-CertificateThumbprint'
        }
    }
}
