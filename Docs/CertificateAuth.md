# Certificate credentials

Yardstick normally signs in to Microsoft Graph with a client secret stored in
Windows Credential Manager. It can sign in with a **certificate** instead. The app
registration holds the certificate's public key. Yardstick signs a short-lived
token with the private key, which stays in the Windows certificate store. The
private key can be non-exportable, so it can't be copied off the computer the way
a secret can.

For CI/CD pipelines, where no certificate or secret needs to be kept at all, see
[Workload identity federation](FederatedIdentity.md).

## How it works

Every time Yardstick needs a Graph token it:

1. finds the certificate by thumbprint, first in `Cert:\CurrentUser\My`, then in
   `Cert:\LocalMachine\My`;
2. signs a client assertion (a JWT that is valid for 10 minutes) with its private key;
3. sends the assertion to Entra as `client_assertion` in the usual client-credentials
   request, in place of `client_secret`.

Credential Manager stores the tenant ID, the client ID and the certificate's
thumbprint, but no secret. The run checks the certificate before it starts any
packaging work. Expiry warnings and the expiry email work as they do for a secret,
but they use the certificate's expiry date. `Test-YardstickSetup.ps1` checks that
the certificate is present and that the account running it can sign with the
private key.

## Setting it up

Do these steps **as the Windows account that runs Yardstick** (the scheduled task's
account), on the Yardstick computer.

### 1. Create the certificate

A self-signed certificate is fine; Entra only checks that the key matches the one
uploaded.

```powershell
$cert = New-SelfSignedCertificate -Subject 'CN=Yardstick' `
    -CertStoreLocation Cert:\CurrentUser\My `
    -KeyAlgorithm RSA -KeyLength 2048 `
    -KeyExportPolicy NonExportable `
    -Provider 'Microsoft Software Key Storage Provider' `
    -NotAfter (Get-Date).AddYears(2)
Export-Certificate -Cert $cert -FilePath .\Yardstick.cer
$cert.Thumbprint
```

A certificate issued by your own CA works too. It must be RSA and have its
private key on this computer: import the `.pfx`, not just the `.cer`.

### 2. Upload it to the app registration

In the Entra admin center, open **App registrations > (the Yardstick app) >
Certificates & secrets > Certificates > Upload certificate**, and upload
`Yardstick.cer`. The Graph permissions are the same as for a secret (see
[Microsoft Graph permissions](Installation.md#microsoft-graph-permissions)).

### 3. Tell Yardstick to use it

```powershell
.\Set-YardstickCredential.ps1 -CertificateThumbprint <thumbprint>
```

This asks for the tenant and client IDs, stores them with the thumbprint, and signs
in to Graph to check it works. If you run `.\Set-YardstickCredential.ps1` without
parameters and answer **C** at the first question, it lists the certificates that
could be used. Then check the whole installation:

```powershell
.\Test-YardstickSetup.ps1
```

Once certificate sign-in works, delete the old client secret from the app
registration.

`.\Set-YardstickCredential.ps1 -Show` shows which certificate is in use and when it
expires.

## A certificate in the local machine store

A certificate in `Cert:\LocalMachine\My` is found too. Creating one needs an
administrator, and the account that runs Yardstick also needs to read the private
key: in `certlm.msc`, right-click the certificate, choose **All Tasks > Manage
Private Keys** and give that account **Read**. `Test-YardstickSetup.ps1` reports a
private key the account cannot use.

## Renewing the certificate

Yardstick starts warning `credentialExpirationWarningDays` (default 30) days before
the certificate expires. To renew without a gap:

1. Create a new certificate and upload it as above. Both certificates are valid
   for the app registration at the same time.
2. Run `.\Set-YardstickCredential.ps1 -CertificateThumbprint <new thumbprint>`.
3. After the next run succeeds, remove the old certificate from the app
   registration and from the certificate store.

## Troubleshooting

| Message | Cause |
|---|---|
| `Certificate ... was not found in Cert:\CurrentUser\My or Cert:\LocalMachine\My` | The certificate is in another account's store, or was deleted. Import it as the account that runs Yardstick. |
| `... has no private key` | Only the `.cer` was imported. Import the `.pfx`. |
| `... has a private key that <user> cannot open` | A local machine certificate without read access for this account. See [above](#a-certificate-in-the-local-machine-store). |
| `AADSTS700027` | The certificate is not uploaded to this app registration, or was removed from it. |
| `AADSTS700024` | This computer's clock is wrong. |

## Limitations

When `Install-Yardstick.ps1 -Step AppRegistration` creates the app registration,
it gives it a client secret. Switch to a certificate afterwards as described above.
The step's **I already have an app registration** choice asks for the credential
the same way `Set-YardstickCredential.ps1` does, so a certificate can be chosen
there. When the stored certificate credential works, running the step again leaves
it alone unless you answer yes to replacing it.
