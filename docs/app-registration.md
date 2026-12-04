# App Registration: Permissions and Certificate

## Microsoft Graph API Permissions

Grant these **Application** permissions and click **Grant admin consent**:

| Permission | Type | Required For |
|------------|------|-------------|
| `Sites.Read.All` | Application | Site / list enumeration, Loop resolution, library drive enumeration |
| `Files.Read.All` | Application | Loop page content download, document library file download |

`Files.Read.All` as an application permission can read every file in the
tenant, including every OneDrive. If you only back up document libraries, grant
`Sites.Selected` instead and give the app read access to each site you back up.
(`library discover` needs `Sites.Read.All`, because `Sites.Selected` hides the
list of sites.)

List attachments are downloaded through the SharePoint REST API, which needs
one more permission: **SharePoint** → `Sites.Read.All` (Application), with
admin consent.

## Certificate

The tools authenticate with a certificate only; client secrets are not used.
Upload the public key (`.cer` / `.pem`) to the app registration under
**Certificates & secrets** → **Certificates**.

**Windows** — `Setup.cmd` does this for you. The certificate is kept in the
certificate store of the account that runs the backup, with a private key that
cannot be exported, so nothing sensitive is left on disk. To create one by
hand, run as that account:

```powershell
$c = New-SelfSignedCertificate -Subject 'CN=spbackup' -CertStoreLocation Cert:\CurrentUser\My `
     -KeyExportPolicy NonExportable -KeySpec Signature -KeyLength 2048 -NotAfter (Get-Date).AddYears(2)
Export-Certificate -Cert $c -FilePath .\spbackup.cer   # upload this to the app registration
$c.Thumbprint                                          # set as CERT_THUMBPRINT
```

Each server gets its own certificate; the app registration can hold several.

**Linux** — a PFX file at `certs/spbackup.pfx` (or `CERT_PATH`), readable only
by the backup user:

```bash
openssl req -x509 -newkey rsa:2048 -keyout key.pem -out cert.pem -days 730 -nodes -subj "/CN=spbackup"
openssl pkcs12 -export -out certs/spbackup.pfx -inkey key.pem -in cert.pem -passout pass:
rm key.pem          # cert.pem is the public key to upload
chmod 600 certs/spbackup.pfx
```

The scheduled report warns when the certificate is within 30 days of expiry.

## SharePoint Embedded (for Loop workspaces)

Loop workspaces use SharePoint Embedded (SPE) containers. Even with `Sites.Read.All`, your app needs a **guest app permission** on the Loop container type:

```powershell
# Run in Windows PowerShell 5.1 (not pwsh) with SharePoint Online Management Shell
Connect-SPOService -Url "https://contoso-admin.sharepoint.com"
Set-SPOApplicationPermission `
  -OwningApplicationId "a187e399-0c36-4b98-8f04-1edc167a0996" `
  -GuestApplicationId "<YOUR_CLIENT_ID>" `
  -PermissionAppOnly Read, ReadContent
```

> `a187e399-0c36-4b98-8f04-1edc167a0996` is Microsoft's Loop Web Application owning app ID (fixed).
