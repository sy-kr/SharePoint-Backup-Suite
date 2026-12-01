<#
.SYNOPSIS
    One-time setup: stores SharePoint backup credentials in Windows Credential Manager.
    Run this interactively as the same user account that will execute the scheduled task.

.DESCRIPTION
    Uses cmdkey.exe (built into Windows) so there are no module dependencies.
    Credentials are encrypted with the user's DPAPI key — only this Windows
    account on this machine can retrieve them.

    Authentication is by certificate.  Give the thumbprint of a certificate in
    this account's store (Cert:\CurrentUser\My), or press Enter at that prompt
    to use a PFX file at certs\spbackup.pfx instead.  Any client secret stored
    by an earlier version is removed.

    The SMTP password (for the email report) is optional; pressing Enter at
    that prompt leaves any stored value unchanged.

.PARAMETER SmtpOnly
    Only prompt for the SMTP password, leaving the Graph credentials untouched.

.EXAMPLE
    pwsh .\Setup-Credentials.ps1

.EXAMPLE
    pwsh .\Setup-Credentials.ps1 -SmtpOnly
#>
param(
    [switch]$SmtpOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Read-Secret {
    <# Prompt without echoing and return the plain text ('' if Enter was pressed). #>
    param([string]$Prompt)
    $secure = Read-Host $Prompt -AsSecureString
    $bstr   = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try {
        return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    } finally {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

Write-Host ''
Write-Host '=== SPBackup Credential Setup ===' -ForegroundColor Cyan
Write-Host ''
Write-Host 'Credentials will be stored in Windows Credential Manager (DPAPI encrypted).'
Write-Host 'Only this Windows user account on this machine can read them.'
Write-Host ''

# ── Graph credentials ────────────────────────────────────────────────────────

$authMode = $null
if (-not $SmtpOnly) {
    $TenantId = Read-Host 'Tenant ID  (GUID, required)'
    if ([string]::IsNullOrWhiteSpace($TenantId)) {
        Write-Host 'ERROR: Tenant ID is required.' -ForegroundColor Red
        exit 1
    }

    $ClientId = Read-Host 'Client ID  (GUID, required)'
    if ([string]::IsNullOrWhiteSpace($ClientId)) {
        Write-Host 'ERROR: Client ID is required.' -ForegroundColor Red
        exit 1
    }

    Write-Host ''
    Write-Host 'Thumbprint of the certificate in this account''s store (Cert:\CurrentUser\My).'
    Write-Host 'Press Enter to use a PFX file at certs\spbackup.pfx instead.'
    $Thumbprint = (Read-Host 'Certificate thumbprint') -replace '[^0-9A-Fa-f]', ''

    if ($Thumbprint) {
        $cert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint" -ErrorAction SilentlyContinue
        if (-not $cert) {
            Write-Host "ERROR: No certificate with thumbprint $Thumbprint in Cert:\CurrentUser\My." -ForegroundColor Red
            Write-Host '       The store is per-user: create or import it as this account.' -ForegroundColor Red
            exit 1
        }
        if (-not $cert.HasPrivateKey) {
            Write-Host 'ERROR: That certificate has no private key.' -ForegroundColor Red
            exit 1
        }
        Write-Host "Found: $($cert.Subject), expires $($cert.NotAfter.ToString('yyyy-MM-dd'))" -ForegroundColor Green
    }

    Write-Host ''
    cmdkey /generic:"SPBackup:TenantId" /user:"spbackup" /pass:"$TenantId"
    cmdkey /generic:"SPBackup:ClientId" /user:"spbackup" /pass:"$ClientId"
    if ($Thumbprint) {
        cmdkey /generic:"SPBackup:CertThumbprint" /user:"spbackup" /pass:"$Thumbprint"
        $authMode = 'certificate in the user store'
    } else {
        cmdkey /delete:"SPBackup:CertThumbprint" 2>$null | Out-Null
        $authMode = 'PFX file'
    }

    # Client secrets are no longer used; remove one left by an earlier version.
    cmdkey /delete:"SPBackup:ClientSecret" 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) { Write-Host 'Removed the old client secret from Credential Manager.' -ForegroundColor Yellow }
}

# ── SMTP password ────────────────────────────────────────────────────────────

Write-Host ''
Write-Host 'SMTP password for the email report (only needed if Smtp.User is set in'
Write-Host 'backup-config.psd1).  Press Enter to leave the stored value unchanged.'
$SmtpPassword = Read-Secret 'SMTP password'
$smtpStored = -not [string]::IsNullOrWhiteSpace($SmtpPassword)
if ($smtpStored) {
    cmdkey /generic:"SPBackup:SmtpPassword" /user:"spbackup" /pass:"$SmtpPassword"
}
$SmtpPassword = $null

# ── Summary ──────────────────────────────────────────────────────────────────

Write-Host ''
Write-Host 'Credentials stored in Windows Credential Manager.' -ForegroundColor Green
if ($authMode) {
    Write-Host "   Certificate: $authMode"
    Write-Host '   Targets:     SPBackup:TenantId, SPBackup:ClientId'
    if ($Thumbprint) { Write-Host '                SPBackup:CertThumbprint' }
}
Write-Host "   SMTP:        $(if ($smtpStored) { 'SPBackup:SmtpPassword stored' } else { 'unchanged' })"
Write-Host ''
Write-Host 'To verify:   cmdkey /list:SPBackup:*'
Write-Host ''
Write-Host 'To remove all:'
Write-Host '   cmdkey /delete:SPBackup:TenantId'
Write-Host '   cmdkey /delete:SPBackup:ClientId'
Write-Host '   cmdkey /delete:SPBackup:CertThumbprint'
Write-Host '   cmdkey /delete:SPBackup:SmtpPassword'
Write-Host ''

if ($authMode -eq 'PFX file') {
    Write-Host 'REMINDER: Place your .pfx certificate at:' -ForegroundColor Yellow
    Write-Host '   <project-root>\certs\spbackup.pfx' -ForegroundColor Yellow
    Write-Host '   or set the CERT_PATH environment variable.' -ForegroundColor Yellow
    Write-Host ''
}
