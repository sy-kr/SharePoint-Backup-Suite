<#
.SYNOPSIS
    Retrieves SPBackup credentials from Windows Credential Manager and sets
    them as environment variables for the current process.

.DESCRIPTION
    Uses the Win32 CredRead API (P/Invoke, no external modules) to read
    Generic credentials stored by Setup.ps1.

    Dot-sourced by Run-Backups.ps1, spbackup.ps1 and Setup.ps1:
        . (Join-Path $PSScriptRoot 'lib' 'Load-Credentials.ps1')

    After execution, the following are set (if stored):
        $env:TENANT_ID
        $env:CLIENT_ID
        $env:CERT_THUMBPRINT (unset if the certificate is a PFX file in certs/)
        $env:SMTP_PASSWORD   (unset if no SMTP password is stored)

.PARAMETER AllowMissing
    Set whatever is stored and carry on, instead of stopping when the tenant
    or client ID is missing.

.EXAMPLE
    . .\lib\Load-Credentials.ps1
#>
param([switch]$AllowMissing)

# ── P/Invoke for CredRead (no external modules needed) ───────────────────────

if (-not ([System.Management.Automation.PSTypeName]'CredManager').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;

public static class CredManager {
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CredReadW(string target, int type, int flags, out IntPtr credential);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CredWriteW([In] ref CREDENTIAL credential, int flags);

    [DllImport("advapi32.dll")]
    private static extern void CredFree(IntPtr credential);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct CREDENTIAL {
        public int    Flags;
        public int    Type;
        public string TargetName;
        public string Comment;
        public long   LastWritten;
        public int    CredentialBlobSize;
        public IntPtr CredentialBlob;
        public int    Persist;
        public int    AttributeCount;
        public IntPtr Attributes;
        public string TargetAlias;
        public string UserName;
    }

    /// <summary>Read a Generic credential's password by target name. Returns null if not found.</summary>
    public static string Read(string target) {
        IntPtr credPtr;
        // Type 1 = CRED_TYPE_GENERIC
        if (!CredReadW(target, 1, 0, out credPtr))
            return null;

        try {
            CREDENTIAL cred = (CREDENTIAL)Marshal.PtrToStructure(credPtr, typeof(CREDENTIAL));
            if (cred.CredentialBlobSize > 0)
                return Marshal.PtrToStringUni(cred.CredentialBlob, cred.CredentialBlobSize / 2);
            return null;
        } finally {
            CredFree(credPtr);
        }
    }

    /// <summary>Create or replace a Generic credential.  Used by Setup.ps1; unlike
    /// cmdkey, the value never appears on a command line.</summary>
    public static void Write(string target, string secret) {
        byte[] blob = System.Text.Encoding.Unicode.GetBytes(secret);
        CREDENTIAL cred = new CREDENTIAL();
        cred.Type               = 1;   // CRED_TYPE_GENERIC
        cred.Persist            = 2;   // CRED_PERSIST_LOCAL_MACHINE: this user, this machine, all logon sessions
        cred.TargetName         = target;
        cred.UserName           = "spbackup";
        cred.CredentialBlobSize = blob.Length;
        cred.CredentialBlob     = Marshal.AllocHGlobal(blob.Length);
        try {
            Marshal.Copy(blob, 0, cred.CredentialBlob, blob.Length);
            if (!CredWriteW(ref cred, 0))
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        } finally {
            Marshal.FreeHGlobal(cred.CredentialBlob);
            Array.Clear(blob, 0, blob.Length);
        }
    }
}
"@
}

# ── Read and set ─────────────────────────────────────────────────────────────

$_tenantId     = [CredManager]::Read('SPBackup:TenantId')
$_clientId     = [CredManager]::Read('SPBackup:ClientId')
$_thumbprint   = [CredManager]::Read('SPBackup:CertThumbprint')  # may be $null (PFX file in certs/)
$_smtpPassword = [CredManager]::Read('SPBackup:SmtpPassword')   # may be $null (no email auth)

$_missing = @()
if (-not $_tenantId) { $_missing += 'SPBackup:TenantId' }
if (-not $_clientId) { $_missing += 'SPBackup:ClientId' }

if ($_missing.Count -gt 0 -and -not $AllowMissing) {
    Write-Error ("Missing credentials in Credential Manager: {0}`nRun Setup.ps1 first, as this account." -f ($_missing -join ', '))
    exit 1
}

if ($_tenantId) { $env:TENANT_ID = $_tenantId }
if ($_clientId) { $env:CLIENT_ID = $_clientId }

if ($_thumbprint) { $env:CERT_THUMBPRINT = $_thumbprint }
if ($_smtpPassword) { $env:SMTP_PASSWORD = $_smtpPassword }

# Clean up variables — don't leak to caller's scope
Remove-Variable -Name _tenantId, _clientId, _thumbprint, _smtpPassword, _missing -ErrorAction SilentlyContinue
