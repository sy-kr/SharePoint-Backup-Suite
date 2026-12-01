# Windows: Credentials & Task Scheduler

## Quick start

1. **Configure** — copy `backup-config.example.psd1` to `backup-config.psd1`
   and edit it (see [Scheduling](../README.md#scheduling) in the main README)
2. **Store credentials** (one-time) — `pwsh .\Setup-Credentials.ps1`
3. **Test interactively** — `pwsh .\Run-Backups.ps1`
4. **Schedule** — create a Task Scheduler task that runs `Run-Backups.cmd`

---

## Credentials

Authentication is by certificate. Do all of this **as the account that will
run the scheduled task**: both the certificate store and Credential Manager
are per-user.

### 1. Create the certificate

```powershell
$c = New-SelfSignedCertificate -Subject 'CN=spbackup' -CertStoreLocation Cert:\CurrentUser\My `
     -KeyExportPolicy NonExportable -KeySpec Signature -KeyLength 2048 -NotAfter (Get-Date).AddYears(2)
Export-Certificate -Cert $c -FilePath .\spbackup.cer
$c.Thumbprint
```

Upload `spbackup.cer` to the app registration (**Certificates & secrets** →
**Certificates**). The private key stays in the store and cannot be exported,
so each server needs its own certificate.

### 2. Store the settings

```powershell
pwsh .\Setup-Credentials.ps1
```

| Value | Required? | Notes |
|-------|-----------|-------|
| Tenant ID | Yes | Entra tenant GUID |
| Client ID | Yes | App registration client GUID |
| Certificate thumbprint | No | From step 1. Press Enter to use a PFX file at `certs\spbackup.pfx` instead |
| SMTP password | No | Needed when `Smtp.User` is set; press Enter to leave unchanged |

Setup removes any client secret stored by an earlier version; secrets are no
longer used. To set or change only the SMTP password:

```powershell
pwsh .\Setup-Credentials.ps1 -SmtpOnly
```

```cmd
REM Verify
cmdkey /list:SPBackup:*

REM Remove
cmdkey /delete:SPBackup:TenantId
cmdkey /delete:SPBackup:ClientId
cmdkey /delete:SPBackup:CertThumbprint
cmdkey /delete:SPBackup:SmtpPassword
```

Check it all works with `pwsh .\spbackup.ps1 library diagnose`, which shows
the certificate in use and when it expires. The emailed report warns when it
is within 30 days of expiry.

---

## How it works

```
Task Scheduler --> Run-Backups.cmd --> Run-Backups.ps1 -Headless
                                       |
                                       +--> backup-config.psd1 (jobs, output, SMTP)
                                       +--> Load-Credentials.ps1
                                       |    (Credential Manager -> env vars)
                                       |
                                       +--> spbackup.ps1 <tool> backup ...   (per job)
                                       |
                                       +--> Email report (SMTP)
```

`Load-Credentials.ps1` is only used when `TENANT_ID` is not already set in the
environment. The SMTP password is removed from the environment before any job
starts, so the backup tools never see it.

---

## Task Scheduler

Create a task with:

| Setting | Value |
|---------|-------|
| **Run as** | The account that ran `Setup-Credentials.ps1` (Credential Manager entries are per-user) |
| **Run whether user is logged on or not** | Yes |
| **Action** | Start a program: `C:\spbackup\Run-Backups.cmd` |
| **Start in** | `C:\spbackup` |

### Set the task priority to 4

Task Scheduler runs tasks at priority 7 by default, which gives the process
low I/O priority. If anything else is using the backup disk at the same time,
the backup can slow down by orders of magnitude. The GUI cannot change this,
and editing the task in the GUI resets it:

```powershell
$task = Get-ScheduledTask -TaskName 'SharePoint_Backup'
$task.Settings.Priority = 4
Set-ScheduledTask -InputObject $task -User '<run-as account>' -Password '<password>'
```

`-User` / `-Password` are needed for tasks that run whether or not the user is
logged on.

---

## First run of a large library

The first run downloads everything and can take days. Run it in a console
rather than from the task, so you can watch it:

```powershell
pwsh .\Run-Backups.ps1
```

- Run it **as the task's account**. If that account is an administrator, use
  an elevated console: the task writes files as Administrators, and a
  non-elevated session cannot modify them afterwards.
- Add `Args = @('--verbose')` to a job to list every file as it downloads.
  With or without it, a progress line is printed every minute:
  `1,234 downloaded (40.60 GB; 10.0 MB/s now, 5.8 average), ...`
- It is safe to stop (Ctrl+C, reboot, lost session). The next run lists the
  library again, skips what is already on disk and carries on.
- Disconnect a remote desktop session rather than logging off, and do not
  click inside the console window: selecting text pauses the program until
  you press Enter or Esc.

Keep the scheduled task disabled until this run has finished.

---

## Log files

All logs are written to `<BackupBase>\orchestrator-logs\`:

| File | Contents |
|------|----------|
| `backup-report-<timestamp>.txt` | Overall summary (also emailed); notes if the email could not be sent |
| `job-<label>.log` | Full output of the most recent run of each job |

Each job also keeps structured per-run logs in `<BackupBase>\<Out>\logs\`.
