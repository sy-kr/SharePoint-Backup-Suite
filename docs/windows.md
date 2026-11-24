# Windows: Credentials & Task Scheduler

## Quick start

1. **Configure** — copy `backup-config.example.psd1` to `backup-config.psd1`
   and edit it (see [Scheduling](../README.md#scheduling) in the main README)
2. **Store credentials** (one-time) — `pwsh .\Setup-Credentials.ps1`
3. **Test interactively** — `pwsh .\Run-Backups.ps1`
4. **Schedule** — create a Task Scheduler task that runs `Run-Backups.cmd`

---

## Credentials

Credentials are stored in **Windows Credential Manager** — encrypted with DPAPI
and tied to your user account. Run the setup **once**, interactively, as the
**same user account** that will run the scheduled task:

```powershell
pwsh .\Setup-Credentials.ps1
```

| Value | Required? | Notes |
|-------|-----------|-------|
| Tenant ID | Yes | Entra tenant GUID |
| Client ID | Yes | App registration client GUID |
| Client Secret | No | Press Enter to skip (and remove) if using certificate-only auth |
| SMTP password | No | Needed when `Smtp.User` is set; press Enter to leave unchanged |

To set or change only the SMTP password:

```powershell
pwsh .\Setup-Credentials.ps1 -SmtpOnly
```

Without a client secret, authentication falls back to the certificate at
`certs\spbackup.pfx` (or `CERT_PATH`). List attachments always use the
certificate.

```cmd
REM Verify
cmdkey /list:SPBackup:*

REM Remove
cmdkey /delete:SPBackup:TenantId
cmdkey /delete:SPBackup:ClientId
cmdkey /delete:SPBackup:ClientSecret
cmdkey /delete:SPBackup:SmtpPassword
```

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

## Log files

All logs are written to `<BackupBase>\orchestrator-logs\`:

| File | Contents |
|------|----------|
| `backup-report-<timestamp>.txt` | Overall summary (also emailed); notes if the email could not be sent |
| `job-<label>.log` | Full output of the most recent run of each job |

Each job also keeps structured per-run logs in `<BackupBase>\<Out>\logs\`.
