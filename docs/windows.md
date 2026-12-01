# Windows: Setup, Credentials & Task Scheduler

## Quick start

1. Install [PowerShell 7](https://aka.ms/powershell-release?tag=stable).
2. Extract the repository to a folder such as `C:\spbackup`.
3. Log on **as the account that will run the backups** and double-click
   `Setup.cmd` (or run `pwsh -ExecutionPolicy Bypass -File .\Setup.ps1`).
4. When Setup asks for them, add your jobs to `backup-config.psd1`, then run
   Setup again to test them and create the scheduled task.

Setup needs no administrator rights, and can be stopped and run again at any
time: each step shows what is already in place and keeps it unless you choose
otherwise.

---

## What Setup does

| Step | What happens |
|------|--------------|
| 1. Certificate | Creates a certificate in the account's certificate store, with a private key that cannot be exported, and writes its public half to `certs\spbackup-<server>.cer` |
| 2. App registration | Shows how to create the app registration, upload the `.cer` and grant permissions; asks for the tenant and client IDs; then signs in and checks the permissions, as often as it takes |
| 3. Backup folder and email | Creates `backup-config.psd1` (output folder, optional SMTP settings), stores the SMTP password, sends a test email |
| 4. Jobs | Stops here until `backup-config.psd1` has at least one job |
| 5. Dry run | Runs every job with `--dry-run`: each signs in and lists what it would back up |
| 6. Schedule | Asks for the days and start time and creates the Task Scheduler task |

Each server needs its own certificate (the key cannot leave the server), but
they can all share one app registration: run Setup on the next server and
upload its `.cer` to the same registration.

To renew a certificate, run Setup, answer **n** to "Keep using this
certificate?", and upload the new `.cer`. The emailed report warns when the
certificate is within 30 days of expiry.

---

## Where the settings live

Everything is per-user, which is why Setup and the scheduled task must use the
same account.

| Setting | Stored in |
|---------|-----------|
| Certificate and private key | `Cert:\CurrentUser\My` |
| Tenant ID, client ID, certificate thumbprint, SMTP password | Credential Manager, as `SPBackup:TenantId`, `SPBackup:ClientId`, `SPBackup:CertThumbprint`, `SPBackup:SmtpPassword` |
| Output folder, SMTP server, jobs | `backup-config.psd1` (no secrets) |

```cmd
REM List what is stored
cmdkey /list:SPBackup:*

REM Remove an entry
cmdkey /delete:SPBackup:SmtpPassword
```

`spbackup.ps1` and `Run-Backups.ps1` read these automatically; environment
variables (`TENANT_ID`, `CLIENT_ID`, `CERT_THUMBPRINT`), when set, take
precedence. Check the result at any time with
`pwsh .\spbackup.ps1 library diagnose`.

---

## How a scheduled run works

```
Task Scheduler --> pwsh Run-Backups.ps1 -Headless
                   |
                   +--> backup-config.psd1 (jobs, output, SMTP)
                   +--> Load-Credentials.ps1
                   |    (Credential Manager -> env vars)
                   |
                   +--> spbackup.ps1 <tool> backup ...   (per job)
                   |
                   +--> Email report (SMTP)
```

The SMTP password is removed from the environment before any job starts, so
the backup tools never see it. Only one run per output folder can be active: a
run that starts while another is still going exits straight away.

---

## The scheduled task

Setup creates the task from `spbackup-task.xml`, which it writes next to the
scripts. Windows asks for the account's password when the task is created, so
that it can run while nobody is logged on; Setup never sees that password.

| Setting | Value | Why |
|---------|-------|-----|
| Run as | The account that ran Setup | The certificate and settings are per-user |
| Run whether user is logged on or not | Yes | |
| Priority | 4 | The default of 7 gives the process low disk priority; with anything else using the backup disk, a backup can slow down by orders of magnitude |
| Execution time limit | None | A first backup can take days |
| If already running | Do not start a new instance | |

To change the schedule, run Setup again. Avoid editing the task in the Task
Scheduler window: it cannot show the priority and resets it to 7 on save.

To create the task by hand from the generated file:

```cmd
schtasks /Create /TN "SharePoint Backup" /XML C:\spbackup\spbackup-task.xml /RU <account> /RP * /F
```

`Run-Backups.cmd` does the same job as the task's action, for use from a
shortcut or another scheduler.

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

A scheduled run that starts in the meantime does nothing, and the schedule
takes over once the first run has finished.

---

## Log files

All logs are written to `<BackupBase>\orchestrator-logs\`:

| File | Contents |
|------|----------|
| `backup-report-<timestamp>.txt` | Overall summary (also emailed); notes if the email could not be sent |
| `job-<label>.log` | Full output of the most recent run of each job |

Each job also keeps structured per-run logs in `<BackupBase>\<Out>\logs\`.
