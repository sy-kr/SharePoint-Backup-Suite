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
                   +--> lib/Load-Credentials.ps1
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
shortcut or another scheduler. Do not use it as the action of a Task Scheduler
task: ending the task then stops only `cmd.exe` and leaves the backup running
in a `pwsh` process that Task Scheduler no longer knows about. Start `pwsh`
directly, as the generated task does.

---

## First run of a large library

The first run downloads everything and can take days. Start it from the task
rather than in a console: a console run dies when its session is signed out,
and many servers sign out disconnected remote desktop sessions automatically.

```powershell
schtasks /Run /TN "SharePoint Backup"

# Follow the job that is running now
Get-Content (Get-ChildItem "<BackupBase>\orchestrator-logs\job-*.log" | Sort-Object LastWriteTime | Select-Object -Last 1) -Wait -Tail 20
```

- Add `Args = @('--verbose')` to a job to list every file as it downloads.
  With or without it, a progress line is written every minute:
  `1,234 downloaded (40.60 GB; 10.0 MB/s now, 5.8 average), ...`
- It is safe to stop (end the task, reboot). The next run lists the library
  again, skips what is already on disk and carries on. If `pwsh` is still
  running after you end the task, the task starts it through a `.cmd` file;
  see [The scheduled task](#the-scheduled-task).

A scheduled start while it is still running does nothing, and the schedule
takes over once the first run has finished.

To check a finished backup, `tools\Run-Verify.ps1` verifies every library in
the config (see [Backup Verification](commands.md#backup-verification)). A full
check can take days, so run it from a second scheduled task with the same
settings as the backup task, not in a console.

The next two or three runs usually download a large share of the Office
files again. That is SharePoint re-tagging them, not a fault; see
[Office files and sensitivity labels](office-files.md).

---

## Log files

All logs are written to `<BackupBase>\orchestrator-logs\`:

| File | Contents |
|------|----------|
| `backup-report-<timestamp>.txt` | Overall summary (also emailed); notes if the email could not be sent |
| `job-<label>.log` | Full output of the most recent run of each job |

Each job also keeps structured per-run logs in `<BackupBase>\<Out>\logs\`.
