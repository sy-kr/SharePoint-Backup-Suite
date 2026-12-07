# Scheduled Backups and the Config File

`Run-Backups.ps1` runs several backup jobs in sequence, writes a per-job log,
and emails one consolidated report. You don't need it for simple setups — you
can call `spbackup.ps1` directly from cron or Task Scheduler.

Jobs, the output location and SMTP settings live in `backup-config.psd1`, next
to the script (or pass `-Config <path>`):

```powershell
Copy-Item backup-config.example.psd1 backup-config.psd1
```

```powershell
@{
    BackupBase = 'D:\SharePointBackups'
    RetainDays = 180      # library jobs: how long archived versions and deleted files are kept

    Smtp = @{
        Server = 'smtp.example.com'
        From   = 'backups@example.com'
        User   = 'backups@example.com'
        To     = @('admin@example.com')
    }

    Jobs = @(
        @{ Label = 'Team Documents'; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/TeamSite'; Library = 'Documents'; Out = 'TeamSite' }
        @{ Label = 'Team Wiki';      Tool = 'loop';    Url = 'https://loop.cloud.microsoft/p/<workspace-id>'; Out = 'TeamWiki'; Args = @('--raw-loop') }
    )
}
```

| Job setting | Meaning |
|-------------|---------|
| `Label` | Name shown in logs and the report (unique) |
| `Tool` | `library`, `list` or `loop` |
| `Url` | Site, list or Loop workspace URL |
| `Out` | Output folder, relative to `BackupBase` (unique) |
| `Library` | Document library name (`library` jobs) |
| `List` | List name, if it is not in the URL (`list` jobs, optional) |
| `Args` | Extra `spbackup.ps1` flags, e.g. `@('--raw-loop')` (optional) |
| `Quiet` | `$true` leaves the job out of the report unless it fails; the report gives the number of such jobs and their total time (optional) |

The config file holds no secrets and is ignored by git. The script checks it
before running anything and stops with a message naming the bad setting.

Credentials come from environment variables: `TENANT_ID`, `CLIENT_ID`,
`CERT_THUMBPRINT` (or a PFX in `certs/`), and `SMTP_PASSWORD` when `Smtp.User`
is set.

- **Windows** — stored in Credential Manager by `Setup.cmd`, which also
  creates the scheduled task. See [docs/windows.md](windows.md).
- **Linux** — read from an env file by `run-backups.sh`; schedule that with
  cron or a systemd timer. See [docs/linux.md](linux.md).

Run `pwsh ./Run-Backups.ps1` to see job output in the console, or add
`-DryRun` to have every job list what it would back up without downloading
anything. A dry run lists every file of a library that has no backup yet;
for a check that takes seconds per job, `pwsh ./tools/Check-Jobs.ps1` only
confirms that each library job's site and library exist. Scheduled runs pass `-Headless`, which writes only to log files. Reports and per-job logs go
to `<BackupBase>/orchestrator-logs/`.
