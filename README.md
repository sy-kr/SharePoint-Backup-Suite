# SharePoint Backup Suite

Back up SharePoint document libraries, Microsoft Lists and Loop workspaces to
your own storage. One config file says what to back up; one scheduled command
backs it all up and emails you a report.

| | Document libraries | Lists | Loop |
|---|:---:|:---:|:---:|
| What you get | Every file, in SharePoint's folder structure | CSV, with attachments | HTML and Markdown |
| Incremental: only fetches what changed | ✅ | ✅ | ✅ |
| Checked against SHA-256 hashes | ✅ | ✅ | ✅ |
| Dry run before you commit | ✅ | ✅ | ✅ |
| Keeps previous versions and deleted files | ✅ | — | — |
| Resumes an interrupted run | ✅ | — | — |
| Parallel downloads, built for very large libraries | ✅ | — | — |

It needs only PowerShell 7 (plus Python or Pandoc for Loop's Markdown), and
signs in with a certificate, never a client secret.

## Get started on Windows

1. Install [PowerShell 7](https://aka.ms/powershell-release?tag=stable).
2. Download this repository (**Code** → **Download ZIP**) and extract it to a
   folder such as `C:\spbackup`.
3. Log on as the account that will run the backups and double-click
   **`Setup.cmd`**. It creates the certificate, walks you through the app
   registration and checks it, sets up the email report, and creates your
   config file.
4. Add what you want backed up to [`backup-config.psd1`](#the-config-file).
5. Run **`Setup.cmd`** again. It dry-runs your jobs and creates the scheduled
   task.

Setup needs no administrator rights and can be stopped and re-run at any
point. More in [docs/windows.md](docs/windows.md).

## Get started on Linux

Everything except `Setup.cmd` works the same on Linux, scheduled with cron or
systemd. Follow **[docs/linux.md](docs/linux.md)**.

## The config file

`backup-config.psd1` is the one file you edit: where backups go, who gets the
report, and one line per thing to back up.

```powershell
@{
    BackupBase = 'D:\SharePointBackups'
    RetainDays = 180      # how long libraries keep previous versions and deleted files

    Smtp = @{
        Server = 'smtp.example.com'
        From   = 'backups@example.com'
        To     = @('admin@example.com')
    }

    Jobs = @(
        @{ Label = 'Team documents'; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/TeamSite'; Library = 'Documents'; Out = 'TeamSite' }
        @{ Label = 'Project tasks';  Tool = 'list';    Url = 'https://contoso.sharepoint.com/sites/Projects/Lists/Tasks/AllItems.aspx'; Out = 'ProjectTasks' }
        @{ Label = 'Team wiki';      Tool = 'loop';    Url = 'https://loop.cloud.microsoft/p/<workspace-id>'; Out = 'TeamWiki' }
    )
}
```

On Windows, Setup creates the file and you add the jobs. Elsewhere, copy
`backup-config.example.psd1`. To have the jobs written for you, this lists
every library the app can see, ready to paste in:

```powershell
pwsh ./spbackup.ps1 library discover --as-config
```

Every setting is described in [docs/scheduling.md](docs/scheduling.md).

## Run your backups

The scheduled task runs everything in the config and emails the report. To run
it yourself:

```powershell
pwsh ./Run-Backups.ps1 -DryRun    # each job lists what it would back up; nothing is downloaded
pwsh ./Run-Backups.ps1            # run every job now, with output on screen
```

The report and a log per job are written to `<BackupBase>\orchestrator-logs\`.
To check your library backups against their recorded hashes, and queue anything
damaged for the next run:

```powershell
pwsh ./tools/Run-Verify.ps1
```

A first backup of a large library can take days; see
[First run of a large library](docs/windows.md#first-run-of-a-large-library).

## Single commands

The scheduler is optional. Everything goes through `spbackup.ps1`, which you
can call on its own for a one-off backup, from your own scripts, or to look
around:

```powershell
# Back up one thing
pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" --library "Documents" --out ./backup/docs
pwsh ./spbackup.ps1 list    backup --url "https://contoso.sharepoint.com/sites/team" --list "Tasks" --out ./backup/tasks
pwsh ./spbackup.ps1 loop    backup --url "https://loop.cloud.microsoft/p/..." --out ./backup/wiki

# See what is there, and what a run would do
pwsh ./spbackup.ps1 library discover
pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" --library "Documents" --out ./backup/docs --dry-run

# Check a backup, and the sign-in
pwsh ./spbackup.ps1 library verify --out ./backup/docs
pwsh ./spbackup.ps1 library diagnose
```

All commands and options are in [docs/commands.md](docs/commands.md).

## Office files and sensitivity labels

Read this before relying on a library backup for Office documents:

- **Copies are not byte-for-byte the uploaded file.** SharePoint writes
  library properties into Office files as it serves them.
- **The runs after a first backup download many Office files again.**
  SharePoint re-tags them after their first download; unchanged copies are
  not archived.
- **A file encrypted by a sensitivity label stays encrypted in the backup.**
  It cannot be opened if the tenant, or its identity and rights services, are
  unavailable.

Details, and what to arrange in advance, are in
[docs/office-files.md](docs/office-files.md).

## Documentation

| Topic | Where |
|-------|-------|
| Windows: Setup, credentials, the scheduled task, first run | [docs/windows.md](docs/windows.md) |
| Linux: setup, cron and systemd | [docs/linux.md](docs/linux.md) |
| The config file and scheduled runs | [docs/scheduling.md](docs/scheduling.md) |
| Commands, options, environment variables, verify, output layout | [docs/commands.md](docs/commands.md) |
| App registration: permissions, certificate, Loop access | [docs/app-registration.md](docs/app-registration.md) |
| Office files and sensitivity labels | [docs/office-files.md](docs/office-files.md) |
| Troubleshooting | [docs/troubleshooting.md](docs/troubleshooting.md) |

## License

[GNU Affero General Public License v3.0](LICENSE). You may use, modify and
redistribute this software, including commercially, provided that modified
versions you distribute or offer as a network service are released under the
same licence.
