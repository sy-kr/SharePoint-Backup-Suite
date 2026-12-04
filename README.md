# SharePoint Backup Suite

> [!WARNING]
> **Vibe-coded.** This project was built almost entirely through AI-assisted development (GitHub Copilot / Claude). It has been tested and is currently used in a production environment for performing backups of Microsoft Loop workspaces, Microsoft Lists, and SharePoint Document Libraries. Review the code before trusting it with anything important, and please [open an issue](../../issues) if you find bugs.

A unified PowerShell backup utility for Microsoft 365 - export **Microsoft Lists** to CSV (with attachments), **Microsoft Loop** pages to HTML / Markdown, and **SharePoint Document Libraries** with full folder structure.

```bash
# Back up a Microsoft List (CSV + attachments)
pwsh ./spbackup.ps1 list backup --url "https://contoso.sharepoint.com/sites/team" --list "Tasks" --out ./backup/lists

# Back up a Loop workspace (HTML + Markdown)
pwsh ./spbackup.ps1 loop backup --url "https://loop.cloud.microsoft/p/..." --out ./backup/loop

# Back up a SharePoint Document Library (all files)
pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" --library "Documents" --out ./backup/docs
```

## Getting started on Windows

1. Install [PowerShell 7](https://aka.ms/powershell-release?tag=stable).
2. Download this repository (**Code** → **Download ZIP**) and extract it to a
   folder such as `C:\spbackup`.
3. Log on as the account that will run the backups and double-click
   **`Setup.cmd`**.

Setup creates a certificate, shows you how to make the app registration and
checks that it works, sets up the email report, and stops when it is time to
add your jobs to `backup-config.psd1`. Run it again afterwards: it dry-runs the
jobs and creates the scheduled task. It can be stopped and re-run at any
point. Details are in [docs/windows.md](docs/windows.md).

On Linux, or to run a single backup by hand, see [Manual setup](#manual-setup).

---

## Features

| Feature | List Backup | Loop Backup | Library Backup |
|---------|:-----------:|:-----------:|:--------------:|
| Incremental sync (skip unchanged items) | ✅ | ✅ | ✅ |
| Atomic writes (no partial files) | ✅ | ✅ | ✅ |
| SHA-256 integrity verification | ✅ | ✅ | ✅ |
| JSONL structured logging | ✅ | ✅ | ✅ |
| Parallel downloads | — | — | ✅ |
| Resumes an interrupted run | — | — | ✅ |
| Keeps previous versions and deleted files (180 days by default) | — | — | ✅ |
| Follows folder renames and moves | — | — | ✅ |
| Retries failed files on every later run | — | ✅ | ✅ |
| Retry with exponential backoff | ✅ | ✅ | ✅ |
| Dry-run mode | ✅ | ✅ | ✅ |
| Delta query (hundreds of thousands of files) | — | — | ✅ |
| Preserves folder structure | — | — | ✅ |
| CSV export | ✅ | — | — |
| List attachment download | ✅ | — | — |
| HTML export | — | ✅ | — |
| Markdown export (Python / Pandoc) | — | ✅ | — |
| Raw `.loop` file download | — | ✅ | — |
| Loop URL resolution (6 strategies) | — | ✅ | — |
| Certificate authentication (no client secrets) | ✅ | ✅ | ✅ |

---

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

Details and what to arrange in advance:
[docs/office-files.md](docs/office-files.md).

---

## Requirements

- **PowerShell 7.0+** (`pwsh`) — cross-platform (Linux, macOS, Windows)
- **Microsoft Entra ID app registration** with the [permissions listed here](docs/app-registration.md)
- **Python 3.8+** *(optional)* — for Loop HTML → Markdown conversion (venv auto-created on first run)
- **Pandoc** *(optional)* — fallback Markdown converter

---

## Manual setup

For Linux, or for running the tools without `Setup.cmd`.

### 1. Clone & navigate

```bash
git clone https://github.com/sy-kr/unified_sharepoint_backup.git spbackup
cd spbackup
```

### 2. Set environment variables

```bash
export TENANT_ID="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
export CLIENT_ID="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
```

Authentication is by certificate; see [Certificate](docs/app-registration.md#certificate) for creating
one. On Linux a PFX at `certs/spbackup.pfx` is picked up automatically.

### 3. Run a backup

```bash
# Back up a Microsoft List
pwsh ./spbackup.ps1 list backup \
  --url "https://contoso.sharepoint.com/sites/team" \
  --list "Tasks" \
  --out ./backup/lists \
  --verbose

# Back up a Loop workspace
pwsh ./spbackup.ps1 loop backup \
  --url "https://loop.cloud.microsoft/p/..." \
  --out ./backup/loop \
  --verbose

# Back up a SharePoint Document Library
pwsh ./spbackup.ps1 library backup \
  --url "https://contoso.sharepoint.com/sites/team" \
  --library "Documents" \
  --out ./backup/docs \
  --verbose
```

### 4. (Optional) Python for Markdown conversion

If Python 3.8+ is on your PATH, the Loop backup will **automatically create a venv** and install
dependencies on first run. No manual setup needed.

To force-recreate the venv (e.g. after updating `requirements.txt`):

```bash
pwsh ./spbackup.ps1 loop setup-venv
```

---

## Documentation

| Topic | Where |
|-------|-------|
| Windows: Setup, credentials, the scheduled task, first run | [docs/windows.md](docs/windows.md) |
| Linux: cron and systemd | [docs/linux.md](docs/linux.md) |
| App registration: permissions, certificate, Loop access | [docs/app-registration.md](docs/app-registration.md) |
| Commands, options, environment variables, verify, output layout | [docs/commands.md](docs/commands.md) |
| Scheduled runs and `backup-config.psd1` | [docs/scheduling.md](docs/scheduling.md) |
| Office files and sensitivity labels | [docs/office-files.md](docs/office-files.md) |
| Troubleshooting | [docs/troubleshooting.md](docs/troubleshooting.md) |

---

## Project Structure

```
Setup.cmd / Setup.ps1      Windows: guided setup (certificate, app registration,
                           credentials, config, dry run, scheduled task)
Run-Backups.ps1            Orchestrator: runs the configured jobs, emails a report
Run-Backups.cmd            Windows launcher (shortcut or another scheduler)
run-backups.sh             Linux launcher for cron / systemd
spbackup.ps1               Command line (routes to list / loop / library)
backup-config.example.psd1 Template for backup-config.psd1 (jobs, output, SMTP)
lib/
├── backup-lists.ps1       Microsoft List backup tool
├── backup-loop.ps1        Microsoft Loop backup tool
├── backup-library.ps1     SharePoint Document Library backup tool
├── LibrarySync.ps1        Library backup engine (index, change feed, archive)
├── LibraryWorker.ps1      Per-file download work, run by the worker threads
├── Common.ps1             Shared helpers (logging, filesystem, state, CLI)
├── GraphAuth.ps1          Certificate loading, Graph & SharePoint tokens
├── GraphApi.ps1           HTTP wrappers with retry / throttle, hashing download
├── SiteResolver.ps1       SharePoint site URL resolution
├── BackupConfig.ps1       backup-config.psd1 loading, report email
└── Load-Credentials.ps1   Windows: reads credentials from Credential Manager
tools/
├── Run-Verify.ps1         Verifies every library in the config, with --repair
├── html_to_md.py          HTML → Markdown converter (Loop-specific)
└── requirements.txt       Python dependencies
certs/                     Where a PFX certificate goes on Linux
docs/                      See Documentation above
tests/                     pwsh tests/Test-LibrarySync.ps1, Test-Auth.ps1, Test-Setup.ps1
```

---

## License

[GNU Affero General Public License v3.0](LICENSE). You may use, modify and
redistribute this software, including commercially, provided that modified
versions you distribute or offer as a network service are released under the
same licence.
