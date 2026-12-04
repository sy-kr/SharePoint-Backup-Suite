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

## Table of Contents

- [Getting started on Windows](#getting-started-on-windows)
- [Features](#features)
- [Requirements](#requirements)
- [Manual setup](#manual-setup)
- [Azure App Registration Setup](#azure-app-registration-setup)
- [Command Reference](#command-reference)
- [Environment Variables](#environment-variables)
- [Incremental Backups](#incremental-backups)
- [Office Files and Sensitivity Labels](#office-files-and-sensitivity-labels)
- [Backup Verification](#backup-verification)
- [Diagnostics](#diagnostics)
- [Scheduling](#scheduling)
- [Output Structure](#output-structure)
- [Troubleshooting](#troubleshooting)
- [Project Structure](#project-structure)
- [License](#license)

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

## Requirements

- **PowerShell 7.0+** (`pwsh`) — cross-platform (Linux, macOS, Windows)
- **Microsoft Entra ID app registration** with the [permissions below](#azure-app-registration-setup)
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

Authentication is by certificate; see [Certificate](#certificate) for creating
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

## Azure App Registration Setup

### Microsoft Graph API Permissions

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

### Certificate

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

### SharePoint Embedded (for Loop workspaces)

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

---

## Command Reference

### List Backup

```
pwsh ./spbackup.ps1 list <command> [options]
```

| Command | Description |
|---------|-------------|
| `backup` | Export a Microsoft List to CSV and download attachments |
| `enumerate` | List all Microsoft Lists in a SharePoint site |
| `verify` | Verify backup integrity against manifest |
| `diagnose` | Check auth, decode JWT, test Graph API access |

<details>
<summary><strong>Backup options</strong></summary>

| Option | Description |
|--------|-------------|
| `--url <URL>` | SharePoint site or list URL (required) |
| `--site-url <URL>` | Alias for `--url` (backward-compatible) |
| `--list <name>` | List display name (required unless `--list-id` used) |
| `--list-id <GUID>` | List GUID (alternative to `--list`) |
| `--out <dir>` | Output directory (required) |
| `--concurrency <N>` | Max parallel downloads (default: 4) |
| `--since <ISO date>` | Only items modified after this date |
| `--state <path>` | State file path (default: `<out>/.state.json`) |
| `--force` | Re-export everything, ignoring state |
| `--dry-run` | Enumerate only, no downloads |
| `--skip-attachments` | CSV only, skip attachment download |
| `--verbose` | Human-readable console output |

</details>

**Examples:**

```bash
# List all Microsoft Lists in a site
pwsh ./spbackup.ps1 list enumerate --url "https://contoso.sharepoint.com/sites/team"

# Back up a list by ID, skipping attachments
pwsh ./spbackup.ps1 list backup --url "https://contoso.sharepoint.com/sites/team" \
  --list-id "a1b2c3d4-..." --out ./backup/lists --skip-attachments

# Back up only items modified in the last 7 days
pwsh ./spbackup.ps1 list backup --url "https://contoso.sharepoint.com/sites/team" \
  --list "Tasks" --out ./backup/lists --since "2026-02-09T00:00:00Z"
```

### Loop Backup

```
pwsh ./spbackup.ps1 loop <command> [options]
```

| Command | Description |
|---------|-------------|
| `backup` | Export Loop pages (HTML, Markdown, raw `.loop`) |
| `resolve` | Resolve a URL to Graph resource(s) and print JSON |
| `verify` | Verify backup integrity against manifest |
| `diagnose` | Check auth, decode JWT, test Graph / SPE access |
| `setup-venv` | Force-(re)create Python venv (auto-created on first backup) |

<details>
<summary><strong>Backup options</strong></summary>

| Option | Description |
|--------|-------------|
| `--url <URL>` | Loop URL, SharePoint sharing link, or `loop.cloud.microsoft` URL (required) |
| `--out <dir>` | Output directory (required) |
| `--mode <mode>` | `page` / `workspace` / `auto` (default: auto) |
| `--raw-loop` | Also download raw `.loop` file bytes |
| `--html` | Export HTML (default: on) |
| `--no-html` | Disable HTML export |
| `--md` | Export Markdown (default: on) |
| `--no-md` | Disable Markdown export |
| `--concurrency <N>` | Max parallel downloads (default: 4) |
| `--since <ISO date>` | Only items modified after this date |
| `--state <path>` | State file path (default: `<out>/.state.json`) |
| `--force` | Re-export all items, ignoring state |
| `--dry-run` | Resolve and enumerate only, no downloads |
| `--verbose` | Human-readable console output |

</details>

**Examples:**

```bash
# Back up a single Loop page
pwsh ./spbackup.ps1 loop backup --url "https://loop.cloud.microsoft/p/..." \
  --out ./backup/loop --mode page

# Back up with raw .loop files and verbose output
pwsh ./spbackup.ps1 loop backup --url "https://loop.cloud.microsoft/p/..." \
  --out ./backup/loop --raw-loop --verbose

# Resolve a Loop URL to its Graph resource (useful for debugging)
pwsh ./spbackup.ps1 loop resolve --url "https://loop.cloud.microsoft/p/..."
```

### Library Backup

```
pwsh ./spbackup.ps1 library <command> [options]
```

| Command | Description |
|---------|-------------|
| `backup` | Mirror a document library to disk, keeping previous versions and deleted files |
| `enumerate` | List all document libraries (drives) in a SharePoint site |
| `discover` | List every site and library the app can see; `--as-config` prints them as config jobs |
| `verify` | Check every file exists with the recorded size, and re-hash them (`--sample <percent>` to spot-check, `--repair` to have the next backup re-download any that fail) |
| `diagnose` | Check auth, decode JWT, test Graph API + drive access |

<details>
<summary><strong>Backup options</strong></summary>

| Option | Description |
|--------|-------------|
| `--url <URL>` | SharePoint site URL (required) |
| `--library <name>` | Document library display name (required unless `--library-id` used) |
| `--library-id <ID>` | Drive ID (alternative to `--library`) |
| `--out <dir>` | Output directory (required) |
| `--concurrency <N>` | Parallel downloads, 1–16 (default: 4) |
| `--retain-days <N>` | Days to keep archived versions and deleted files (default: 180; 0 = forever) |
| `--since <ISO date>` | Only files modified after this date |
| `--state <path>` | State file path (default: `<out>/.state.json`) |
| `--force` | Re-download everything |
| `--dry-run` | Report what a run would do; write nothing |
| `--verbose` | Human-readable console output |

</details>

**How it behaves:**

- The first run lists the whole library and downloads it. Later runs ask
  SharePoint only for what changed.
- A run can be stopped at any point (Ctrl+C, reboot, crash). The next run
  carries on; nothing already downloaded is fetched again.
- When a file changes or is deleted on SharePoint, the copy that was in
  `files/` moves to `archive/<run time>/`, at the same path. Archive folders
  older than `--retain-days` are deleted at the end of each run.
- SharePoint sometimes marks an Office file as changed when its content is
  the same. Such a file is downloaded again, but the identical copy is not
  archived. See [Office files and sensitivity labels](#office-files-and-sensitivity-labels).
- A file that fails to download is retried at the start of every later run,
  and the job exits 1 until it succeeds.
- Renaming or moving a folder on SharePoint moves the local folder; nothing
  is downloaded again.

**Examples:**

```bash
# List all document libraries in a site
pwsh ./spbackup.ps1 library enumerate --url "https://contoso.sharepoint.com/sites/team"

# Back up a library by name
pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" \
  --library "Documents" --out ./backup/docs --verbose

# Back up a library by drive ID
pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" \
  --library-id "b!abc123..." --out ./backup/docs

# See what a run would download, without writing anything
pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" \
  --library "Documents" --out ./backup/docs --dry-run

# Spot-check 5% of the backed-up files against their recorded hashes
pwsh ./spbackup.ps1 library verify --out ./backup/docs --sample 5

# List every site and library in the tenant as candidate jobs, to pick from
# and copy into backup-config.psd1
pwsh ./spbackup.ps1 library discover --as-config > backup-config-auto.psd1
```

---

## Environment Variables

| Variable | Required | Description |
|----------|:--------:|-------------|
| `TENANT_ID` | ✅ | Azure AD / Entra tenant ID |
| `CLIENT_ID` | ✅ | App registration client ID |
| `CERT_THUMBPRINT` | — | Thumbprint of a certificate in the current user's store (recommended on Windows) |
| `CERT_PATH` | — | Path to a `.pfx` certificate (default: `certs/spbackup.pfx`) |
| `CERT_PASSWORD` | — | Password for the `.pfx` (if any) |
| `PYTHON` | — | Path to Python executable |
| `PANDOC` | — | Path to Pandoc executable |
| `SEARCH_REGION` | — | SharePoint region for search (e.g. `NAM`, `EUR`, `APC`) |

---

## Incremental Backups

All three tools track state in the output directory:

- **List backup** — `.state.json` holds `lastModifiedDateTime` per list; skips re-export if unchanged
- **Loop backup** — `.state.json` holds an `eTag` per item; skips re-export if unchanged, falls back to SHA-256 hash comparison
- **Library backup** — `index.jsonl` records every file backed up, and `.state.json` holds the position in SharePoint's change feed, so only changes since the last complete run are processed

Use `--force` to re-export everything. Use `--since <ISO date>` to only process recently modified items.

---

## Office Files and Sensitivity Labels

A library backup stores each file exactly as SharePoint serves it when it is
downloaded. For Office files (Word, Excel, PowerPoint, and older formats such
as `.doc`, `.xls` and `.msg`) that is not quite the file that was uploaded,
and three things follow from it.

### The backed-up copy is not byte-for-byte the uploaded file

SharePoint writes library properties into an Office file as it is downloaded.
The size on disk can differ a little from the size SharePoint lists, and two
downloads of the same document can differ in a small part of the file even
though nobody edited it.

The SHA-256 in `index.jsonl` is of the bytes that were received, so `verify`
compares like with like. It cannot be compared with a hash of the original
file taken somewhere else.

### The run after a first backup downloads many Office files again

After an Office file is downloaded for the first time, SharePoint can give it
a new version tag without changing its modified date, and usually without
changing its content. Microsoft does not document this; it is what we have
seen on one tenant, across some 96,000 files. The tag moved in two steps,
hours apart and both within about a day of the first download, and then
stopped: no file was tagged again after the second step.

The backup cannot tell such a file from a real edit without downloading it,
so it downloads it again. Then it compares the two copies:

- **Identical:** the new copy replaces the old one and nothing is archived.
  The log says `Downloaded again, content unchanged`.
- **Different in any way:** the old copy goes to `archive/` like any previous
  version. That includes the few files where only the embedded metadata
  differs.

Expect the two or three runs after a seed to download a large part of the
library's Office files again, then settle down to real changes only. A run
that lands between the two steps sees each of them as a change, so a file
can be downloaded three times in all.

### Files with a sensitivity label

The backup keeps labels as they are. It does not remove a label or decrypt
anything, and it only ever reads from SharePoint.

| The label | What is in the backup | To open it |
|-----------|-----------------------|------------|
| Marks the file only (no encryption) | A normal file; the label is metadata inside it | Nothing special |
| Encrypts the file | An encrypted file: Microsoft's documentation says the encryption stays with the file wherever it is stored | An account the label allows, and Microsoft's Azure Rights Management service to check it |

So a backup of encrypted files protects against deletion, ransomware and
mistakes in SharePoint, but **it cannot be opened if the tenant itself is gone
or its identity and rights services are unavailable**. If your backup has to
survive that, plan for it separately. Microsoft documents two mechanisms, and
both have to be arranged while the tenant is healthy:

- The [super user feature](https://learn.microsoft.com/en-us/purview/encryption-super-users),
  which lets a nominated account remove encryption from files in bulk.
- [Exporting the tenant key](https://learn.microsoft.com/en-us/purview/rights-management-tenant-key),
  through a Microsoft support case.

One library setting needs particular care. If a library's default label is
set to [extend SharePoint permissions to downloaded documents](https://learn.microsoft.com/en-us/purview/sensitivity-labels-sharepoint-extend-permissions),
Microsoft says its downloaded files cannot be opened offline, or once the
original site, folder or file has been deleted. We have not tested how that
applies to files downloaded by this tool; test a restore before relying on a
backup of such a library.

Microsoft's overview:
[sensitivity labels for files in SharePoint and OneDrive](https://learn.microsoft.com/en-us/purview/sensitivity-labels-sharepoint-onedrive-files).

---

## Backup Verification

```bash
pwsh ./spbackup.ps1 list verify --out ./backup/lists
pwsh ./spbackup.ps1 loop verify --out ./backup/loop
pwsh ./spbackup.ps1 library verify --out ./backup/docs
```

List and Loop verify read `manifest.json` and check every file against its
stored SHA-256. Library verify reads `index.jsonl`: every file must exist with
the recorded size, and files are re-hashed (all of them, or `--sample <percent>`
— a full re-hash of a multi-terabyte library takes days).

Library verify can also repair. With `--repair`, every missing or mismatched
file is queued, and the next backup run downloads just those files again. It
is worth doing after a crash or power loss, which can leave recently written
files damaged even though the backup had recorded them as complete:

```bash
pwsh ./spbackup.ps1 library verify --out ./backup/docs --repair
```

Verify needs the library to itself: run it when no backup of that library is
in progress. With `--repair` it holds the index for as long as it runs, so a
backup of that library that starts meanwhile fails straight away and runs
normally the next time.

| Exit Code | Meaning |
|:---------:|---------|
| `0` | All files verified OK |
| `2` | Missing or mismatched files |

---

## Diagnostics

```bash
pwsh ./spbackup.ps1 list diagnose --url "https://..."
pwsh ./spbackup.ps1 loop diagnose --url "https://..."
pwsh ./spbackup.ps1 library diagnose --url "https://..."
```

Checks environment variables, acquires a token, decodes the JWT to show permissions, and tests Graph API connectivity. Pass a URL for site-specific or SPE container tests.

---

## Scheduling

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

The config file holds no secrets and is ignored by git. The script checks it
before running anything and stops with a message naming the bad setting.

Credentials come from environment variables: `TENANT_ID`, `CLIENT_ID`,
`CERT_THUMBPRINT` (or a PFX in `certs/`), and `SMTP_PASSWORD` when `Smtp.User`
is set.

- **Windows** — stored in Credential Manager by `Setup.cmd`, which also
  creates the scheduled task. See [docs/windows.md](docs/windows.md).
- **Linux** — read from an env file by `run-backups.sh`; schedule that with
  cron or a systemd timer. See [docs/linux.md](docs/linux.md).

Run `pwsh ./Run-Backups.ps1` to see job output in the console, or add
`-DryRun` to have every job list what it would back up without downloading
anything. Scheduled runs pass `-Headless`, which writes only to log files. Reports and per-job logs go
to `<BackupBase>/orchestrator-logs/`.

---

## Output Structure

### List Backup

```
<out>/
├── <ListName>.csv                  CSV export of all list items
├── <ListName>_columns.json         Column definitions (name, type, display name)
├── attachments/
│   └── <ItemTitle>__<id>/
│       ├── attachment1.pdf
│       └── attachment2.docx
├── manifest.json                   Backup manifest with hashes
├── .state.json                     Incremental sync state
└── logs/
    └── run-<timestamp>.log.jsonl   Structured log
```

### Loop Backup

```
<out>/
├── items/
│   └── <PageName>__<id>/
│       ├── meta.json               Drive item metadata
│       ├── page.html               HTML export
│       ├── page.md                 Markdown export
│       └── page.loop               Raw .loop file (if --raw-loop)
├── manifest.json                   Backup manifest with hashes
├── .state.json                     Incremental sync state
└── logs/
    └── run-<timestamp>.log.jsonl   Structured log
```

### Library Backup

```
<out>/
├── files/                          The library as it is on SharePoint now
│   ├── Folder A/
│   │   ├── document.docx
│   │   └── Subfolder/
│   │       └── report.pdf
│   └── Folder B/
│       └── spreadsheet.xlsx
├── archive/
│   └── <run time>/                 What that run replaced or found deleted,
│       └── Folder A/               at the path it had in files/
│           └── document.docx
├── index.jsonl                     One record per file and folder (id, eTag, size, SHA-256)
├── .state.json                     Position in SharePoint's change feed
└── logs/
    └── run-<timestamp>.log.jsonl   Structured log
```

---

## Direct Script Invocation

You can also invoke the backup scripts directly (without the dispatcher):

```bash
pwsh ./backup-lists.ps1 backup --url "https://..." --list "Tasks" --out ./backup
pwsh ./backup-loop.ps1 backup --url "https://..." --out ./backup
pwsh ./backup-library.ps1 backup --url "https://..." --library "Documents" --out ./backup
```

---

## Troubleshooting

<details>
<summary><strong>"Token has NO application permissions"</strong></summary>

Admin consent has not been granted. In Azure Portal → App registrations → API permissions → click **Grant admin consent**.
</details>

<details>
<summary><strong>List attachments not downloading</strong></summary>

Attachments require certificate-based SharePoint REST API auth. Run `diagnose` to check. See [SharePoint REST API setup](#microsoft-graph-api-permissions).
</details>

<details>
<summary><strong>Loop backup returns "Could not resolve URL"</strong></summary>

1. Run `diagnose --url "..."` for detailed analysis
2. Check that `Files.Read.All` and `Sites.Read.All` are granted with admin consent
3. For SPE containers, grant guest app permission (see [SharePoint Embedded](#sharepoint-embedded-for-loop-workspaces))
4. Personal Loop workspaces ("My workspace") in OneDrive **cannot** be accessed with app-only credentials
</details>

<details>
<summary><strong>"Region is required" error in search</strong></summary>

Set `SEARCH_REGION` env var (e.g., `SEARCH_REGION=NAM`). Required for app-only search.
</details>

<details>
<summary><strong>Library backup downloads 0 files</strong></summary>

1. Run `library enumerate --url "..."` to confirm the drive exists and the library name matches exactly
2. Run `library diagnose --url "..."` to check permissions
3. If using `--since`, verify the date is not in the future
4. After the first complete backup, later runs only fetch changes — if nothing changed, 0 downloads is expected
</details>

<details>
<summary><strong>Library backup downloads Office files again that nobody changed</strong></summary>

Expected once per file, usually on the run after it was first backed up.
SharePoint re-tags the file without changing it; the backup downloads it,
finds it identical and archives nothing. See
[Office files and sensitivity labels](#office-files-and-sensitivity-labels).
</details>

<details>
<summary><strong>A restored Office file will not open, or asks you to sign in</strong></summary>

It may have a sensitivity label that encrypts it. Open it as an account the
label allows, with the tenant reachable. See
[Files with a sensitivity label](#files-with-a-sensitivity-label).
</details>

<details>
<summary><strong>Library backup reports folders that COULD NOT BE MOVED</strong></summary>

A folder was renamed or moved on SharePoint, and the backup could not move its
own copy to match because another program had something inside it open: a File
Explorer window, a document opened from the backup, or a script walking the
backup folder. Nothing is lost. The folder's files are still backed up, under
the old location, and the run exits with an error so that the next run tries
the move again. Close whatever has the folder open; avoid browsing or scanning
`files/` while a backup is running.
</details>

<details>
<summary><strong>Library backup keeps reporting FAILED files</strong></summary>

A file that cannot be downloaded is retried on every run and listed in the
summary, marked `PERSISTENT FAILURE` after five runs. The error shown is
SharePoint's own (for example, a file it has flagged as malware returns 403).
Once the file is fixed or deleted on SharePoint, the next run clears it.
</details>

---

## Project Structure

```
spbackup.ps1              Main entry point (routes to list / loop / library)
backup-lists.ps1           Microsoft List backup script
backup-loop.ps1            Microsoft Loop backup script
backup-library.ps1         SharePoint Document Library backup script
lib/
├── Common.ps1             Shared helpers (logging, filesystem, state, CLI)
├── GraphAuth.ps1          Certificate loading, Graph & SharePoint tokens
├── GraphApi.ps1           HTTP wrappers with retry / throttle, hashing download
├── SiteResolver.ps1       SharePoint site URL resolution
├── BackupConfig.ps1       backup-config.psd1 loading, report email
├── LibrarySync.ps1        Library backup engine (index, change feed, archive)
└── LibraryWorker.ps1      Per-file download work, run by the worker threads
tools/
├── html_to_md.py          HTML → Markdown converter (Loop-specific)
└── requirements.txt       Python dependencies
certs/
└── README.md              Certificate setup instructions
Run-Backups.ps1            Orchestrator: runs the configured jobs, emails a report
backup-config.example.psd1 Template for backup-config.psd1 (jobs, output, SMTP)
Run-Backups.cmd            Windows launcher (shortcut or another scheduler)
Setup.cmd / Setup.ps1      Windows: guided setup (certificate, app registration,
                           credentials, config, dry run, scheduled task)
Load-Credentials.ps1       Windows: reads credentials from Credential Manager
run-backups.sh             Linux launcher for cron / systemd
docs/
├── windows.md             Task Scheduler & Credential Manager setup
└── linux.md               Cron / systemd timer setup
tests/                     pwsh tests/Test-LibrarySync.ps1, Test-Auth.ps1, Test-Setup.ps1
```

---

## License

[GNU Affero General Public License v3.0](LICENSE). You may use, modify and
redistribute this software, including commercially, provided that modified
versions you distribute or offer as a network service are released under the
same licence.
