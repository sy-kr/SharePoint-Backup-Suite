# Command Reference

## List Backup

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

## Loop Backup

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

Markdown export is on by default and needs Python 3.8+ on the PATH (the venv
and its dependencies are set up on the first run) or, failing that, Pandoc.
With neither, the backup stops with an error; pass `--html` on its own to
export HTML only.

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

## Library Backup

```
pwsh ./spbackup.ps1 library <command> [options]
```

| Command | Description |
|---------|-------------|
| `backup` | Mirror a document library to disk, keeping previous versions and deleted files |
| `enumerate` | List all document libraries (drives) in a SharePoint site |
| `discover` | List every site, subsite and library the app can see; `--as-config` prints them as config jobs |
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
  archived. See [Office files and sensitivity labels](office-files.md).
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

# List every site, subsite and library in the tenant as candidate jobs, to
# pick from and copy into backup-config.psd1
pwsh ./spbackup.ps1 library discover --as-config > backup-config-auto.psd1
```

`discover --as-config` gives each job an output folder that is the path of the
library's address: `https://contoso.sharepoint.com/sites/team/Shared%20Documents`
goes to `sites\team\Shared Documents`. An address is unique and does not change
when a site or library is renamed, so running discovery again later gives the
same folders. A library is still named in the job by its title.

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

To verify every library in `backup-config.psd1` in one go, with `--repair`:

```bash
pwsh ./tools/Run-Verify.ps1
```

Each library's output is also written to
`<BackupBase>/orchestrator-logs/verify-<label>.log`.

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
