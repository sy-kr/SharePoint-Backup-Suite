# Troubleshooting

<details>
<summary><strong>"Token has NO application permissions"</strong></summary>

Admin consent has not been granted. In Azure Portal → App registrations → API permissions → click **Grant admin consent**.
</details>

<details>
<summary><strong>List attachments not downloading</strong></summary>

Attachments require certificate-based SharePoint REST API auth. Run `diagnose` to check. See [SharePoint REST API setup](app-registration.md#microsoft-graph-api-permissions).
</details>

<details>
<summary><strong>Loop backup returns "Could not resolve URL"</strong></summary>

1. Run `diagnose --url "..."` for detailed analysis
2. Check that `Files.Read.All` and `Sites.Read.All` are granted with admin consent
3. For SPE containers, grant guest app permission (see [SharePoint Embedded](app-registration.md#sharepoint-embedded-for-loop-workspaces))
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
[Office files and sensitivity labels](office-files.md).
</details>

<details>
<summary><strong>A restored Office file will not open, or asks you to sign in</strong></summary>

It may have a sensitivity label that encrypts it. Open it as an account the
label allows, with the tenant reachable. See
[Files with a sensitivity label](office-files.md#files-with-a-sensitivity-label).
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
