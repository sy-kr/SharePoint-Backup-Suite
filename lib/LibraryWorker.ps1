# ─────────────────────────────────────────────────────────────────────────────
# LibraryWorker.ps1 — per-file work for the library backup
# ─────────────────────────────────────────────────────────────────────────────
# Dot-sourced by the main script and by each download worker runspace (see
# Start-SyncWorkers in LibrarySync.ps1).  Needs Common.ps1 and GraphApi.ps1.
#
# Provides:
#   Move-ToArchive       — move a replaced / deleted file or folder into archive/
#   Invoke-DownloadTask  — download one file and put it in place
# ─────────────────────────────────────────────────────────────────────────────

function Move-ToArchive {
    <#
    .SYNOPSIS
        Move a file or directory from files/ into this run's archive folder,
        keeping its relative path.  Never overwrites: if something is already
        archived at that path, a ".~N" suffix is added.  Returns the new path.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$FilesRoot,
        [Parameter(Mandatory)][string]$ArchiveRoot
    )
    $target    = Join-Path $ArchiveRoot ([System.IO.Path]::GetRelativePath($FilesRoot, $Path))
    $candidate = $target
    for ($n = 1; [System.IO.File]::Exists($candidate) -or [System.IO.Directory]::Exists($candidate); $n++) {
        $candidate = "$target.~$n"
    }
    [void][System.IO.Directory]::CreateDirectory((Split-Path $candidate -Parent))
    if ([System.IO.Directory]::Exists($Path)) {
        [System.IO.Directory]::Move($Path, $candidate)
    } else {
        [System.IO.File]::Move($Path, $candidate)
    }
    return $candidate
}

function Invoke-DownloadTask {
    <#
    .SYNOPSIS
        Download one file to its place under files/.
    .DESCRIPTION
        The body is written to $Task.Partial and only moved to $Task.Dest once
        complete.  Whatever it replaces — the previous version at $Task.OldPath
        (which differs from Dest after a rename or move) or any file already
        at Dest — goes to the archive when $Task.Archive is set, and is
        otherwise deleted (a re-download of the same version).  A replaced
        file with the same content as the download is never archived:
        SharePoint gives Office files a new eTag without changing them.  The
        file's modified time is set to SharePoint's.
    .PARAMETER Task
        Hashtable: Uri, Partial, Dest, OldPath ('' if none), Archive (bool),
        FilesRoot, ArchiveRoot, Modified ([datetime] UTC or $null).
    .OUTPUTS
        The Save-GraphFile result, plus Archived = $true if something was archived
        and Unchanged = $true if the download matched what was already there.
    #>
    param([Parameter(Mandatory)][hashtable]$Task)

    [void][System.IO.Directory]::CreateDirectory((Split-Path $Task.Partial -Parent))
    $result = Save-GraphFile -Uri $Task.Uri -Path $Task.Partial
    if (-not $result.Ok) { return $result }

    foreach ($replaced in @($Task.OldPath, $Task.Dest) | Select-Object -Unique) {
        if (-not $replaced -or -not [System.IO.File]::Exists($replaced)) { continue }
        $same = [System.IO.FileInfo]::new($replaced).Length -eq $result.Size -and (Get-FileSHA256 -Path $replaced) -eq $result.Sha256
        if ($same) { $result.Unchanged = $true }
        if ($Task.Archive -and -not $same) {
            [void](Move-ToArchive -Path $replaced -FilesRoot $Task.FilesRoot -ArchiveRoot $Task.ArchiveRoot)
            $result.Archived = $true
        } else {
            [System.IO.File]::SetAttributes($replaced, 'Normal')   # a read-only file cannot be deleted
            [System.IO.File]::Delete($replaced)
        }
    }

    [void][System.IO.Directory]::CreateDirectory((Split-Path $Task.Dest -Parent))
    [System.IO.File]::Move($Task.Partial, $Task.Dest)
    if ($Task.Modified) { [System.IO.File]::SetLastWriteTimeUtc($Task.Dest, $Task.Modified) }
    return $result
}
