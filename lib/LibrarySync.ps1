# ─────────────────────────────────────────────────────────────────────────────
# LibrarySync.ps1 — the document-library backup engine
# ─────────────────────────────────────────────────────────────────────────────
# Keeps <out>/files as a mirror of one SharePoint drive:
#
#   <out>/files/...            current files, in SharePoint's folder structure
#   <out>/archive/<run>/...    previous versions and files deleted on SharePoint,
#                              pruned after the retention period
#   <out>/index.jsonl          one record per file and folder (see below)
#   <out>/.partial/            downloads in progress
#
# index.jsonl is the single source of truth for what has been backed up.  It is
# append-only during a run, so an interrupted run loses nothing: the next run
# reads it and carries on.  (A power cut can lose the last minute of records;
# those files are then matched by size and date, or downloaded again.)  The
# last record for an id wins:
#
#   file     {"id","parent","name","eTag","size","sha256","modified"}
#   folder   {"id","folder":true,"parent","name"}     (the root: "root":true)
#   removed  {"id","removed":"<time>"}                 gone from SharePoint
#   failed   {"id","failed":<runs>,"error","since","name"}   retried every run;
#            kept alongside the file's own record, if it has one
#
# Items are tracked by id and paths are derived from the folder records,
# because Graph's delta feed does not re-send a folder's contents when the
# folder is renamed or moved.
#
# Threading: the main thread walks the delta feed, decides what to do, and is
# the only writer of the index and the log.  Worker runspaces only download
# (Invoke-DownloadTask); they receive tasks and return results through the
# queues in $Ctx.Shared.
# ─────────────────────────────────────────────────────────────────────────────

$script:DELTA_SELECT      = 'id,name,size,file,folder,root,deleted,parentReference,lastModifiedDateTime,eTag'
$script:PERSISTENT_AFTER  = 5      # runs a file must fail before it is reported as persistent
$script:PROGRESS_SECONDS  = 60

# Slots of an in-memory file record ($Index.Files[id])
$script:F_PARENT = 0
$script:F_NAME   = 1
$script:F_ETAG   = 2
$script:F_SEEN   = 3   # set to the run marker when the item is seen in a full scan
$script:F_SIZE   = 4   # only loaded for verify
$script:F_SHA256 = 5   # only loaded for verify

$script:SYNC_WORKER_SCRIPT = @'
param($ProjectRoot, $Shared)
$ErrorActionPreference = 'Stop'
$script:ProjectRoot = $ProjectRoot
. (Join-Path $ProjectRoot 'lib' 'Common.ps1')
. (Join-Path $ProjectRoot 'lib' 'GraphApi.ps1')
. (Join-Path $ProjectRoot 'lib' 'LibraryWorker.ps1')
$script:LogQueue = $Shared.Logs
$script:Throttle = $Shared.Throttle
function Get-GraphToken { $Shared.Token }   # kept fresh by the main thread
foreach ($task in $Shared.Queue.GetConsumingEnumerable()) {
    $result = try {
        Invoke-DownloadTask -Task $task
    } catch {
        @{ Ok = $false; StatusCode = 0; Error = $_.Exception.Message }
    }
    $result.Task = $task
    $Shared.Results.Enqueue($result)
}
'@

# ─────────────────────────────────────────────────────────────────────────────
# Index
# ─────────────────────────────────────────────────────────────────────────────
function ConvertTo-SafeSegment {
    <# Make one SharePoint file or folder name safe to use as a local path segment. #>
    param([string]$Name)
    $safe = ($Name -replace '[<>:"\\/|?*\x00-\x1F]', '_').Trim('.', ' ')
    if ([string]::IsNullOrWhiteSpace($safe)) { return '_' }
    return $safe
}

function Open-LibraryIndex {
    <#
    .SYNOPSIS
        Load <OutDir>/index.jsonl into memory.
    .PARAMETER WithHashes
        Also keep each file's size and SHA-256 (verify needs them; a backup
        run does not, and at millions of files they are worth leaving out).
    .OUTPUTS
        Hashtable: Files (id -> record, see the F_* slots), Folders
        (id -> parent, name), Failed (id -> Runs, Error, Since, Name),
        RootId, Lines, plus the append writer once something is written.
    #>
    param([Parameter(Mandatory)][string]$OutDir, [switch]$WithHashes)

    $index = @{
        Path       = Join-Path $OutDir 'index.jsonl'
        Files      = [System.Collections.Generic.Dictionary[string, object[]]]::new()
        Folders    = [System.Collections.Generic.Dictionary[string, string[]]]::new()
        Failed     = [System.Collections.Generic.Dictionary[string, hashtable]]::new()
        PathCache  = [System.Collections.Generic.Dictionary[string, string]]::new()
        RootId     = ''
        Lines      = 0
        Writer     = $null
        WithHashes = [bool]$WithHashes
        ReadOnly   = $false   # dry runs: apply records in memory only
        SeenMarker = $null    # set for a run; stamped on every record it touches
    }
    if (-not [System.IO.File]::Exists($index.Path)) { return $index }

    $badLines = 0
    $value    = [System.Text.Json.JsonElement]::new()
    $reader   = [System.IO.StreamReader]::new($index.Path)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line.Length -eq 0) { continue }
            $index.Lines++
            $doc = $null
            try {
                $doc  = [System.Text.Json.JsonDocument]::Parse($line)
                $root = $doc.RootElement
                $id   = $root.GetProperty('id').GetString()
                if ($root.TryGetProperty('removed', [ref]$value)) {
                    Remove-IndexEntry -Index $index -Id $id
                } elseif ($root.TryGetProperty('folder', [ref]$value)) {
                    if ($root.TryGetProperty('root', [ref]$value)) {
                        $index.RootId = $id
                    } else {
                        Set-IndexFolder -Index $index -Id $id -Parent $root.GetProperty('parent').GetString() `
                            -Name $root.GetProperty('name').GetString()
                    }
                } elseif ($root.TryGetProperty('failed', [ref]$value)) {
                    $index.Failed[$id] = @{
                        Runs  = $value.GetInt32()
                        Error = $root.GetProperty('error').GetString()
                        Since = $root.GetProperty('since').GetString()
                        Name  = $root.GetProperty('name').GetString()
                    }
                } else {
                    Set-IndexFile -Index $index -Id $id -Parent $root.GetProperty('parent').GetString() `
                        -Name $root.GetProperty('name').GetString() -ETag $root.GetProperty('eTag').GetString() `
                        -Size $root.GetProperty('size').GetInt64() -Sha256 $root.GetProperty('sha256').GetString()
                }
            } catch {
                $badLines++
            } finally {
                if ($doc) { $doc.Dispose() }
            }
        }
    } finally {
        $reader.Dispose()
    }
    if ($badLines -gt 0) {
        # Expected after a crash mid-write: the half-written last line is simply redone.
        Write-LogJsonl -Level 'WARN' -Event 'index_bad_lines' -Message "Ignored $badLines unreadable line(s) in $($index.Path)"
    }
    return $index
}

function Set-IndexFile {
    <# Record a backed-up file in memory (clears any pending failure for it). #>
    param($Index, [string]$Id, [string]$Parent, [string]$Name, [string]$ETag, [long]$Size, [string]$Sha256)
    # Parent ids repeat for every file in a folder; interning stores each once.
    $record = [object[]]::new(6)
    $record[$script:F_PARENT] = [string]::Intern($Parent)
    $record[$script:F_NAME]   = $Name
    $record[$script:F_ETAG]   = $ETag
    $record[$script:F_SEEN]   = $Index.SeenMarker
    if ($Index.WithHashes) {
        $record[$script:F_SIZE]   = $Size
        $record[$script:F_SHA256] = $Sha256
    }
    $Index.Files[$Id] = $record
    [void]$Index.Failed.Remove($Id)
}

function Set-IndexFolder {
    param($Index, [string]$Id, [string]$Parent, [string]$Name)
    # A new folder changes no existing path; a renamed or moved one changes
    # the path of everything beneath it.
    if ($Index.Folders.ContainsKey($Id)) { $Index.PathCache.Clear() }
    $Index.Folders[$Id] = [string[]]@([string]::Intern($Parent), $Name)
}

function Remove-IndexEntry {
    param($Index, [string]$Id)
    if ($Index.Folders.Remove($Id)) { $Index.PathCache.Clear() }
    [void]$Index.Files.Remove($Id)
    [void]$Index.Failed.Remove($Id)
}

function Open-IndexWriter {
    <#
        Open index.jsonl for appending, if it is not already.  While it is
        open, no other process can load or write this index.
    #>
    param($Index)
    if ($Index.Writer) { return }
    $stream = [System.IO.FileStream]::new($Index.Path, 'Append', 'Write', 'Read')
    $Index.Writer = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($false))
    $Index.Writer.AutoFlush = $true
}

function Add-IndexRecord {
    <#
    .SYNOPSIS
        Append one record to index.jsonl and apply it in memory.
    .PARAMETER Record
        Ordered hashtable in one of the shapes described at the top of this file.
    #>
    param($Index, [System.Collections.IDictionary]$Record)

    if (-not $Index.ReadOnly) {
        Open-IndexWriter -Index $Index
        $Index.Writer.WriteLine(($Record | ConvertTo-Json -Compress))
        $Index.Lines++
    }

    $id = $Record['id']
    if ($Record.Contains('removed')) {
        Remove-IndexEntry -Index $Index -Id $id
    } elseif ($Record.Contains('folder')) {
        if ($Record.Contains('root')) { $Index.RootId = $id }
        else { Set-IndexFolder -Index $Index -Id $id -Parent $Record['parent'] -Name $Record['name'] }
    } elseif ($Record.Contains('failed')) {
        $Index.Failed[$id] = @{ Runs = $Record['failed']; Error = $Record['error']; Since = $Record['since']; Name = $Record['name'] }
    } else {
        Set-IndexFile -Index $Index -Id $id -Parent $Record['parent'] -Name $Record['name'] -ETag $Record['eTag'] `
            -Size $Record['size'] -Sha256 $Record['sha256']
    }
}

function Get-IndexFolderPath {
    <#
    .SYNOPSIS
        Relative local path of a folder ('' for the library root), built from
        the folder records.  $null if the chain is broken, i.e. a parent
        folder has not been seen yet.  Paths are cached per folder, so the
        cost per file is one lookup.
    #>
    param($Index, [string]$FolderId)

    # Walk up to the root, or to the nearest ancestor whose path is known...
    $chain  = [System.Collections.Generic.List[string]]::new()
    $id     = $FolderId
    $path   = $null
    $folder = $null
    while ($true) {
        if ($id -eq $Index.RootId) { $path = ''; break }
        if ($Index.PathCache.TryGetValue($id, [ref]$path)) { break }
        if ($chain.Count -gt 250 -or -not $Index.Folders.TryGetValue($id, [ref]$folder)) { return $null }
        $chain.Add($id)
        $id = $folder[0]
    }
    # ...then build back down, remembering every level.
    for ($i = $chain.Count - 1; $i -ge 0; $i--) {
        $path = [System.IO.Path]::Combine($path, (ConvertTo-SafeSegment $Index.Folders[$chain[$i]][1]))
        $Index.PathCache[$chain[$i]] = $path
    }
    return $path
}

function Get-IndexFilePath {
    <# Relative local path of an indexed file record, or $null if its folder is unknown. #>
    param($Index, [object[]]$Record)
    $folderPath = Get-IndexFolderPath -Index $Index -FolderId $Record[$script:F_PARENT]
    if ($null -eq $folderPath) { return $null }
    return [System.IO.Path]::Combine($folderPath, (ConvertTo-SafeSegment $Record[$script:F_NAME]))
}

function Close-LibraryIndex {
    <#
    .SYNOPSIS
        Close the index.  With -Compact, rewrite it without superseded and
        removed records once those make up a meaningful share of the file.
    #>
    param($Index, [switch]$Compact)

    if ($Index.Writer) { $Index.Writer.Dispose(); $Index.Writer = $null }
    $live = $Index.Files.Count + $Index.Folders.Count + $Index.Failed.Count + 1
    if (-not $Compact -or $Index.Lines -le ($live * 1.2 + 1000)) { return }

    # Pass 1: the lines that still count for each id.  That is its last file,
    # folder or removed record, plus a failure recorded after it: a failure
    # marks the file for another download but does not replace its record.
    $value      = [System.Text.Json.JsonElement]::new()
    $last       = [System.Collections.Generic.Dictionary[string, int]]::new()
    $lastFailed = [System.Collections.Generic.Dictionary[string, int]]::new()
    $gone       = [System.Collections.Generic.HashSet[string]]::new()
    $lineNo = 0
    foreach ($line in [System.IO.File]::ReadLines($Index.Path)) {
        $lineNo++
        if ($line.Length -eq 0) { continue }
        try {
            $doc = [System.Text.Json.JsonDocument]::Parse($line)
            try {
                $id = $doc.RootElement.GetProperty('id').GetString()
                if ($doc.RootElement.TryGetProperty('failed', [ref]$value)) {
                    $lastFailed[$id] = $lineNo
                } else {
                    $last[$id] = $lineNo
                    [void]$lastFailed.Remove($id)
                    if ($doc.RootElement.TryGetProperty('removed', [ref]$value)) { [void]$gone.Add($id) } else { [void]$gone.Remove($id) }
                }
            } finally { $doc.Dispose() }
        } catch { }
    }
    # Pass 2: keep only those lines.
    $tmp    = "$($Index.Path).compact"
    $writer = [System.IO.StreamWriter]::new($tmp, $false, [System.Text.UTF8Encoding]::new($false))
    $kept   = 0
    try {
        $lineNo = 0
        foreach ($line in [System.IO.File]::ReadLines($Index.Path)) {
            $lineNo++
            if ($line.Length -eq 0) { continue }
            try {
                $doc = [System.Text.Json.JsonDocument]::Parse($line)
                try { $id = $doc.RootElement.GetProperty('id').GetString() } finally { $doc.Dispose() }
            } catch { continue }
            $n = 0
            $keep = ($last.TryGetValue($id, [ref]$n) -and $n -eq $lineNo -and -not $gone.Contains($id)) -or
                    ($lastFailed.TryGetValue($id, [ref]$n) -and $n -eq $lineNo)
            if ($keep) { $writer.WriteLine($line); $kept++ }
        }
    } finally {
        $writer.Dispose()
    }
    Move-FileReliable -Source $tmp -Destination $Index.Path
    Write-LogJsonl -Level 'INFO' -Event 'index_compacted' -Message "Index compacted: $($Index.Lines) -> $kept record(s)"
    $Index.Lines = $kept
}

function Remove-ExpiredArchives {
    <#
    .SYNOPSIS
        Delete archive/<run> folders older than $RetainDays (0 = keep forever).
        Only folders named like a run timestamp are touched.  Returns the count removed.
    #>
    param([Parameter(Mandatory)][string]$ArchiveDir, [int]$RetainDays)

    if ($RetainDays -le 0 -or -not [System.IO.Directory]::Exists($ArchiveDir)) { return 0 }
    $cutoff  = (Get-Date).ToUniversalTime().AddDays(-$RetainDays)
    $removed = 0
    foreach ($dir in [System.IO.Directory]::GetDirectories($ArchiveDir)) {
        $name  = Split-Path $dir -Leaf
        $stamp = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($name, 'yyyyMMddTHHmmssZ', [cultureinfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]'AssumeUniversal, AdjustToUniversal', [ref]$stamp)) { continue }
        if ($stamp -ge $cutoff) { continue }
        Remove-Item -LiteralPath $dir -Recurse -Force
        $removed++
        Write-LogJsonl -Level 'INFO' -Event 'archive_pruned' -Message "Removed archive older than $RetainDays days: $name"
    }
    return $removed
}

# ─────────────────────────────────────────────────────────────────────────────
# Worker pool
# ─────────────────────────────────────────────────────────────────────────────
function Start-SyncWorkers {
    <# Start $Count download runspaces consuming $Ctx.Shared.Queue. #>
    param($Ctx, [int]$Count)
    $Ctx.Shared.Token = Get-GraphToken
    $Ctx.Workers = @(foreach ($n in 1..$Count) {
        $ps = [powershell]::Create()
        [void]$ps.AddScript($script:SYNC_WORKER_SCRIPT).AddArgument($script:ProjectRoot).AddArgument($Ctx.Shared)
        @{ PS = $ps; Handle = $ps.BeginInvoke() }
    })
}

function Stop-SyncWorkers {
    <# Let the workers finish (or, with -Abort, interrupt them) and dispose them. #>
    param($Ctx, [switch]$Abort)
    if (-not $Ctx.Workers) { return }
    if (-not $Ctx.Shared.Queue.IsAddingCompleted) { $Ctx.Shared.Queue.CompleteAdding() }
    foreach ($worker in $Ctx.Workers) {
        try {
            if ($Abort) { $worker.PS.Stop() } else { [void]$worker.PS.EndInvoke($worker.Handle) }
        } catch { }
        $worker.PS.Dispose()
    }
    $Ctx.Workers = @()
}

function Invoke-SyncPump {
    <#
    .SYNOPSIS
        The main thread's housekeeping, called between pages and while waiting:
        write the workers' log entries, record finished downloads, keep the
        shared token fresh, report progress, and notice a dead worker.
    #>
    param($Ctx)

    $entry = $null
    while ($Ctx.Shared.Logs.TryDequeue([ref]$entry)) {
        if ($script:LogFilePath) { $entry[0] | Out-File -FilePath $script:LogFilePath -Append -Encoding utf8 }
        if ($script:VerboseOutput) { Write-Host "[$($entry[1])] $($entry[2]) - $($entry[3])" }
    }
    $result = $null
    while ($Ctx.Shared.Results.TryDequeue([ref]$result)) {
        Complete-SyncDownload -Ctx $Ctx -Result $result
    }
    if (-not $Ctx.Workers) { return }

    $Ctx.Shared.Token = Get-GraphToken
    foreach ($worker in $Ctx.Workers) {
        if ($worker.Handle.IsCompleted -and -not $Ctx.Shared.Queue.IsAddingCompleted) {
            $reason = ($worker.PS.Streams.Error | Select-Object -First 1) ?? 'no error recorded'
            throw "A download worker stopped unexpectedly: $reason"
        }
    }
    $sinceLast = ((Get-Date) - $Ctx.LastProgress).TotalSeconds
    if ($sinceLast -ge $script:PROGRESS_SECONDS) {
        $stats   = $Ctx.Stats
        $elapsed = [math]::Max(1, ((Get-Date) - $Ctx.Started).TotalSeconds)
        # "now" is the rate since the previous progress line, from completed files.
        $message = ('{0:N0} downloaded ({1:N2} GB; {2:N1} MB/s now, {3:N1} average), {4:N0} unchanged, {5:N0} failed, {6:N0} in progress, {7:N0} MB memory' -f
            $stats.Downloaded, ($stats.Bytes / 1GB), (($stats.Bytes - $Ctx.LastBytes) / 1MB / $sinceLast), ($stats.Bytes / 1MB / $elapsed),
            ($stats.Skipped + $stats.Adopted), $stats.Failed.Count, $Ctx.InFlight.Count,
            ([System.Diagnostics.Process]::GetCurrentProcess().WorkingSet64 / 1MB))
        $Ctx.LastProgress = Get-Date
        $Ctx.LastBytes    = $stats.Bytes
        # Force the index to disk, so a power cut loses at most a minute of records.
        if ($Ctx.Index.Writer) { $Ctx.Index.Writer.BaseStream.Flush($true) }
        Write-LogJsonl -Level 'INFO' -Event 'progress' -DriveId $Ctx.DriveId -Message $message
        Write-Host "  [$((Get-Date).ToString('HH:mm:ss'))] $message" -ForegroundColor DarkGray
    }
}

function Wait-SyncIdle {
    <# Block until every queued download has finished and been recorded. #>
    param($Ctx)
    while ($Ctx.InFlight.Count -gt 0) {
        Invoke-SyncPump -Ctx $Ctx
        if ($Ctx.InFlight.Count -gt 0) { Start-Sleep -Milliseconds 100 }
    }
    Invoke-SyncPump -Ctx $Ctx
}

function Complete-SyncDownload {
    <# Record the outcome of one download task (main thread only). #>
    param($Ctx, [hashtable]$Result)

    $task = $Result.Task
    [void]$Ctx.InFlight.Remove($task.Id)

    if ($Result.Ok) {
        Add-IndexRecord -Index $Ctx.Index -Record ([ordered]@{
            id = $task.Id; parent = $task.ParentId; name = $task.Name; eTag = $task.ETag
            size = $Result.Size; sha256 = $Result.Sha256; modified = $task.ModifiedText
        })
        $Ctx.Stats.Downloaded++
        $Ctx.Stats.Bytes += $Result.Size
        if ($Result['Archived']) { $Ctx.Stats.Archived++ }
        $what = if ($Result['Unchanged']) { 'Downloaded again, content unchanged' } else { 'Downloaded' }
        Write-LogJsonl -Level 'INFO' -Event 'file_downloaded' -DriveId $Ctx.DriveId -ItemId $task.Id `
            -Message "${what}: $($task.RelPath) ($($Result.Size) bytes)"
        if ($task.Size -ge 0 -and $Result.Size -ne $task.Size) {
            # Normal for Office documents: SharePoint writes library properties into
            # the file on download.  The response was complete, so the file is kept.
            Write-LogJsonl -Level 'DEBUG' -Event 'size_differs' -DriveId $Ctx.DriveId -ItemId $task.Id `
                -Message "$($task.RelPath): listed $($task.Size) bytes, received $($Result.Size)"
        }
        return
    }

    if ($Result['DiskFull']) {
        $Ctx.Fatal = $Result.Error
        return
    }
    if ($Result.StatusCode -eq 404) {
        # Deleted on SharePoint after it was listed; the next delta reports the deletion.
        $Ctx.Stats.Gone++
        Write-LogJsonl -Level 'WARN' -Event 'file_gone' -DriveId $Ctx.DriveId -ItemId $task.Id `
            -Message "Skipped (deleted on SharePoint): $($task.RelPath)"
        return
    }
    Add-SyncFailure -Ctx $Ctx -Id $task.Id -Name $task.RelPath -ErrorMessage $Result.Error
}

function Add-SyncFailure {
    <# Record that an item could not be backed up; it is retried at the start of every run until it succeeds. #>
    param($Ctx, [string]$Id, [string]$Name, [string]$ErrorMessage)

    $previous = $null
    [void]$Ctx.Index.Failed.TryGetValue($Id, [ref]$previous)
    $count = if ($previous) { $previous.Runs + 1 } else { 1 }
    $since = if ($previous) { $previous.Since } else { (Get-Date).ToUniversalTime().ToString('o') }
    Add-IndexRecord -Index $Ctx.Index -Record ([ordered]@{
        id = $Id; failed = $count; error = $ErrorMessage; since = $since; name = $Name
    })
    $Ctx.Stats.Failed.Add([ordered]@{ relPath = $Name; error = $ErrorMessage; runs = $count })
    Write-LogJsonl -Level 'ERROR' -Event 'file_download_fail' -DriveId $Ctx.DriveId -ItemId $Id `
        -Message "Failed: $Name — $ErrorMessage"
}

# ─────────────────────────────────────────────────────────────────────────────
# Applying changes from the delta feed (main thread only)
# ─────────────────────────────────────────────────────────────────────────────
function Resolve-SyncFolderPath {
    <#
    .SYNOPSIS
        Relative path of a folder, looking up any ancestors that delta has not
        sent (it is not guaranteed to send parents first).  $null if it
        cannot be resolved.
    #>
    param($Ctx, [string]$FolderId)

    $path = Get-IndexFolderPath -Index $Ctx.Index -FolderId $FolderId
    $id   = $FolderId
    for ($depth = 0; $null -eq $path -and $id -and $depth -lt 250; $depth++) {
        # Walk up to the first ancestor we do not know, fetch it, and try again.
        $folder = $null
        while ($Ctx.Index.Folders.TryGetValue($id, [ref]$folder)) { $id = $folder[0] }
        try {
            $item = Invoke-GraphRequest -DriveId $Ctx.DriveId -ItemId $id `
                -Uri "$($script:GRAPH_BASE)/drives/$($Ctx.DriveId)/items/${id}?`$select=id,name,folder,root,parentReference"
        } catch {
            return $null
        }
        Set-SyncFolder -Ctx $Ctx -Item $item
        if ($id -ne $Ctx.Index.RootId -and -not $Ctx.Index.Folders.ContainsKey($id)) { return $null }
        $path = Get-IndexFolderPath -Index $Ctx.Index -FolderId $FolderId
        $id   = $FolderId
    }
    return $path
}

function Set-SyncFolder {
    <#
    .SYNOPSIS
        Record a folder from the delta feed.  If a known folder has a new name
        or parent, the local directory is moved to match; if that fails, the
        folder keeps its old location, on disk and in the index.
    #>
    param($Ctx, $Item)

    $index = $Ctx.Index
    $id    = Get-SafeProp $Item 'id'
    if (Test-SafeProp $Item 'root') {
        if ($index.RootId -ne $id) { Add-IndexRecord -Index $index -Record ([ordered]@{ id = $id; folder = $true; root = $true }) }
        return
    }
    $name     = Get-SafeProp $Item 'name'
    $parentId = Get-SafeProp (Get-SafeProp $Item 'parentReference') 'id'
    if (-not $name -or -not $parentId) { return }

    $existing = $null
    if (-not $index.Folders.TryGetValue($id, [ref]$existing)) {
        Add-IndexRecord -Index $index -Record ([ordered]@{ id = $id; folder = $true; parent = $parentId; name = $name })
        return
    }
    if ($existing[0] -eq $parentId -and $existing[1] -ceq $name) { return }

    # Renamed or moved.  Downloads in flight were given paths under the old
    # location, so let them land before the directory moves.
    Wait-SyncIdle -Ctx $Ctx
    $record     = [ordered]@{ id = $id; folder = $true; parent = $parentId; name = $name }
    $parentPath = Resolve-SyncFolderPath -Ctx $Ctx -FolderId $parentId   # may move an ancestor, so before $oldPath
    $oldPath    = Get-IndexFolderPath -Index $index -FolderId $id
    $newPath    = if ($null -ne $parentPath) { [System.IO.Path]::Combine($parentPath, (ConvertTo-SafeSegment $name)) }
    if ($null -eq $oldPath -or $null -eq $newPath -or $oldPath -eq $newPath -or $Ctx.DryRun) {
        Add-IndexRecord -Index $index -Record $record
        return
    }

    # The index learns the new location only once the directory is there.  If
    # it cannot be moved (another program has something in it open), the
    # folder stays where it is and the run counts as incomplete, so the next
    # run is sent this change again.
    try {
        Move-SyncDirectory -Ctx $Ctx -From (Join-Path $Ctx.FilesRoot $oldPath) -To (Join-Path $Ctx.FilesRoot $newPath)
    } catch [System.IO.IOException], [System.UnauthorizedAccessException] {
        $Ctx.Stats.FoldersStuck.Add("$oldPath -> $newPath")
        Write-LogJsonl -Level 'ERROR' -Event 'folder_move_fail' -DriveId $Ctx.DriveId -ItemId $id `
            -Message "Could not move folder: $oldPath -> $newPath — $($_.Exception.GetBaseException().Message)"
        return
    }
    Add-IndexRecord -Index $index -Record $record
    $Ctx.Stats.FoldersMoved++
    Write-LogJsonl -Level 'INFO' -Event 'folder_moved' -DriveId $Ctx.DriveId -ItemId $id -Message "Folder moved: $oldPath -> $newPath"
}

function Move-SyncDirectory {
    <#
    .SYNOPSIS
        Move a local directory to follow a folder rename / move.  If the
        destination already exists the two are merged; where both have a
        file, the one being moved in is the older and goes to the archive.
    #>
    param($Ctx, [string]$From, [string]$To)

    if (-not [System.IO.Directory]::Exists($From)) { return }
    if ($IsWindows -and $From -ieq $To) { return }   # case-only rename; same directory on NTFS
    if (-not [System.IO.Directory]::Exists($To)) {
        [void][System.IO.Directory]::CreateDirectory((Split-Path $To -Parent))
        [System.IO.Directory]::Move($From, $To)
        return
    }
    foreach ($file in [System.IO.Directory]::GetFiles($From, '*', 'AllDirectories')) {
        $target = Join-Path $To ([System.IO.Path]::GetRelativePath($From, $file))
        if ([System.IO.File]::Exists($target)) {
            [void](Move-ToArchive -Path $file -FilesRoot $Ctx.FilesRoot -ArchiveRoot $Ctx.ArchiveRoot)
        } else {
            [void][System.IO.Directory]::CreateDirectory((Split-Path $target -Parent))
            [System.IO.File]::Move($file, $target)
        }
    }
    [System.IO.Directory]::Delete($From, $true)   # only empty directories are left
}

function Remove-SyncItem {
    <#
    .SYNOPSIS
        An item has gone from SharePoint: move the local copy (a file, or a
        whole folder with everything in it) to the archive and drop it from
        the index.  Ids the index does not know are ignored.
    #>
    param($Ctx, [string]$Id)

    $index = $Ctx.Index
    $now   = (Get-Date).ToUniversalTime().ToString('o')
    $file  = $null

    if ($index.Files.TryGetValue($Id, [ref]$file)) {
        while ($Ctx.InFlight.Contains($Id)) { Invoke-SyncPump -Ctx $Ctx; Start-Sleep -Milliseconds 100 }
        $relPath = Get-IndexFilePath -Index $index -Record $file
        if ($Ctx.DryRun) { $Ctx.Stats.Removed++; return }
        if ($null -ne $relPath) {
            $path = Join-Path $Ctx.FilesRoot $relPath
            if ([System.IO.File]::Exists($path)) {
                [void](Move-ToArchive -Path $path -FilesRoot $Ctx.FilesRoot -ArchiveRoot $Ctx.ArchiveRoot)
            }
        }
        Add-IndexRecord -Index $index -Record ([ordered]@{ id = $Id; removed = $now })
        $Ctx.Stats.Removed++
        Write-LogJsonl -Level 'INFO' -Event 'file_removed' -DriveId $Ctx.DriveId -ItemId $Id `
            -Message "Archived (deleted on SharePoint): $relPath"
        return
    }

    if ($index.Failed.ContainsKey($Id)) {
        if (-not $Ctx.DryRun) { Add-IndexRecord -Index $index -Record ([ordered]@{ id = $Id; removed = $now }) }
        return
    }
    if (-not $index.Folders.ContainsKey($Id) -or $Ctx.DryRun) { return }

    # A folder: everything beneath it goes too.
    Wait-SyncIdle -Ctx $Ctx
    $relPath = Get-IndexFolderPath -Index $index -FolderId $Id
    $doomed  = [System.Collections.Generic.HashSet[string]]::new([string[]]@($Id))
    do {
        $before = $doomed.Count
        foreach ($pair in $index.Folders.GetEnumerator()) {
            if ($doomed.Contains($pair.Value[0])) { [void]$doomed.Add($pair.Key) }
        }
    } while ($doomed.Count -gt $before)
    $files = @(foreach ($pair in $index.Files.GetEnumerator()) {
        if ($doomed.Contains($pair.Value[$script:F_PARENT])) { $pair.Key }
    })

    if ($null -ne $relPath) {
        $path = Join-Path $Ctx.FilesRoot $relPath
        if ([System.IO.Directory]::Exists($path)) {
            [void](Move-ToArchive -Path $path -FilesRoot $Ctx.FilesRoot -ArchiveRoot $Ctx.ArchiveRoot)
        }
    }
    foreach ($goneId in @($files) + @($doomed)) {
        Add-IndexRecord -Index $index -Record ([ordered]@{ id = $goneId; removed = $now })
    }
    $Ctx.Stats.Removed += $files.Count
    Write-LogJsonl -Level 'INFO' -Event 'folder_removed' -DriveId $Ctx.DriveId -ItemId $Id `
        -Message "Archived folder (deleted on SharePoint): $relPath ($($files.Count) file(s))"
}

function Add-SyncFile {
    <#
    .SYNOPSIS
        Decide what to do with one file from the delta feed: nothing (already
        have this version), adopt a matching local file, or queue a download.
    .PARAMETER Retry
        The item comes from the pending-failure list: download it even if it
        looks unchanged.
    #>
    param($Ctx, $Item, [switch]$Retry)

    $index = $Ctx.Index
    $id    = Get-SafeProp $Item 'id'
    if (-not $Retry -and $Ctx.Retried.Contains($id)) { return }
    # Delta can list an item twice; never run two downloads for one id.
    while ($Ctx.InFlight.Contains($id)) { Invoke-SyncPump -Ctx $Ctx; Start-Sleep -Milliseconds 100 }

    $name     = Get-SafeProp $Item 'name'
    $eTag     = Get-SafeProp $Item 'eTag'
    $parentId = Get-SafeProp (Get-SafeProp $Item 'parentReference') 'id'
    $size     = Get-SafeProp $Item 'size'
    $size     = if ($null -eq $size) { -1L } else { [long]$size }
    $modified = Get-SafeProp $Item 'lastModifiedDateTime'
    if ($modified -is [string]) {
        $modified = [datetime]::Parse($modified, [cultureinfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]'AssumeUniversal, AdjustToUniversal')
    } elseif ($modified -is [datetime]) {
        $modified = $modified.ToUniversalTime()
    }

    $existing = $null
    if ($index.Files.TryGetValue($id, [ref]$existing)) { $existing[$script:F_SEEN] = $index.SeenMarker }
    $sameVersion = $existing -and $existing[$script:F_ETAG] -eq $eTag
    if ($sameVersion -and -not $Ctx.Force -and -not $Retry) {
        $Ctx.Stats.Skipped++
        return
    }
    if ($Ctx.Since -and $modified -and $modified -lt $Ctx.Since) { return }

    $folderPath = if ($parentId) { Resolve-SyncFolderPath -Ctx $Ctx -FolderId $parentId } else { $null }
    if ($null -eq $folderPath) {
        if (-not $Ctx.DryRun) {
            Add-SyncFailure -Ctx $Ctx -Id $id -Name $name -ErrorMessage 'Could not work out which folder this file is in'
        }
        return
    }
    $relPath = [System.IO.Path]::Combine($folderPath, (ConvertTo-SafeSegment $name))
    $dest    = Join-Path $Ctx.FilesRoot $relPath

    # A file that is already there and matches is recorded without downloading:
    # either it was backed up by the previous version of this tool (same eTag
    # in its state), or the index was lost and size + modified time agree.
    # Never for a retry: verify --repair queues files that look right but are not.
    if (-not $existing -and -not $Retry -and -not $Ctx.Force -and [System.IO.File]::Exists($dest)) {
        $legacy = $eTag -and $Ctx.LegacyEtags[$id] -eq $eTag
        $info   = [System.IO.FileInfo]::new($dest)
        $same   = $modified -and $info.Length -eq $size -and [math]::Abs(($info.LastWriteTimeUtc - $modified).TotalSeconds) -le 2
        if ($legacy -or $same) {
            if ($Ctx.DryRun) { $Ctx.Stats.Adopted++; return }
            if ($legacy -and $modified) { [System.IO.File]::SetLastWriteTimeUtc($dest, $modified) }
            Add-IndexRecord -Index $index -Record ([ordered]@{
                id = $id; parent = $parentId; name = $name; eTag = $eTag
                size = $info.Length; sha256 = $Ctx.LegacyHashes[$id]; modified = $modified ? $modified.ToString('o') : $null
            })
            $Ctx.Stats.Adopted++
            return
        }
    }

    if ($Ctx.DryRun) {
        $Ctx.Stats.WouldDownload++
        $Ctx.Stats.WouldBytes += [math]::Max(0, $size)
        return
    }

    $oldRel = if ($existing) { Get-IndexFilePath -Index $index -Record $existing } else { $null }
    $task = @{
        Id           = $id
        Uri          = "$($script:GRAPH_BASE)/drives/$($Ctx.DriveId)/items/$id/content"
        Partial      = Join-Path $Ctx.PartialRoot $id
        Dest         = $dest
        OldPath      = if ($null -ne $oldRel) { Join-Path $Ctx.FilesRoot $oldRel } else { '' }
        Archive      = -not $sameVersion     # a re-download of the same version replaces it outright
        FilesRoot    = $Ctx.FilesRoot
        ArchiveRoot  = $Ctx.ArchiveRoot
        Modified     = $modified
        ModifiedText = $modified ? $modified.ToString('o') : $null
        ParentId     = $parentId
        Name         = $name
        ETag         = $eTag
        Size         = $size
        RelPath      = $relPath
    }
    [void]$Ctx.InFlight.Add($id)
    while (-not $Ctx.Shared.Queue.TryAdd($task, 200)) { Invoke-SyncPump -Ctx $Ctx }
}

function Move-OrphansToArchive {
    <# Archive every file under files/ that the index does not account for. #>
    param($Ctx)

    $known = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($record in $Ctx.Index.Files.Values) {
        $relPath = Get-IndexFilePath -Index $Ctx.Index -Record $record
        if ($null -ne $relPath) { [void]$known.Add($relPath) }
    }
    $orphans = 0
    foreach ($file in [System.IO.Directory]::GetFiles($Ctx.FilesRoot, '*', 'AllDirectories')) {
        if ($known.Contains([System.IO.Path]::GetRelativePath($Ctx.FilesRoot, $file))) { continue }
        [void](Move-ToArchive -Path $file -FilesRoot $Ctx.FilesRoot -ArchiveRoot $Ctx.ArchiveRoot)
        $orphans++
    }
    if ($orphans -gt 0) {
        $Ctx.Stats.Removed += $orphans
        Write-LogJsonl -Level 'INFO' -Event 'orphans_archived' -DriveId $Ctx.DriveId `
            -Message "Archived $orphans local file(s) that are no longer on SharePoint"
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# Entry point
# ─────────────────────────────────────────────────────────────────────────────
function Sync-Library {
    <#
    .SYNOPSIS
        Bring <OutDir>/files in line with a SharePoint drive.
    .DESCRIPTION
        1. Retries items that failed in earlier runs.
        2. Walks the delta feed from $DeltaLink (or the whole drive if empty),
           downloading new and changed files with $Concurrency workers and
           archiving what they replace, and what has been deleted.
        3. After a complete walk of the whole drive, archives anything indexed
           that SharePoint no longer has.
        Safe to interrupt at any point; the next run picks up from the index.
    .PARAMETER LegacyEtags
        id -> eTag from the pre-index state file, so files downloaded by the
        previous version of this tool are adopted, not downloaded again.
    .PARAMETER LegacyHashes
        id -> SHA-256 from the old manifest, carried over for adopted files.
    .OUTPUTS
        Hashtable: Complete ($false if enumeration stopped early or a folder
        could not be moved — the caller must then keep its old delta link),
        DeltaLink, Stats, TotalFiles, and
        Pending (id -> Runs, Error, Since, Name) for files still failing.
    #>
    param(
        [Parameter(Mandatory)][string]$DriveId,
        [Parameter(Mandatory)][string]$OutDir,
        [string]$DeltaLink = '',
        [int]$Concurrency = 4,
        [System.Collections.IDictionary]$LegacyEtags = @{},
        [System.Collections.IDictionary]$LegacyHashes = @{},
        [datetime]$Since = [datetime]::MinValue,
        [switch]$Force,
        [switch]$DryRun
    )

    $ctx = @{
        DriveId      = $DriveId
        FilesRoot    = Join-Path $OutDir 'files'
        ArchiveRoot  = Join-Path $OutDir 'archive' $script:RunTimestamp
        PartialRoot  = Join-Path $OutDir '.partial'
        Index        = Open-LibraryIndex -OutDir $OutDir
        LegacyEtags  = $LegacyEtags
        LegacyHashes = $LegacyHashes
        Since        = if ($Since -gt [datetime]::MinValue) { $Since.ToUniversalTime() } else { $null }
        Force        = [bool]$Force
        DryRun       = [bool]$DryRun
        InFlight     = [System.Collections.Generic.HashSet[string]]::new()
        Retried      = [System.Collections.Generic.HashSet[string]]::new()
        Workers      = @()
        Fatal        = $null
        Started      = Get-Date
        LastProgress = Get-Date
        LastBytes    = [long]0
        Stats        = @{
            Downloaded = 0; Bytes = [long]0; Skipped = 0; Adopted = 0; Archived = 0; Removed = 0; Gone = 0
            FoldersMoved = 0; WouldDownload = 0; WouldBytes = [long]0
            Failed = [System.Collections.Generic.List[object]]::new()
            FoldersStuck = [System.Collections.Generic.List[string]]::new()   # "old -> new" of each folder that could not be moved
        }
        Shared       = [hashtable]::Synchronized(@{
            Queue    = [System.Collections.Concurrent.BlockingCollection[hashtable]]::new(256)
            Results  = [System.Collections.Concurrent.ConcurrentQueue[hashtable]]::new()
            Logs     = [System.Collections.Concurrent.ConcurrentQueue[object[]]]::new()
            Throttle = $script:Throttle
            Token    = ''
        })
    }
    $index            = $ctx.Index
    $index.ReadOnly   = [bool]$DryRun
    $index.SeenMarker = [object]::new()
    $hadIndex    = ($index.Files.Count + $index.Failed.Count) -gt 0
    $initialUri  = "$($script:GRAPH_BASE)/drives/$DriveId/root/delta?`$select=$($script:DELTA_SELECT)&`$top=500"
    $fullScan    = -not $DeltaLink
    $complete    = $true
    $newDelta    = ''
    $finished    = $false

    try {
        if (-not $DryRun) {
            if ([System.IO.Directory]::Exists($ctx.PartialRoot)) { Remove-Item -LiteralPath $ctx.PartialRoot -Recurse -Force }
            [void][System.IO.Directory]::CreateDirectory($ctx.FilesRoot)
            Start-SyncWorkers -Ctx $ctx -Count ([math]::Min(16, [math]::Max(1, $Concurrency)))
        }

        # 1) Files that failed in earlier runs.  Delta will not list them again
        #    unless they change, so fetch each one's current state directly.
        foreach ($id in @($index.Failed.Keys)) {
            [void]$ctx.Retried.Add($id)
            try {
                $item = Invoke-GraphRequest -DriveId $DriveId -ItemId $id `
                    -Uri "$($script:GRAPH_BASE)/drives/$DriveId/items/${id}?`$select=$($script:DELTA_SELECT)"
            } catch {
                if ((Get-HttpStatusCode $_) -eq 404) { Remove-SyncItem -Ctx $ctx -Id $id }
                elseif (-not $DryRun) {
                    Add-SyncFailure -Ctx $ctx -Id $id -Name $index.Failed[$id].Name -ErrorMessage (Get-ConciseErrorMessage $_.Exception.Message)
                }
                continue
            }
            if (Test-SafeProp $item 'file') { Add-SyncFile -Ctx $ctx -Item $item -Retry }
        }

        # 2) The delta feed.
        $uri = if ($fullScan) { $initialUri } else { $DeltaLink }
        Write-LogJsonl -Level 'INFO' -Event 'enumerate_start' -DriveId $DriveId `
            -Message "Enumerating files$(if ($fullScan) { ' (full scan)' } else { ' (incremental delta)' })"
        $enumerated = 0
        while ($uri -and -not $ctx.Fatal) {
            try {
                $page = Invoke-GraphRequest -Uri $uri -DriveId $DriveId
            } catch {
                if ((Get-HttpStatusCode $_) -eq 410 -and -not $fullScan) {
                    # The saved delta position has expired; start again from the top.
                    Write-LogJsonl -Level 'WARN' -Event 'delta_resync' -DriveId $DriveId -Message 'Delta link expired; doing a full scan'
                    $fullScan = $true
                    $uri      = $initialUri
                    continue
                }
                $complete = $false
                Write-LogJsonl -Level 'ERROR' -Event 'drive_enumerate_fail' -DriveId $DriveId `
                    -Message "Enumeration stopped after $enumerated items: $(Get-ConciseErrorMessage $_.Exception.Message)"
                break
            }

            $items = @(if (Test-SafeProp $page 'value') { $page.value })
            $enumerated += $items.Count
            # Folders first, so files on the same page resolve against current folder names.
            foreach ($item in $items) {
                if ((Test-SafeProp $item 'folder') -and -not (Test-SafeProp $item 'deleted')) { Set-SyncFolder -Ctx $ctx -Item $item }
            }
            foreach ($item in $items) {
                if (Test-SafeProp $item 'deleted')  { Remove-SyncItem -Ctx $ctx -Id (Get-SafeProp $item 'id') }
                elseif (Test-SafeProp $item 'file') { Add-SyncFile -Ctx $ctx -Item $item }
            }

            $uri = Get-SafeProp $page '@odata.nextLink'
            if (Test-SafeProp $page '@odata.deltaLink') { $newDelta = Get-SafeProp $page '@odata.deltaLink' }
            Invoke-SyncPump -Ctx $ctx
        }
        if ($ctx.Fatal -or $ctx.Stats.FoldersStuck.Count -gt 0) { $complete = $false }
        Wait-SyncIdle -Ctx $ctx

        # 3) A full scan lists everything that exists, so whatever the index
        #    holds that was not listed has been deleted on SharePoint.
        if ($fullScan -and $complete -and $hadIndex) {
            $missing = @(foreach ($pair in $index.Files.GetEnumerator()) {
                if (-not [object]::ReferenceEquals($pair.Value[$script:F_SEEN], $index.SeenMarker)) { $pair.Key }
            })
            foreach ($id in $missing) { Remove-SyncItem -Ctx $ctx -Id $id }
        }
        # Taking over from the previous version of this tool, which never removed
        # anything: local files SharePoint no longer has are archived as well.
        if ($fullScan -and $complete -and $LegacyEtags.Count -gt 0 -and -not $DryRun) {
            Move-OrphansToArchive -Ctx $ctx
        }

        Write-LogJsonl -Level 'INFO' -Event 'enumerate_complete' -DriveId $DriveId `
            -Message "Enumeration $(if ($complete) { 'complete' } else { 'INCOMPLETE' }): $enumerated items listed"
        $finished = $true
    } finally {
        Stop-SyncWorkers -Ctx $ctx -Abort:(-not $finished)
        # Record whatever the workers completed, even when the run is being cut short.
        try { Invoke-SyncPump -Ctx $ctx } catch { }
        Close-LibraryIndex -Index $index -Compact:($finished -and -not $DryRun)
    }

    if ($ctx.Fatal) { throw $ctx.Fatal }
    return @{
        Complete   = $complete
        DeltaLink  = $newDelta
        Stats      = $ctx.Stats
        TotalFiles = $index.Files.Count
        Pending    = $index.Failed
    }
}
