#!/usr/bin/env pwsh
# Tests for the library backup (lib/backup-library.ps1 and lib/LibrarySync.ps1),
# run end-to-end against the fake Graph server in FakeGraph.ps1 — real
# downloads, real worker runspaces, real files in a temp directory.
#
#   pwsh tests/Test-LibrarySync.ps1

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Dot-sourcing loads the tool's functions without running a command.
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'lib' 'backup-library.ps1')
. (Join-Path $PSScriptRoot 'FakeGraph.ps1')
. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

function Get-GraphToken { 'test-token' }   # replaces the real one: no Entra in tests

# Retry back-offs in this (main) runspace are cut short; workers sleep for real.
function Start-Sleep {
    param([double]$Seconds = 0, [int]$Milliseconds = 0)
    [System.Threading.Thread]::Sleep([int][math]::Min(50, $Seconds * 1000 + $Milliseconds))
}

$script:TempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "spbackup-tests-$PID"
$script:RunClock = [datetime]::UtcNow.AddDays(-1)   # recent, so retention does not prune the test archives

function New-TestLibrary {
    <# A fresh fake drive and an empty output directory. #>
    $world = New-FakeGraph
    $script:GRAPH_BASE = "$($world.BaseUrl)/v1.0"
    $script:Throttle.PauseUntil = [datetime]::MinValue
    $out = Join-Path $script:TempRoot ([guid]::NewGuid().ToString('N').Substring(0, 8))
    [void](New-Item -ItemType Directory -Path $out -Force)
    return @{ World = $world; Out = $out; Run = '' }
}

function Invoke-Sync {
    <# One backup run; each gets its own run timestamp (and so its own archive folder, named in $T.Run). #>
    param($T, [string]$DeltaLink = '', [hashtable]$Extra = @{})
    $script:RunClock     = $script:RunClock.AddMinutes(1)
    $script:RunTimestamp = $script:RunClock.ToString('yyyyMMddTHHmmssZ')
    $T.Run = $script:RunTimestamp
    $result = Sync-Library -DriveId 'D' -OutDir $T.Out -DeltaLink $DeltaLink -Concurrency 4 @Extra
    if ($T.World.ServerErrors.Count) { throw "Fake server error: $($T.World.ServerErrors[0])" }
    return $result
}

function Get-DownloadCount { param($T) @($T.World.Requests | Where-Object { $_ -match '/content$' }).Count }
function Get-BackedUp      { param($T, [string]$RelPath) Get-Content -Raw -LiteralPath (Join-Path $T.Out 'files' $RelPath) }
function Get-Archived      { param($T, [string]$RelPath) Get-Content -Raw -LiteralPath (Join-Path $T.Out 'archive' $T.Run $RelPath) }
function Test-BackedUp     { param($T, [string]$RelPath) Test-Path -LiteralPath (Join-Path $T.Out 'files' $RelPath) }

# ─────────────────────────────────────────────────────────────────────────────

Test 'first run downloads everything into SharePoint''s folder structure, in parallel' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Board Papers' -Folder
    Set-FakeItem $w F2 'May 2026' -ParentId F1 -Folder
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -ParentId F1 -Content 'bravo'
    Set-FakeItem $w C 'c: draft?.txt' -ParentId F2 -Content 'charlie'
    foreach ($n in 1..5) { Set-FakeItem $w "X$n" "x$n.bin" -ParentId F2 -Content ("x" * (1000 * $n)) }
    $w.ContentDelayMs = 300

    $r = Invoke-Sync $t

    Assert-True $r.Complete 'run is complete'
    Assert-True $r.DeltaLink 'a delta link is returned'
    Assert-Equal 8 $r.Stats.Downloaded 'files downloaded'
    Assert-Equal 'alpha'   (Get-BackedUp $t 'a.txt')
    Assert-Equal 'bravo'   (Get-BackedUp $t 'Board Papers/b.txt')
    Assert-Equal 'charlie' (Get-BackedUp $t 'Board Papers/May 2026/c_ draft_.txt') 'unsafe characters are replaced'
    Assert-True ($w.MaxInFlight -ge 2) "downloads overlap (max in flight was $($w.MaxInFlight))"
    Assert-Equal '2026-02-01T10:00:00Z' ([System.IO.File]::GetLastWriteTimeUtc((Join-Path $t.Out 'files' 'a.txt')).ToString('yyyy-MM-ddTHH:mm:ssZ')) 'modified time'

    $index = Open-LibraryIndex -OutDir $t.Out -WithHashes
    Assert-Equal (Get-FileHash -LiteralPath (Join-Path $t.Out 'files' 'a.txt') -Algorithm SHA256).Hash.ToLowerInvariant() `
        $index.Files['A'][$script:F_SHA256] 'hash computed during download'
    Assert-True (-not (Test-Path (Join-Path $t.Out '.partial' '*'))) 'no partial files left behind'
    Stop-FakeGraph $w
}

Test 'an interrupted run resumes without downloading anything twice' {
    $t = New-TestLibrary
    $w = $t.World
    $w.PageSize = 2
    foreach ($n in 1..6) { Set-FakeItem $w "N$n" "n$n.txt" -Content "file $n" }
    $w.FailDeltaOnRequest = 3     # the listing dies on its third page

    $first = Invoke-Sync $t
    Assert-True (-not $first.Complete) 'first run reports itself incomplete'
    Assert-Equal 3 $first.Stats.Downloaded 'files from the pages that were listed'

    # A crash can also leave a half-written last line in the index.
    Add-Content -LiteralPath (Join-Path $t.Out 'index.jsonl') -Value '{"id":"N6","parent":"RO' -NoNewline

    $second = Invoke-Sync $t
    Assert-True $second.Complete 'second run completes'
    Assert-Equal 3 $second.Stats.Downloaded 'only the remaining files'
    Assert-Equal 6 (Get-DownloadCount $t) 'total downloads across both runs'
    Assert-Equal 'file 6' (Get-BackedUp $t 'n6.txt')
    Stop-FakeGraph $w
}

Test 'changed and deleted files go to the archive; unchanged files are left alone' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha v1'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    Set-FakeItem $w C 'c.txt' -Content 'charlie'
    $first = Invoke-Sync $t

    Set-FakeItem $w A 'a.txt' -Content 'alpha v2'
    Remove-FakeItem $w B
    Set-FakeItem $w D 'd.txt' -Content 'delta'
    $second = Invoke-Sync $t -DeltaLink $first.DeltaLink

    Assert-Equal 2 $second.Stats.Downloaded 'changed + new'
    Assert-Equal 5 (Get-DownloadCount $t) 'c.txt was not downloaded again'
    Assert-Equal 'alpha v2' (Get-BackedUp $t 'a.txt')
    Assert-Equal 'alpha v1' (Get-Archived $t 'a.txt') 'previous version archived'
    Assert-True (-not (Test-BackedUp $t 'b.txt')) 'deleted file is no longer in files/'
    Assert-Equal 'bravo' (Get-Archived $t 'b.txt') 'deleted file archived'
    Assert-Equal 'delta' (Get-BackedUp $t 'd.txt')
    Assert-Equal 3 $second.TotalFiles 'files in the index'
    Stop-FakeGraph $w
}

Test 'a file SharePoint gives a new eTag without changing it is downloaded again but not archived' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.docx' -Content 'alpha'
    Set-FakeItem $w B 'b.docx' -Content 'bravo'
    $first = Invoke-Sync $t

    Set-FakeItem $w A 'a.docx' -Content 'alpha'   # new eTag, same bytes
    Set-FakeItem $w B 'b.docx' -Content 'brave'   # a real edit of the same size
    $second = Invoke-Sync $t -DeltaLink $first.DeltaLink
    Assert-Equal 2 $second.Stats.Downloaded 'both are downloaded: only the content can tell them apart'
    Assert-Equal 1 $second.Stats.Archived 'only the real edit leaves a previous version'
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $t.Out 'archive' $t.Run 'a.docx'))) 'the identical copy is not archived'
    Assert-Equal 'bravo' (Get-Archived $t 'b.docx')
    Assert-Equal 'alpha' (Get-BackedUp $t 'a.docx')
    Assert-Equal 'brave' (Get-BackedUp $t 'b.docx')

    $third = Invoke-Sync $t -DeltaLink $second.DeltaLink
    Assert-Equal 0 $third.Stats.Downloaded 'the new eTag was recorded'
    Stop-FakeGraph $w
}

Test 'a file that fails is retried on later runs, though delta no longer lists it' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    $w.Fail['B'] = @{ Status = 403; Times = -1 }

    $first = Invoke-Sync $t
    Assert-True $first.Complete 'the listing itself completed'
    Assert-Equal 1 $first.Pending['B'].Runs 'b.txt is pending after run 1'

    $second = Invoke-Sync $t -DeltaLink $first.DeltaLink
    Assert-Equal 2 $second.Pending['B'].Runs 'still failing: counted again'

    $w.Fail.Remove('B')
    $third = Invoke-Sync $t -DeltaLink $second.DeltaLink
    Assert-Equal 0 $third.Pending.Count 'nothing pending after it succeeds'
    Assert-Equal 'bravo' (Get-BackedUp $t 'b.txt')
    Stop-FakeGraph $w
}

Test 'renaming a folder on SharePoint moves the local folder; later changes land in it' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Old name' -Folder
    Set-FakeItem $w A 'a.txt' -ParentId F1 -Content 'alpha v1'
    $first = Invoke-Sync $t

    Set-FakeItem $w F1 'New name' -Folder       # delta reports only the folder, not a.txt
    $second = Invoke-Sync $t -DeltaLink $first.DeltaLink
    Assert-Equal 1 (Get-DownloadCount $t) 'nothing downloaded for a rename'
    Assert-Equal 'alpha v1' (Get-BackedUp $t 'New name/a.txt')
    Assert-True (-not (Test-BackedUp $t 'Old name')) 'old folder is gone'

    Set-FakeItem $w A 'a.txt' -ParentId F1 -Content 'alpha v2'
    $null = Invoke-Sync $t -DeltaLink $second.DeltaLink
    Assert-Equal 'alpha v2' (Get-BackedUp $t 'New name/a.txt')
    Assert-Equal 'alpha v1' (Get-Archived $t 'New name/a.txt')
    Stop-FakeGraph $w
}

Test 'a file whose folder delta never sent is still placed correctly' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Unlisted' -Folder
    Set-FakeItem $w A 'a.txt' -ParentId F1 -Content 'alpha'
    [void]$w.HideFromDelta.Add('F1')

    $null = Invoke-Sync $t
    Assert-Equal 'alpha' (Get-BackedUp $t 'Unlisted/a.txt')
    Stop-FakeGraph $w
}

Test 'deleting a folder archives it with everything inside' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Project' -Folder
    Set-FakeItem $w F2 'Sub' -ParentId F1 -Folder
    Set-FakeItem $w A 'a.txt' -ParentId F1 -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -ParentId F2 -Content 'bravo'
    Set-FakeItem $w C 'keep.txt' -Content 'charlie'
    $first = Invoke-Sync $t

    Remove-FakeItem $w F1                        # only the folder is reported
    $second = Invoke-Sync $t -DeltaLink $first.DeltaLink
    Assert-True (-not (Test-BackedUp $t 'Project')) 'folder removed from files/'
    Assert-Equal 'alpha' (Get-Archived $t 'Project/a.txt')
    Assert-Equal 'bravo' (Get-Archived $t 'Project/Sub/b.txt')
    Assert-Equal 1 $second.TotalFiles 'only keep.txt remains indexed'
    Stop-FakeGraph $w
}

Test 'takes over a backup made by the previous version without downloading it again' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Docs' -Folder
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -ParentId F1 -Content 'bravo'
    $files = Join-Path $t.Out 'files'
    [void](New-Item -ItemType Directory -Path (Join-Path $files 'Docs') -Force)
    Set-Content -LiteralPath (Join-Path $files 'a.txt') -Value 'alpha' -NoNewline
    Set-Content -LiteralPath (Join-Path $files 'Docs' 'b.txt') -Value 'bravo' -NoNewline
    Set-Content -LiteralPath (Join-Path $files 'deleted-long-ago.txt') -Value 'stale' -NoNewline

    $r = Invoke-Sync $t -Extra @{
        LegacyEtags  = @{ A = '"{A},1"'; B = '"{B},1"' }
        LegacyHashes = @{ A = 'hash-from-old-manifest' }
    }
    Assert-Equal 0 (Get-DownloadCount $t) 'nothing downloaded'
    Assert-Equal 2 $r.Stats.Adopted 'both files adopted'
    Assert-Equal 'stale' (Get-Archived $t 'deleted-long-ago.txt') 'file SharePoint no longer has is archived'
    $index = Open-LibraryIndex -OutDir $t.Out -WithHashes
    Assert-Equal 'hash-from-old-manifest' $index.Files['A'][$script:F_SHA256] 'old hash carried over'
    Stop-FakeGraph $w
}

Test 'an expired delta link falls back to a full scan, which also notices deletions' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    $first = Invoke-Sync $t

    [void]$w.GoneTokens.Add(($first.DeltaLink -replace '.*token=', ''))
    Remove-FakeItem $w B
    $second = Invoke-Sync $t -DeltaLink $first.DeltaLink
    Assert-True $second.Complete 'run completes'
    Assert-True ($second.DeltaLink -and $second.DeltaLink -ne $first.DeltaLink) 'a new delta link is issued'
    Assert-Equal 2 (Get-DownloadCount $t) 'nothing downloaded again'
    Assert-Equal 'bravo' (Get-Archived $t 'b.txt') 'file missing from the full scan is archived'
    Stop-FakeGraph $w
}

Test 'if the index is lost, files already on disk are matched by size and modified time' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    $null = Invoke-Sync $t
    Remove-Item -LiteralPath (Join-Path $t.Out 'index.jsonl')

    $r = Invoke-Sync $t
    Assert-Equal 2 $r.Stats.Adopted 'files adopted'
    Assert-Equal 2 (Get-DownloadCount $t) 'nothing downloaded again'
    Stop-FakeGraph $w
}

Test 'a dry run reports what it would do and writes nothing' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Docs' -Folder
    Set-FakeItem $w A 'a.txt' -ParentId F1 -Content 'alpha'

    $r = Invoke-Sync $t -Extra @{ DryRun = $true }
    Assert-Equal 1 $r.Stats.WouldDownload 'files it would download'
    Assert-Equal 5 $r.Stats.WouldBytes 'bytes it would download'
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $t.Out -Force).Count 'output directory untouched'
    Stop-FakeGraph $w
}

Test 'a throttled download pauses the whole pool, then succeeds' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    $w.Fail['A'] = @{ Status = 429; Times = 1; RetryAfter = 2 }
    $before = [datetime]::UtcNow

    $r = Invoke-Sync $t
    Assert-Equal 1 $r.Stats.Downloaded 'file downloaded after the retry'
    Assert-True ($script:Throttle.PauseUntil -gt $before.AddSeconds(1)) 'the worker''s Retry-After set the shared pause'
    Stop-FakeGraph $w
}

Test 'Save-GraphFile gives up on a missing file after its 404 retries' {
    $t = New-TestLibrary
    $target = Join-Path $t.Out 'missing.tmp'
    $r = Save-GraphFile -Uri "$($script:GRAPH_BASE)/drives/D/items/NOPE/content" -Path $target
    Assert-True (-not $r.Ok) 'download fails'
    Assert-Equal 404 $r.StatusCode
    Assert-Equal 3 (Get-DownloadCount $t) 'attempts'
    Assert-True (-not (Test-Path $target)) 'nothing left on disk'
    Stop-FakeGraph $t.World
}

Test 'Save-GraphFile abandons a stalled download and retries it' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.bin' -Content ('s' * 200000)
    [void]$w.StallOnce.Add('A')
    $script:DOWNLOAD_STALL_SECONDS = 5
    try {
        $r = Save-GraphFile -Uri "$($script:GRAPH_BASE)/drives/D/items/A/content" -Path (Join-Path $t.Out 'a.tmp')
    } finally {
        $script:DOWNLOAD_STALL_SECONDS = 120
    }
    Assert-True $r.Ok 'second attempt succeeds'
    Assert-Equal 200000 $r.Size
    Assert-Equal 2 (Get-DownloadCount $t) 'attempts'
    Stop-FakeGraph $w
}

Test 'Retry-After is read in both its forms' {
    $response = [System.Net.Http.HttpResponseMessage]::new(429)
    $response.Headers.Add('Retry-After', '37')
    Assert-Equal 37 (Get-RetryAfterSeconds $response) 'seconds form'
    $response = [System.Net.Http.HttpResponseMessage]::new(503)
    $response.Headers.Add('Retry-After', [DateTimeOffset]::UtcNow.AddSeconds(90).ToString('r'))
    $seconds = Get-RetryAfterSeconds $response
    Assert-True ($seconds -ge 85 -and $seconds -le 91) "date form (got $seconds)"
}

Test 'archives older than the retention period are pruned, and nothing else' {
    $t = New-TestLibrary
    $archive = Join-Path $t.Out 'archive'
    $recent  = (Get-Date).ToUniversalTime().AddDays(-10).ToString('yyyyMMddTHHmmssZ')
    foreach ($name in '20200101T000000Z', $recent, 'not-a-run-folder') {
        [void](New-Item -ItemType Directory -Path (Join-Path $archive $name) -Force)
    }
    Assert-Equal 1 (Remove-ExpiredArchives -ArchiveDir $archive -RetainDays 180) 'folders removed'
    Assert-Equal "$recent not-a-run-folder" ((Get-ChildItem $archive | Sort-Object Name).Name -join ' ') 'what is left'
    Assert-Equal 0 (Remove-ExpiredArchives -ArchiveDir $archive -RetainDays 0) '0 keeps everything'
    Stop-FakeGraph $t.World
}

# ── The backup and verify commands ──────────────────────────────────────────

function Invoke-BackupCommand {
    <# Run "library backup" as the CLI would; returns its exit code. #>
    param($T, [hashtable]$Options = @{})
    $script:RunClock     = $script:RunClock.AddMinutes(1)
    $script:RunTimestamp = $script:RunClock.ToString('yyyyMMddTHHmmssZ')
    $T.Run = $script:RunTimestamp
    $script:ExitCode = 0
    Invoke-LibraryBackupCommand -Opts (@{ url = 'https://contoso.sharepoint.com/sites/Team'; library = 'Documents'; out = $T.Out } + $Options) 6>$null
    return $script:ExitCode
}

Test 'the backup command converts state from the previous version, then runs incrementally' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    # What the previous version left behind: files, eTags in .state.json, a manifest.
    [void](New-Item -ItemType Directory -Path (Join-Path $t.Out 'files'))
    Set-Content -LiteralPath (Join-Path $t.Out 'files' 'a.txt') -Value 'alpha' -NoNewline
    Set-Content -LiteralPath (Join-Path $t.Out 'files' 'b.txt') -Value 'bravo' -NoNewline
    Save-State -Path (Join-Path $t.Out '.state.json') -State @{
        'drive:D' = @{ deltaLink = 'https://stale.invalid/delta'; fileEtags = @{ A = '"{A},1"'; B = '"{B},1"' } }
    }
    Set-Content -LiteralPath (Join-Path $t.Out 'manifest.json') -Value '{"files":[{"itemId":"A","sha256":"old-hash"}]}'

    Assert-Equal 0 (Invoke-BackupCommand $t) 'exit code of the takeover run'
    Assert-Equal 0 (Get-DownloadCount $t) 'nothing downloaded'
    $state = (Read-State -Path (Join-Path $t.Out '.state.json'))['drive:D']
    Assert-True (-not $state.ContainsKey('fileEtags')) 'old eTag list is dropped from the state file'
    Assert-True ($state['deltaLink'] -like "$($w.BaseUrl)*") 'a fresh delta link is saved'
    Assert-True (Test-Path (Join-Path $t.Out 'manifest.legacy.json')) 'old manifest is kept under a new name'

    Set-FakeItem $w A 'a.txt' -Content 'alpha v2'
    Assert-Equal 0 (Invoke-BackupCommand $t) 'exit code of the incremental run'
    Assert-Equal 1 (Get-DownloadCount $t) 'only the changed file is downloaded'
    Assert-Equal 'alpha' (Get-Archived $t 'a.txt')
    Stop-FakeGraph $w
}

Test 'the backup command exits 1 and keeps its delta position when the listing fails' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Assert-Equal 0 (Invoke-BackupCommand $t)
    $saved = (Read-State -Path (Join-Path $t.Out '.state.json'))['drive:D']['deltaLink']

    $w.FailDeltaOnRequest = $w.DeltaRequests + 1
    Assert-Equal 1 (Invoke-BackupCommand $t) 'exit code'
    Assert-Equal $saved (Read-State -Path (Join-Path $t.Out '.state.json'))['drive:D']['deltaLink'] 'delta link unchanged'
    Stop-FakeGraph $w
}

Test 'a folder that cannot be moved stays where it is, and the next run moves it' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w F1 'Old name' -Folder
    Set-FakeItem $w A 'a.txt' -ParentId F1 -Content 'alpha'
    Assert-Equal 0 (Invoke-BackupCommand $t)
    $statePath = Join-Path $t.Out '.state.json'
    $saved     = (Read-State -Path $statePath)['drive:D']['deltaLink']

    # Block the move: on Windows another program has a file in the folder
    # open; elsewhere files/ is read-only.
    $files = Join-Path $t.Out 'files'
    if ($IsWindows) { $open = [System.IO.File]::Open((Join-Path $files 'Old name/a.txt'), 'Open', 'Read', 'ReadWrite') }
    else { [System.IO.File]::SetUnixFileMode($files, 'UserRead, UserExecute') }
    Set-FakeItem $w F1 'New name' -Folder
    Set-FakeItem $w B 'b.txt' -ParentId F1 -Content 'bravo'
    try {
        Assert-Equal 1 (Invoke-BackupCommand $t) 'exit code'
    } finally {
        if ($IsWindows) { $open.Dispose() } else { [System.IO.File]::SetUnixFileMode($files, 'UserRead, UserWrite, UserExecute') }
    }
    Assert-Equal $saved (Read-State -Path $statePath)['drive:D']['deltaLink'] 'delta link unchanged, so the rename is sent again'
    Assert-Equal 'alpha' (Get-BackedUp $t 'Old name/a.txt')
    Assert-Equal 'bravo' (Get-BackedUp $t 'Old name/b.txt') 'new files go where the folder still is'

    Assert-Equal 0 (Invoke-BackupCommand $t)
    Assert-Equal 'alpha' (Get-BackedUp $t 'New name/a.txt')
    Assert-Equal 'bravo' (Get-BackedUp $t 'New name/b.txt')
    Assert-True (-not (Test-BackedUp $t 'Old name')) 'old folder is gone'
    Assert-Equal 2 (Get-DownloadCount $t) 'nothing downloaded twice'
    Stop-FakeGraph $w
}

Test 'a backup this account cannot modify is refused up front, before anything is touched' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    $null = Invoke-BackupCommand $t
    $statePath = Join-Path $t.Out '.state.json'
    $downloads = Get-DownloadCount $t
    (Get-Item -LiteralPath $statePath -Force).IsReadOnly = $true      # stands in for "owned by another account"
    try {
        Set-FakeItem $w A 'a.txt' -Content 'alpha v2'
        $message = try { $null = Invoke-BackupCommand $t; '' } catch { $_.Exception.Message }
        Assert-True ($message -match 'No permission to modify') "a clear error (got: $message)"
        Assert-Equal $downloads (Get-DownloadCount $t) 'nothing was downloaded'
        Assert-Equal 'alpha' (Get-BackedUp $t 'a.txt') 'files untouched'
    } finally {
        (Get-Item -LiteralPath $statePath -Force).IsReadOnly = $false
        Stop-FakeGraph $w
    }
}

Test 'verify passes on a good backup and reports missing and corrupted files' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    Set-FakeItem $w C 'c.txt' -Content 'charlie'
    $null = Invoke-BackupCommand $t

    $script:ExitCode = 0
    Invoke-LibraryVerifyCommand -Opts @{ out = $t.Out } 6>$null
    Assert-Equal 0 $script:ExitCode 'clean backup'

    Remove-Item -LiteralPath (Join-Path $t.Out 'files' 'a.txt')
    Set-Content -LiteralPath (Join-Path $t.Out 'files' 'b.txt') -Value 'brav0' -NoNewline   # same size, different content
    $output = Invoke-LibraryVerifyCommand -Opts @{ out = $t.Out } 6>&1 | Out-String
    Assert-Equal 2 $script:ExitCode 'damaged backup'
    Assert-True ($output -match 'MISSING: a\.txt' -and $output -match 'HASH MISMATCH: b\.txt') "both problems are named in: $output"
    $script:ExitCode = 0
    Stop-FakeGraph $w
}

Test 'verify --repair queues damaged files, and the next backup downloads only those again' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    Set-FakeItem $w C 'c.txt' -Content 'charlie'
    $null = Invoke-BackupCommand $t
    Assert-Equal 3 (Get-DownloadCount $t) 'first backup'

    # What a power cut leaves behind: b.txt has the right size and date but the
    # wrong content; a.txt is gone.
    $bPath    = Join-Path $t.Out 'files' 'b.txt'
    $modified = [System.IO.File]::GetLastWriteTimeUtc($bPath)
    Set-Content -LiteralPath $bPath -Value 'XXXXX' -NoNewline
    [System.IO.File]::SetLastWriteTimeUtc($bPath, $modified)
    Remove-Item -LiteralPath (Join-Path $t.Out 'files' 'a.txt')

    Assert-Equal 0 (Invoke-BackupCommand $t) 'a backup alone does not notice'
    Assert-Equal 'XXXXX' (Get-BackedUp $t 'b.txt') 'the damaged file is still there'

    $output = Invoke-LibraryVerifyCommand -Opts @{ out = $t.Out; repair = $true } 6>&1 | Out-String
    Assert-Equal 2 $script:ExitCode 'verify reports the damage'
    Assert-True ($output -match 'Queued for repair: 2') "says what it queued, in: $output"

    # The first attempt at b.txt fails; it must stay queued, not be taken back as it is.
    $w.Fail['B'] = @{ Status = 403; Times = -1 }
    Assert-Equal 1 (Invoke-BackupCommand $t) 'a failed repair is a failed backup'
    Assert-Equal 'alpha' (Get-BackedUp $t 'a.txt') 'the missing file is back'
    $w.Fail.Remove('B')

    Assert-Equal 0 (Invoke-BackupCommand $t) 'repair run'
    Assert-Equal 'bravo' (Get-BackedUp $t 'b.txt') 'the damaged file is replaced'
    # 3 at first, then a.txt, the refused attempt at b.txt, and b.txt: c.txt is never fetched again.
    Assert-Equal 6 (Get-DownloadCount $t) 'only the two damaged files were requested again'
    Assert-True (-not (Test-Path (Join-Path $t.Out 'archive'))) 'the damaged copy is not kept as a previous version'

    $script:ExitCode = 0
    Invoke-LibraryVerifyCommand -Opts @{ out = $t.Out } 6>$null
    Assert-Equal 0 $script:ExitCode 'clean again'
    Stop-FakeGraph $w
}

Test 'tools/Run-Verify.ps1 checks every library in the config and queues what is damaged' {
    $t = New-TestLibrary
    $w = $t.World
    Set-FakeItem $w A 'a.txt' -Content 'alpha'
    Set-FakeItem $w B 'b.txt' -Content 'bravo'
    $null = Invoke-BackupCommand $t
    Set-Content -LiteralPath (Join-Path $t.Out 'files' 'b.txt') -Value 'brav0' -NoNewline   # same size, different content

    $base   = Split-Path -Parent $t.Out
    $config = Join-Path $base "verify-$(Split-Path -Leaf $t.Out).psd1"
    Set-Content -LiteralPath $config -Value @"
@{
    BackupBase = '$base'
    Jobs = @(
        @{ Label = 'Good one';  Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/Team'; Library = 'Documents'; Out = '$(Split-Path -Leaf $t.Out)' }
        @{ Label = 'Never run'; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/Team'; Library = 'Other';     Out = 'no-such-backup' }
        @{ Label = 'A list';    Tool = 'list';    Url = 'https://contoso.sharepoint.com/sites/Team'; List = 'Tasks';        Out = 'a-list' }
    )
}
"@
    $env:TENANT_ID = 'test'   # keeps spbackup.ps1 away from Credential Manager on Windows
    try {
        $null = & pwsh -NoProfile -File (Join-Path (Split-Path -Parent $PSScriptRoot) 'tools' 'Run-Verify.ps1') -Config $config
        $exit = $LASTEXITCODE
    } finally { $env:TENANT_ID = $null }
    Assert-Equal 1 $exit 'exit code when a library has problems'
    $logs = Join-Path $base 'orchestrator-logs'
    $good = Get-Content -Raw -LiteralPath (Join-Path $logs 'verify-Good_one.log')
    Assert-True ($good -match 'HASH MISMATCH: b\.txt' -and $good -match 'Queued for repair: 1') "damage is reported and queued in: $good"
    Assert-True ((Get-Content -Raw -LiteralPath (Join-Path $logs 'verify-Never_run.log')) -match 'NOT VERIFIED') 'a library with no backup is reported, not fatal'
    Assert-True (-not (Test-Path (Join-Path $logs 'verify-A_list.log'))) 'only library jobs are verified'

    $before = Get-DownloadCount $t
    $null = Invoke-BackupCommand $t
    Assert-Equal ($before + 1) (Get-DownloadCount $t) 'the next backup downloads the damaged file again'
    Assert-Equal 'bravo' (Get-BackedUp $t 'b.txt')
    Stop-FakeGraph $w
}

Test 'tools/Check-Jobs.ps1 finds each job''s library without listing any files' {
    $t = New-TestLibrary
    . (Join-Path (Split-Path -Parent $PSScriptRoot) 'tools' 'Check-Jobs.ps1')
    $base = $t.Out
    [void](New-Item -ItemType Directory -Path (Join-Path $base 'seeded'))
    Set-Content -LiteralPath (Join-Path $base 'seeded' 'index.jsonl') -Value ''
    $job = { param($Label, $Library, $Out) @{ Label = $Label; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/Team'; Library = $Library; Out = $Out } }

    $seeded = Test-LibraryJob -Job (& $job 'Seeded' 'Documents' 'seeded') -BackupBase $base
    Assert-Equal 'OK    Seeded: /sites/Team/Shared Documents (has a backup)' $seeded.Text
    $new = Test-LibraryJob -Job (& $job 'New' 'Documents' 'new') -BackupBase $base
    Assert-True ($new.Ok -and $new.Text -match '\(first run\)$') "a library with no backup yet is found: $($new.Text)"
    $wrong = Test-LibraryJob -Job (& $job 'Wrong' 'No such library' 'wrong') -BackupBase $base
    Assert-True ($wrong.Ok -eq $false -and $wrong.Text -match "^FAIL  Wrong: .*'No such library'") "a wrong library name is reported: $($wrong.Text)"
    $list = Test-LibraryJob -Job @{ Label = 'A list'; Tool = 'list'; Url = 'https://contoso.sharepoint.com/sites/Team'; Out = 'a-list' } -BackupBase $base
    Assert-True ($null -eq $list.Ok -and $list.Text -match '^SKIP') 'a list job is not checked'

    Assert-True (-not @($t.World.Requests | Where-Object { $_ -match 'delta|children|content' })) 'no file was listed or downloaded'
    Stop-FakeGraph $t.World
}

Test 'a job on the tenant''s root site resolves' {
    $t = New-TestLibrary
    foreach ($url in 'https://contoso.sharepoint.com', 'https://contoso.sharepoint.com/') {
        Assert-Equal 'ROOT' (Resolve-SiteFromUrl -Url $url).id "site for $url"
    }
    Stop-FakeGraph $t.World
}

Test 'a SharePoint REST call retries a connection error, then fails with that error' {
    function Get-SharePointToken { 'test-token' }
    # A port nothing listens on: the connection is refused, so the error carries no HTTP response.
    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
    $listener.Start(); $port = $listener.LocalEndpoint.Port; $listener.Stop()
    $script:LogFilePath = Join-Path $script:TempRoot "sp-rest-$port.jsonl"
    [void](New-Item -ItemType Directory -Path $script:TempRoot -Force)
    try {
        $message = try { $null = Invoke-SharePointRequest -Uri "http://127.0.0.1:$port/_api/web/title"; 'no error' } catch { $_.Exception.Message }
        $retries = @(Get-Content -LiteralPath $script:LogFilePath | Where-Object { $_ -match '"event":"sp_throttle"' }).Count
    } finally { $script:LogFilePath = $null }
    Assert-Equal ($script:MAX_RETRIES - 1) $retries 'retries before giving up'
    Assert-True ($message -ne 'no error' -and $message -notmatch "property 'Response'") "the connection error itself is reported: $message"
}

Test 'compacting the index keeps a file''s record when a failure was recorded after it' {
    $t = New-TestLibrary
    $index = Open-LibraryIndex -OutDir $t.Out
    Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'R'; folder = $true; root = $true })
    Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'A'; parent = 'R'; name = 'a.txt'; eTag = 'e1'; size = 5; sha256 = 'aa'; modified = $null })
    Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'B'; parent = 'R'; name = 'b.txt'; eTag = 'e1'; size = 5; sha256 = 'bb'; modified = $null })
    Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'A'; failed = 0; error = 'verify: hash mismatch'; since = 'now'; name = 'a.txt' })
    Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'B'; failed = 1; error = 'x'; since = 'now'; name = 'b.txt' })
    Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'B'; parent = 'R'; name = 'b.txt'; eTag = 'e2'; size = 6; sha256 = 'cc'; modified = $null })
    # Enough superseded lines to make compaction worthwhile.
    foreach ($n in 1..1100) { Add-IndexRecord -Index $index -Record ([ordered]@{ id = 'C'; parent = 'R'; name = "c$n.txt"; eTag = "e$n"; size = 1; sha256 = 'dd'; modified = $null }) }
    Close-LibraryIndex -Index $index -Compact 6>$null

    $lines = @(Get-Content -LiteralPath (Join-Path $t.Out 'index.jsonl'))
    Assert-Equal 5 $lines.Count 'root, a.txt and its failure, the newer b.txt, the last c'
    $reloaded = Open-LibraryIndex -OutDir $t.Out
    Assert-Equal 'e1' $reloaded.Files['A'][$script:F_ETAG] 'a.txt keeps its record'
    Assert-True $reloaded.Failed.ContainsKey('A') 'and is still queued'
    Assert-True (-not $reloaded.Failed.ContainsKey('B')) 'a failure followed by a success is forgotten'
    Assert-Equal 'e2' $reloaded.Files['B'][$script:F_ETAG] 'b.txt is at its newer version'
    Stop-FakeGraph $t.World
}

Test 'discover --as-config lists subsites too, and names each output folder after the library address' {
    $t = New-TestLibrary
    $w = $t.World
    $h = 'https://contoso.sharepoint.com'
    $w.Sites = @(
        @{ id = 'S1'; displayName = 'Small site';        webUrl = "$h/sites/Small" }
        @{ id = 'S2'; displayName = "Director's Office"; webUrl = "$h/teams/Directors%20Office" }
        @{ id = 'S3'; displayName = 'Team wiki';         webUrl = "$h/contentstorage/CSP_123" }
        @{ id = 'S4'; displayName = 'Someone';           webUrl = 'https://contoso-my.sharepoint.com/personal/someone'; isPersonalSite = $true }
        @{ id = 'S5'; displayName = 'Intranet';          webUrl = "$h/sites/intranet" }
        @{ id = 'S6'; displayName = 'Small site';        webUrl = "$h/teams/Small" }
    )
    $w.SiteUsed['S1'] = 1GB; $w.SiteUsed['S2'] = 50GB; $w.SiteUsed['S3'] = 2GB; $w.SiteUsed['S5'] = 10GB
    # Intranet > Team (no libraries of its own) > Wellness, whose library has a title unlike its address.
    $w.Subsites['S5'] = @(@{ id = 'T1'; displayName = 'Team';     webUrl = "$h/sites/intranet/Team" })
    $w.Subsites['T1'] = @(@{ id = 'W1'; displayName = 'Wellness'; webUrl = "$h/sites/intranet/Team/wellness" })
    $library = { param($title, $address) @{ id = "D-$address"; name = $title; driveType = 'documentLibrary'; webUrl = "$h$address" } }
    $w.SiteDrives['S1'] = @(& $library 'Documents' '/sites/Small/Shared%20Documents')
    $w.SiteDrives['S2'] = @(& $library 'Documents' '/teams/Directors%20Office/Shared%20Documents')
    $w.SiteDrives['S5'] = @(& $library 'Documents' '/sites/intranet/Documents')
    $w.SiteDrives['S6'] = @(& $library 'Documents' '/teams/Small/Shared%20Documents')
    $w.SiteDrives['T1'] = @()
    $w.SiteDrives['W1'] = @(& $library 'Admin' '/sites/intranet/Team/wellness/Documents')

    $file = Join-Path $t.Out 'backup-config-auto.psd1'
    Invoke-LibraryDiscoverCommand -Opts @{ 'as-config' = $true } | Set-Content -LiteralPath $file
    $jobs = @((Import-PowerShellDataFile -LiteralPath $file).Jobs)
    $path = { [System.IO.Path]::Combine([string[]]$args) }

    Assert-Equal 5 $jobs.Count 'jobs (the Loop container and the OneDrive are left out)'
    Assert-Equal "Director's Office - Documents" $jobs[0].Label 'largest site first, apostrophe intact'
    Assert-Equal "$h/teams/Directors%20Office" $jobs[0].Url
    Assert-Equal (& $path 'teams' 'Directors Office' 'Shared Documents') $jobs[0].Out 'output folder is the library address'

    Assert-Equal 'Intranet - Documents' $jobs[1].Label 'a site is followed by its subsites'
    Assert-Equal 'Wellness - Admin' $jobs[2].Label 'a subsite two levels down'
    Assert-Equal "$h/sites/intranet/Team/wellness" $jobs[2].Url 'the job points at the subsite'
    Assert-Equal 'Admin' $jobs[2].Library 'by title'
    Assert-Equal (& $path 'sites' 'intranet' 'Team' 'wellness' 'Documents') $jobs[2].Out 'folder from the address, not the title'

    Assert-Equal 5 @($jobs.Label | Sort-Object -Unique).Count 'labels are unique, though two sites share a name'
    Assert-Equal 5 @($jobs.Out | Sort-Object -Unique).Count 'output folders are unique'
    $text = Get-Content -Raw $file
    Assert-True ($text -match '#   Subsite: Wellness') 'the subsite is named in a comment'
    Assert-True ($text -match '#   Team wiki') 'the Loop container is mentioned in a comment'
    Stop-FakeGraph $w
}

Remove-Item -LiteralPath $script:TempRoot -Recurse -Force -ErrorAction SilentlyContinue
Complete-Tests
