#!/usr/bin/env pwsh
#Requires -Version 7.0
<#
.SYNOPSIS
    SharePoint Document Library Backup — mirror a library to disk, keeping
    previous versions and deleted files for a retention period.

.DESCRIPTION
    Part of the SharePoint Backup suite; run it through spbackup.ps1.
    Downloads a document library through Microsoft Graph with parallel workers,
    then keeps it up to date from the delta feed.  A run can be interrupted at
    any point and the next one carries on.  The engine and the on-disk layout
    are described in lib/LibrarySync.ps1.

.EXAMPLE
    pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" --library "Documents" --out "./backup"
    pwsh ./spbackup.ps1 library enumerate --url "https://contoso.sharepoint.com/sites/team"
    pwsh ./spbackup.ps1 library discover
    pwsh ./spbackup.ps1 library verify --out "./backup" --sample 5
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'   # progress bars slow every download

# ─────────────────────────────────────────────────────────────────────────────
# Load shared libraries
# ─────────────────────────────────────────────────────────────────────────────
$script:ProjectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'Common.ps1')
. (Join-Path $PSScriptRoot 'GraphAuth.ps1')
. (Join-Path $PSScriptRoot 'GraphApi.ps1')
. (Join-Path $PSScriptRoot 'SiteResolver.ps1')
. (Join-Path $PSScriptRoot 'LibraryWorker.ps1')
. (Join-Path $PSScriptRoot 'LibrarySync.ps1')

$script:TOOL_NAME           = 'spbackup library'
$script:DEFAULT_RETAIN_DAYS = 180

# ─────────────────────────────────────────────────────────────────────────────
# Drive / Library Discovery
# ─────────────────────────────────────────────────────────────────────────────
function Get-SiteDocumentLibraries {
    <#
    .SYNOPSIS
        Return all document-library drives for a site (paginated).
    #>
    [CmdletBinding()]
    param(
        [string]$SiteId,
        [switch]$IncludeHidden
    )

    $drives = [System.Collections.Generic.List[object]]::new()
    $uri = "$($script:GRAPH_BASE)/sites/$SiteId/drives?`$select=id,name,driveType,webUrl,description,lastModifiedDateTime&`$top=200"

    while ($uri) {
        Write-LogJsonl -Level 'DEBUG' -Event 'drives_enumerate' -SiteId $SiteId -Url $uri -Message 'Listing drives'
        $response = Invoke-GraphRequest -Uri $uri -SiteId $SiteId

        $items = @()
        if (Test-SafeProp $response 'value') { $items = @($response.value) }

        foreach ($item in $items) {
            $driveType = Get-SafeProp $item 'driveType'
            # Skip personal OneDrive drives that occasionally appear
            if ($driveType -eq 'personal') { continue }
            $drives.Add($item)
        }

        $uri = $null
        if (Test-SafeProp $response '@odata.nextLink') {
            $uri = Get-SafeProp $response '@odata.nextLink'
        }
    }

    return $drives
}

function Find-DriveByName {
    <#
    .SYNOPSIS
        Resolve a library by display name (case-insensitive) or ID.
    #>
    [CmdletBinding()]
    param(
        [string]$SiteId,
        [string]$LibraryName = '',
        [string]$LibraryId   = ''
    )

    if ($LibraryId) {
        Write-LogJsonl -Level 'INFO' -Event 'drive_lookup_by_id' -SiteId $SiteId -DriveId $LibraryId -Message 'Looking up drive by ID'
        try {
            return Invoke-GraphRequest `
                -Uri "$($script:GRAPH_BASE)/drives/${LibraryId}?`$select=id,name,driveType,webUrl,description,lastModifiedDateTime" `
                -DriveId $LibraryId
        } catch {
            throw "Could not find document library with ID '$LibraryId': $($_.Exception.Message)"
        }
    }

    $allDrives = Get-SiteDocumentLibraries -SiteId $SiteId
    # Exact match
    foreach ($d in $allDrives) {
        if ((Get-SafeProp $d 'name') -eq $LibraryName) { return $d }
    }
    # Case-insensitive
    foreach ($d in $allDrives) {
        $n = Get-SafeProp $d 'name'
        if ($n -and $n.Equals($LibraryName, [System.StringComparison]::OrdinalIgnoreCase)) { return $d }
    }
    # URL-decoded match for "Shared Documents" → "Documents" etc.
    foreach ($d in $allDrives) {
        $wUrl = Get-SafeProp $d 'webUrl'
        if ($wUrl -and $wUrl -match "/$([regex]::Escape($LibraryName))(/|$)") { return $d }
    }

    $available = ($allDrives | ForEach-Object { "'$(Get-SafeProp $_ 'name')'" }) -join ', '
    throw "Could not find a document library named '$LibraryName' in site. Available: $available"
}

# ─────────────────────────────────────────────────────────────────────────────
# Commands
# ─────────────────────────────────────────────────────────────────────────────
function Invoke-LibraryEnumerateCommand {
    <#
    .SYNOPSIS
        List all document libraries (drives) in a SharePoint site.
    #>
    [CmdletBinding()]
    param([hashtable]$Opts)

    $siteUrl = $Opts['url']
    if ([string]::IsNullOrWhiteSpace($siteUrl)) { throw '--url is required for the enumerate command.' }

    $site    = Resolve-SiteFromUrl -Url $siteUrl
    $siteId  = Get-SafeProp $site 'id'
    $siteName = Get-SafeProp $site 'displayName'

    $drives = Get-SiteDocumentLibraries -SiteId $siteId

    Write-Host ''
    Write-Host "Document Libraries in '$siteName':" -ForegroundColor Cyan
    Write-Host ''

    if ($drives.Count -eq 0) {
        Write-Host '  (no document libraries found)' -ForegroundColor Yellow
        return
    }

    foreach ($drive in $drives) {
        $dName    = Get-SafeProp $drive 'name'
        $dId      = Get-SafeProp $drive 'id'
        $dType    = Get-SafeProp $drive 'driveType'
        $dWebUrl  = Get-SafeProp $drive 'webUrl'
        $dLastMod = Get-SafeProp $drive 'lastModifiedDateTime'

        Write-Host "  - $dName" -ForegroundColor White
        Write-Host "    ID:        $dId" -ForegroundColor DarkGray
        Write-Host "    Type:      $dType" -ForegroundColor DarkGray
        Write-Host "    URL:       $dWebUrl" -ForegroundColor DarkGray
        Write-Host "    Modified:  $dLastMod" -ForegroundColor DarkGray
        Write-Host ''
    }

    Write-LogJsonl -Level 'INFO' -Event 'drives_enumerated' -SiteId $siteId `
        -Message "Found $($drives.Count) document library/libraries"
}

function Get-SiteSubsites {
    <# Every subsite below a site, at any depth.  $Seen holds the site IDs already returned. #>
    param([string]$SiteId, [System.Collections.Generic.HashSet[string]]$Seen)
    $uri = "$($script:GRAPH_BASE)/sites/$SiteId/sites?`$select=id,displayName,webUrl"
    while ($uri) {
        $page = Invoke-GraphRequest -Uri $uri -SiteId $SiteId
        foreach ($subsite in @(if (Test-SafeProp $page 'value') { $page.value })) {
            $id = [string](Get-SafeProp $subsite 'id')
            if (-not $id -or -not $Seen.Add($id)) { continue }
            $subsite
            Get-SiteSubsites -SiteId $id -Seen $Seen
        }
        $uri = Get-SafeProp $page '@odata.nextLink'
    }
}

function Get-UrlFolderSegments {
    <# The path of a SharePoint address as folder names: '/sites/a/b%20c' -> 'sites', 'a', 'b c'. #>
    param([string]$Url)
    return @(([uri]$Url).AbsolutePath -split '/' | Where-Object { $_ } |
             ForEach-Object { ConvertTo-SafeSegment ([System.Uri]::UnescapeDataString($_)) })
}

function Invoke-LibraryDiscoverCommand {
    <#
    .SYNOPSIS
        List every SharePoint site, subsite and document library the app can
        see.  With --as-config, print them as a .psd1 file of candidate jobs,
        to pick from and copy into backup-config.psd1.
    .DESCRIPTION
        Read-only.  Needs tenant-wide Sites.Read.All; it cannot work with
        Sites.Selected, which by design hides the list of sites.

        Each job's output folder is the path of the library's address:
        https://contoso.sharepoint.com/sites/team/Shared%20Documents goes to
        sites\team\Shared Documents.  Addresses are unique and do not change
        when a site or library is renamed, so neither do the folders.
    #>
    [CmdletBinding()]
    param([hashtable]$Opts)

    $asConfig = [bool]$Opts['as-config']
    $sites = [System.Collections.Generic.List[object]]::new()
    $uri = "$($script:GRAPH_BASE)/sites/getAllSites?`$select=id,displayName,webUrl,isPersonalSite&`$top=200"
    while ($uri) {
        $page = Invoke-GraphRequest -Uri $uri
        foreach ($site in @(if (Test-SafeProp $page 'value') { $page.value })) {
            if (-not (Get-SafeProp $site 'isPersonalSite')) { $sites.Add($site) }   # skip OneDrives
        }
        $uri = Get-SafeProp $page '@odata.nextLink'
    }

    $separator = [System.IO.Path]::DirectorySeparatorChar
    $seen      = [System.Collections.Generic.HashSet[string]]::new()
    $unread    = [System.Collections.Generic.List[string]]::new()   # sites whose subsites or libraries could not be listed
    foreach ($site in $sites) { [void]$seen.Add([string](Get-SafeProp $site 'id')) }

    $found = foreach ($site in $sites) {
        $siteId   = Get-SafeProp $site 'id'
        $url      = [string](Get-SafeProp $site 'webUrl')
        $embedded = $url -match '/contentstorage/'   # Loop workspaces and other app-owned storage: not document libraries

        $usedBytes = $null
        try {
            $quota = Get-SafeProp (Invoke-GraphRequest -Uri "$($script:GRAPH_BASE)/sites/$siteId/drive?`$select=quota" -SiteId $siteId) 'quota'
            $usedBytes = Get-SafeProp $quota 'used'
        } catch { }

        $webs = @($site)
        if (-not $embedded) {
            try { $webs += @(Get-SiteSubsites -SiteId $siteId -Seen $seen | Sort-Object { [string](Get-SafeProp $_ 'webUrl') }) }
            catch { $unread.Add("$url (subsites)") }
        }
        [pscustomobject]@{
            Name      = [string](Get-SafeProp $site 'displayName')
            Url       = $url
            UsedBytes = [long]($usedBytes ?? 0)
            Embedded  = $embedded
            Webs      = @(foreach ($web in $webs) {
                $webUrl    = [string](Get-SafeProp $web 'webUrl')
                $name      = [string](Get-SafeProp $web 'displayName')
                $libraries = try { @(Get-SiteDocumentLibraries -SiteId (Get-SafeProp $web 'id')) } catch { $unread.Add($webUrl); @() }
                [pscustomobject]@{
                    Name      = if ($name) { $name } else { ([uri]$webUrl).Host }   # the tenant's root site may have no name
                    Url       = $webUrl
                    IsSubsite = $webUrl -ne $url
                    Libraries = @(foreach ($library in $libraries) {
                        $title   = [string](Get-SafeProp $library 'name')
                        $address = [string](Get-SafeProp $library 'webUrl')
                        # A library always has an address; the title is only a fallback.
                        $folders = @(if ($address) { Get-UrlFolderSegments $address })
                        if ($folders.Count -eq 0) { $folders = @(Get-UrlFolderSegments $webUrl) + (ConvertTo-SafeSegment $title) }
                        [pscustomobject]@{ Title = $title; Out = $folders -join $separator }
                    })
                }
            })
        }
    }
    $found = @($found | Sort-Object UsedBytes -Descending)
    $sharePoint = @($found | Where-Object { -not $_.Embedded })
    $embedded   = @($found | Where-Object { $_.Embedded })
    $subsites   = @($sharePoint.Webs | Where-Object IsSubsite).Count

    if ($asConfig) {
        $quote  = { param($text) "'" + ([string]$text).Replace("'", "''") + "'" }
        $labels = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $outs   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        Write-Output "# Document libraries found by 'library discover' on $((Get-Date).ToString('yyyy-MM-dd'))."
        Write-Output '# Copy the jobs you want into the Jobs list of backup-config.psd1.'
        Write-Output '# Sites are listed largest first.  Sizes are per site: every library in it and'
        Write-Output '# in its subsites, including version history, so the backup itself will be smaller.'
        Write-Output '# Each output folder is the path of the library''s address, which stays the same'
        Write-Output '# if the site or library is renamed.'
        Write-Output '@{'
        Write-Output '    Jobs = @('
        foreach ($site in $sharePoint) {
            if (@($site.Webs.Libraries).Count -eq 0) { continue }
            Write-Output ''
            Write-Output ('        # {0} - {1:N1} GB - {2}' -f $site.Webs[0].Name, ($site.UsedBytes / 1GB), $site.Url)
            foreach ($web in $site.Webs) {
                if ($web.Libraries.Count -eq 0) { continue }
                if ($web.IsSubsite) { Write-Output "        #   Subsite: $($web.Name) - $($web.Url)" }
                foreach ($library in $web.Libraries) {
                    # Addresses are unique, but two can differ only in characters a folder name cannot hold.
                    $out = $library.Out
                    for ($n = 2; -not $outs.Add($out); $n++) { $out = "$($library.Out) ($n)" }
                    $label = "$($web.Name) - $($library.Title)"
                    if (-not $labels.Add($label)) { $label = "$label ($out)"; [void]$labels.Add($label) }
                    Write-Output "        @{ Label = $(& $quote $label); Tool = 'library'; Url = $(& $quote $web.Url); Library = $(& $quote $library.Title); Out = $(& $quote $out) }"
                }
            }
        }
        Write-Output '    )'
        Write-Output '}'
        if ($embedded.Count -gt 0) {
            Write-Output ''
            Write-Output '# Not listed above: storage owned by apps such as Loop.  A Loop workspace is'
            Write-Output "# backed up with Tool = 'loop' and the workspace URL from the browser."
            foreach ($site in $embedded) { Write-Output "#   $($site.Name)" }
        }
        if ($unread.Count -gt 0) {
            Write-Output ''
            Write-Output '# INCOMPLETE: these could not be read, so their libraries are missing above.'
            foreach ($url in $unread) { Write-Output "#   $url" }
        }
        return
    }

    Write-Host ''
    Write-Host "$($sharePoint.Count) site(s) and $subsites subsite(s), largest first.  Sizes are per site (all libraries, subsites and version history)." -ForegroundColor Cyan
    Write-Host ''
    foreach ($site in $sharePoint) {
        Write-Host ('{0,10:N1} GB  {1}' -f ($site.UsedBytes / 1GB), $site.Webs[0].Name) -ForegroundColor White
        foreach ($web in $site.Webs) {
            if ($web.IsSubsite) { Write-Host "               Subsite: $($web.Name)" -ForegroundColor White }
            Write-Host "               $($web.Url)" -ForegroundColor DarkGray
            foreach ($library in $web.Libraries) { Write-Host "               - $($library.Title)" }
        }
    }
    if ($embedded.Count -gt 0) {
        Write-Host ''
        Write-Host "Also found $($embedded.Count) app-owned storage container(s), such as Loop workspaces: $(($embedded.Name) -join ', ')" -ForegroundColor DarkGray
    }
    if ($unread.Count -gt 0) {
        Write-Host ''
        Write-Host "INCOMPLETE: $($unread.Count) site(s) could not be read, so their libraries are missing above:" -ForegroundColor Yellow
        foreach ($url in $unread) { Write-Host "  $url" -ForegroundColor Yellow }
    }
    Write-Host ''
    Write-Host 'To get these as jobs to pick from:  library discover --as-config > backup-config-auto.psd1' -ForegroundColor DarkGray
}

function Invoke-LibraryBackupCommand {
    <#
    .SYNOPSIS
        Back up one document library: resolve it, run the sync engine, then
        save the delta position and prune expired archives.
    #>
    [CmdletBinding()]
    param([hashtable]$Opts)

    $siteUrl     = $Opts['url']
    $libName     = $Opts['library']
    $libId       = $Opts['library-id']
    $outDir      = $Opts['out']
    $concurrency = [int]($Opts['concurrency'] ?? 4)
    $retainDays  = [int]($Opts['retain-days'] ?? $script:DEFAULT_RETAIN_DAYS)
    $sinceDate   = $Opts['since']
    $statePath   = $Opts['state']       ?? ''
    $dryRun      = [bool]$Opts['dry-run']
    $force       = [bool]$Opts['force']

    # Auto-extract library name from URL if it contains a known doc-lib path segment
    if ($siteUrl -and -not $libName -and -not $libId) {
        if ($siteUrl -match '(?:/(?:Shared%20Documents|Documents|[^/]+))\s*$') {
            $lastSeg = ([uri]$siteUrl).Segments[-1].TrimEnd('/')
            $libName = [System.Uri]::UnescapeDataString($lastSeg)
            Write-LogJsonl -Level 'INFO' -Event 'url_library_extracted' `
                -Message "Extracted library name from URL: '$libName'"
        }
    }

    if ([string]::IsNullOrWhiteSpace($siteUrl))                              { throw '--url is required for the backup command.' }
    if ([string]::IsNullOrWhiteSpace($libName) -and [string]::IsNullOrWhiteSpace($libId)) {
        throw '--library or --library-id is required for the backup command.'
    }
    if ([string]::IsNullOrWhiteSpace($outDir))                               { throw '--out is required for the backup command.' }

    # .NET file APIs resolve relative paths against the process directory, not PowerShell's.
    $outDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($outDir)
    if (-not $statePath) { $statePath = Join-Path $outDir '.state.json' }

    $logsDir = Join-Path $outDir 'logs'
    if (-not (Test-Path -LiteralPath $logsDir)) {
        New-Item -ItemType Directory -Path $logsDir -Force | Out-Null
    }
    $script:LogFilePath = Join-Path $logsDir "run-$($script:RunTimestamp).log.jsonl"

    Write-LogJsonl -Level 'INFO' -Event 'backup_start' -Url $siteUrl `
        -Message "Library backup starting: library=$($libName ?? $libId), concurrency=$concurrency, retainDays=$retainDays"

    # 1) Resolve site and library
    $site      = Resolve-SiteFromUrl -Url $siteUrl
    $siteId    = Get-SafeProp $site 'id'
    Write-LogJsonl -Level 'INFO' -Event 'site_resolved' -SiteId $siteId -Message "Site: $(Get-SafeProp $site 'displayName')"

    $drive     = Find-DriveByName -SiteId $siteId -LibraryName $libName -LibraryId $libId
    $driveId   = Get-SafeProp $drive 'id'
    $driveName = Get-SafeProp $drive 'name'
    Write-LogJsonl -Level 'INFO' -Event 'drive_found' -SiteId $siteId -DriveId $driveId -Message "Found library: $driveName"

    # 2) Where the last run left off
    $state      = Read-State -Path $statePath
    $stateKey   = "drive:${driveId}"
    $driveState = if ($state.ContainsKey($stateKey)) { $state[$stateKey] } else { @{} }
    $deltaLink  = if ($force) { '' } else { [string]$driveState['deltaLink'] }

    # State written before the index existed lists eTags but not where files
    # live, so the first run with this version re-lists the whole library and
    # adopts the files that are already there.
    $legacyEtags  = $driveState['fileEtags'] ?? @{}
    $legacyHashes = @{}
    $oldManifest  = Join-Path $outDir 'manifest.json'
    if ($legacyEtags.Count -gt 0) {
        $deltaLink = ''
        if (Test-Path -LiteralPath $oldManifest) {
            foreach ($entry in @((Get-Content -LiteralPath $oldManifest -Raw | ConvertFrom-Json).files)) {
                $legacyHashes[$entry.itemId] = $entry.sha256
            }
        }
        Write-LogJsonl -Level 'INFO' -Event 'legacy_state' -DriveId $driveId `
            -Message "Taking over a backup from the previous version ($($legacyEtags.Count) file(s) in its state)"
    }

    # 3) Sync
    $syncArgs = @{
        DriveId      = $driveId
        OutDir       = $outDir
        DeltaLink    = $deltaLink
        Concurrency  = $concurrency
        LegacyEtags  = $legacyEtags
        LegacyHashes = $legacyHashes
        Force        = $force
        DryRun       = $dryRun
    }
    if ($sinceDate) { $syncArgs['Since'] = [datetime]::Parse($sinceDate, [cultureinfo]::InvariantCulture) }
    Write-Host "Backing up '$driveName'$(if ($deltaLink) { ' (changes since the last run)' } else { ' (full listing)' })..." -ForegroundColor Cyan
    $result = Sync-Library @syncArgs
    $stats  = $result.Stats

    if ($dryRun) {
        Write-Host ''
        Write-Host "Dry run for '$driveName' — nothing was written:" -ForegroundColor Cyan
        Write-Host ("  Would download:  {0:N0} file(s), {1:N2} GB" -f $stats.WouldDownload, ($stats.WouldBytes / 1GB))
        Write-Host ("  Already have:    {0:N0}" -f ($stats.Skipped + $stats.Adopted))
        Write-Host ("  Would archive:   {0:N0} deleted on SharePoint" -f $stats.Removed)
        if (-not $result.Complete) { Write-Host '  The listing stopped early, so these numbers are partial.' -ForegroundColor Yellow }
        return
    }

    # 4) Save the delta position — only after a complete listing, so an
    #    interrupted run is repeated from where the last complete one ended.
    if ($result.Complete) {
        $state[$stateKey] = @{
            deltaLink      = $result.DeltaLink
            lastBackupTime = (Get-Date).ToUniversalTime().ToString('o')
            totalFiles     = $result.TotalFiles
            driveName      = $driveName
        }
        Save-State -Path $statePath -State $state
        if ($legacyEtags.Count -gt 0 -and (Test-Path -LiteralPath $oldManifest)) {
            Move-FileReliable -Source $oldManifest -Destination (Join-Path $outDir 'manifest.legacy.json')
        }
    }
    $pruned = Remove-ExpiredArchives -ArchiveDir (Join-Path $outDir 'archive') -RetainDays $retainDays

    # 5) Summary
    $sizeDisplay = if ($stats.Bytes -ge 1GB) { '{0:N2} GB' -f ($stats.Bytes / 1GB) }
                   elseif ($stats.Bytes -ge 1MB) { '{0:N1} MB' -f ($stats.Bytes / 1MB) }
                   else { '{0:N0} KB' -f ($stats.Bytes / 1KB) }
    $summaryMsg = "Backup $(if ($result.Complete) { 'complete' } else { 'incomplete' }): $($stats.Downloaded) file(s) downloaded ($sizeDisplay)"
    if ($stats.Adopted -gt 0)      { $summaryMsg += ", $($stats.Adopted) already on disk" }
    if ($stats.Archived -gt 0)     { $summaryMsg += ", $($stats.Archived) previous version(s) archived" }
    if ($stats.Removed -gt 0)      { $summaryMsg += ", $($stats.Removed) deleted on SharePoint (archived)" }
    if ($stats.FoldersMoved -gt 0) { $summaryMsg += ", $($stats.FoldersMoved) folder(s) moved" }
    if ($stats.FoldersStuck.Count -gt 0) { $summaryMsg += ", $($stats.FoldersStuck.Count) folder(s) COULD NOT BE MOVED" }
    if ($pruned -gt 0)             { $summaryMsg += ", $pruned expired archive(s) pruned" }
    $summaryMsg += ", $($result.TotalFiles) file(s) in backup"
    if ($result.Pending.Count -gt 0) { $summaryMsg += ", $($result.Pending.Count) FAILED" }

    $problem = -not $result.Complete -or $result.Pending.Count -gt 0
    if ($problem) { $script:ExitCode = 1 }
    Write-LogJsonl -Level 'INFO' -Event 'backup_complete' -DriveId $driveId -Message $summaryMsg
    Write-Host ''
    Write-Host $summaryMsg -ForegroundColor $(if ($problem) { 'Yellow' } else { 'Green' })

    if ($stats.FoldersStuck.Count -gt 0) {
        Write-Host ''
        Write-Host 'Folders renamed or moved on SharePoint that could not be moved here (usually another program has them open):' -ForegroundColor Yellow
        foreach ($stuck in $stats.FoldersStuck) { Write-Host "  - $stuck" -ForegroundColor Yellow }
        Write-Host 'Their files are backed up under the old location; the next run tries again.' -ForegroundColor Yellow
    } elseif (-not $result.Complete) {
        Write-Host 'The listing from SharePoint stopped early. What was listed has been backed up; the next run repeats the listing.' -ForegroundColor Yellow
    }
    if ($result.Pending.Count -gt 0) {
        Write-Host ''
        Write-Host 'Failed files (retried on every run):' -ForegroundColor Yellow
        $shown = 0
        foreach ($failure in $result.Pending.Values) {
            if (++$shown -gt 50) { Write-Host "  ... and $($result.Pending.Count - 50) more" -ForegroundColor Yellow; break }
            $persistent = if ($failure.Runs -ge $script:PERSISTENT_AFTER) { " [PERSISTENT FAILURE: $($failure.Runs) runs]" } else { '' }
            Write-Host "  - $($failure.Name): $($failure.Error)$persistent" -ForegroundColor Yellow
        }
    }
}

function Invoke-LibraryVerifyCommand {
    <#
    .SYNOPSIS
        Check the backup against its index: every file must exist with the
        recorded size, and --sample percent of them (default 100) are re-hashed.
        With --repair, the files that fail are queued so that the next backup
        run downloads them again.
    #>
    [CmdletBinding()]
    param([hashtable]$Opts)

    $outDir = $Opts['out']
    if ([string]::IsNullOrWhiteSpace($outDir)) { throw '--out is required for the verify command.' }
    $outDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($outDir)
    $sample = [double]($Opts['sample'] ?? 100)
    $repair = [bool]$Opts['repair']
    $inUse  = "index.jsonl in $outDir is in use: a backup of this library is running. Run verify once it has finished."

    if (-not (Test-Path -LiteralPath (Join-Path $outDir 'index.jsonl'))) {
        Write-Error "index.jsonl not found in $outDir. Run a backup with this version first."
        $script:ExitCode = 1
        return
    }

    try { $index = Open-LibraryIndex -OutDir $outDir -WithHashes } catch [System.IO.IOException] { throw $inUse }
    $filesRoot = Join-Path $outDir 'files'
    $missing = 0; $sizeMismatch = 0; $hashMismatch = 0; $hashed = 0; $noHash = 0
    $damaged = 0

    if ($repair) {
        Assert-FileWritable -Path $index.Path
        # Hold the index for the whole check, which can take days: a backup
        # that starts meanwhile fails at once, instead of colliding with this.
        try { Open-IndexWriter -Index $index } catch [System.IO.IOException] { throw $inUse }
    }

    try {
        foreach ($pair in $index.Files.GetEnumerator()) {
            $record  = $pair.Value
            $relPath = Get-IndexFilePath -Index $index -Record $record
            $name    = $relPath ?? $record[$script:F_NAME]
            $path    = if ($null -ne $relPath) { Join-Path $filesRoot $relPath } else { $null }
            $problem = $null
            if (-not $path -or -not [System.IO.File]::Exists($path)) {
                Write-Host "MISSING: $name" -ForegroundColor Red
                $missing++
                $problem = 'missing'
            } elseif ([System.IO.FileInfo]::new($path).Length -ne $record[$script:F_SIZE]) {
                Write-Host "SIZE MISMATCH: $name" -ForegroundColor Yellow
                $sizeMismatch++
                $problem = 'size mismatch'
            } elseif ($sample -lt 100 -and (Get-Random -Minimum 0.0 -Maximum 100.0) -ge $sample) {
                continue
            } elseif (-not $record[$script:F_SHA256]) {
                $noHash++
            } else {
                $hashed++
                if ((Get-FileSHA256 -Path $path) -ne $record[$script:F_SHA256]) {
                    Write-Host "HASH MISMATCH: $name" -ForegroundColor Yellow
                    $hashMismatch++
                    $problem = 'hash mismatch'
                }
            }
            if (-not $problem) { continue }

            $damaged++
            # A pending failure is retried at the start of every backup run, and a
            # retry always downloads: that is all a repair needs.  Recorded as
            # found, so an interrupted check keeps what it has queued.
            if ($repair -and -not $index.Failed.ContainsKey($pair.Key)) {
                Add-IndexRecord -Index $index -Record ([ordered]@{
                    id = $pair.Key; failed = 0; error = "verify: $problem"; since = (Get-Date).ToUniversalTime().ToString('o'); name = $name
                })
            }
        }
    } finally {
        Close-LibraryIndex -Index $index
    }

    Write-Host ''
    Write-Host 'Verification complete:' -ForegroundColor Cyan
    Write-Host "  Files in index:   $($index.Files.Count)"
    Write-Host "  Missing:          $missing"
    Write-Host "  Size mismatch:    $sizeMismatch"
    Write-Host "  Hashes checked:   $hashed"
    Write-Host "  Hash mismatch:    $hashMismatch"
    if ($noHash -gt 0) { Write-Host "  No hash recorded: $noHash (taken over from an earlier backup without one)" }
    if ($damaged -gt 0) {
        if ($repair) { Write-Host "  Queued for repair: $damaged (the next backup run downloads them again)" -ForegroundColor Cyan }
        else         { Write-Host '  To repair them, run verify again with --repair, then run a backup.' -ForegroundColor Cyan }
    }

    $script:ExitCode = if ($missing -gt 0 -or $sizeMismatch -gt 0 -or $hashMismatch -gt 0) { 2 } else { 0 }
}

function Invoke-LibraryDiagnoseCommand {
    [CmdletBinding()]
    param([hashtable]$Opts)

    Write-Host ''
    Write-Host '=== Document Library Backup Diagnostic ===' -ForegroundColor Cyan
    Write-Host ''

    # 1) Credentials
    if (-not (Show-AuthDiagnostic)) { return }

    # 2) Token
    Write-Host '2. Token acquisition' -ForegroundColor Yellow
    try {
        $token = Get-GraphToken
        Write-Host '   OK: Token acquired successfully' -ForegroundColor Green
    } catch {
        Write-Host "   FAIL: $($_.Exception.Message)" -ForegroundColor Red
        return
    }
    Write-Host ''

    # 3) JWT
    Write-Host '3. JWT token claims' -ForegroundColor Yellow
    $diag = Show-TokenDiagnostic -Token $token
    Write-Host ''

    # 4) Graph API
    Write-Host '4. Graph API connectivity tests' -ForegroundColor Yellow
    Show-GraphConnectivityTests
    Write-Host ''

    # 5) Site-specific tests
    $siteUrl = $Opts['url']
    if ($siteUrl) {
        Write-Host '5. Site-specific tests' -ForegroundColor Yellow
        try {
            $site = Resolve-SiteFromUrl -Url $siteUrl
            $siteId = Get-SafeProp $site 'id'
            $siteName = Get-SafeProp $site 'displayName'
            Write-Host "   Site resolved: $siteName (id=$siteId)" -ForegroundColor Green

            try {
                $drives = Get-SiteDocumentLibraries -SiteId $siteId
                Write-Host "   Document libraries found: $($drives.Count)" -ForegroundColor Green
                foreach ($d in $drives) {
                    $dName = Get-SafeProp $d 'name'
                    $dId   = Get-SafeProp $d 'id'
                    $dType = Get-SafeProp $d 'driveType'
                    Write-Host "     - $dName (id=$dId, type=$dType)" -ForegroundColor DarkGray
                }
            } catch {
                Write-Host "   Drive enumeration: FAIL — $($_.Exception.Message)" -ForegroundColor Red
            }

            # Try listing root of first drive
            if ($drives.Count -gt 0) {
                $testDrive = $drives[0]
                $testDriveId = Get-SafeProp $testDrive 'id'
                $testDriveName = Get-SafeProp $testDrive 'name'
                Write-Host ''
                Write-Host "   Testing file enumeration on '$testDriveName'..." -ForegroundColor Yellow
                try {
                    $testUri = "$($script:GRAPH_BASE)/drives/$testDriveId/root/children?`$select=id,name,size,file,folder&`$top=5"
                    $testResp = Invoke-GraphRequest -Uri $testUri -DriveId $testDriveId
                    $testItems = @()
                    if (Test-SafeProp $testResp 'value') { $testItems = @($testResp.value) }
                    Write-Host "   Root children (first 5): $($testItems.Count) item(s)" -ForegroundColor Green
                    foreach ($ti in $testItems) {
                        $tiName = Get-SafeProp $ti 'name'
                        $isFolder = Test-SafeProp $ti 'folder'
                        $tiSize = Get-SafeProp $ti 'size'
                        $type = if ($isFolder) { 'folder' } else { 'file' }
                        Write-Host "     - $tiName ($type$(if (-not $isFolder) { ", $tiSize bytes" }))" -ForegroundColor DarkGray
                    }
                } catch {
                    Write-Host "   File enumeration: FAIL — $($_.Exception.Message)" -ForegroundColor Red
                }
            }
        } catch {
            Write-Host "   Site resolution: FAIL — $($_.Exception.Message)" -ForegroundColor Red
        }
    }

    Write-Host ''
    Write-Host '=== Diagnostic complete ===' -ForegroundColor Cyan
    Write-Host ''
}

# ─────────────────────────────────────────────────────────────────────────────
# Usage & Entry Point
# ─────────────────────────────────────────────────────────────────────────────
function Show-LibraryUsage {
    $usage = @"
$($script:TOOL_NAME) — SharePoint Document Library Backup

USAGE:
  pwsh ./spbackup.ps1 library backup --url "<URL>" --library "<name>" --out "<dir>" [OPTIONS]
  pwsh ./spbackup.ps1 library enumerate --url "<URL>"
  pwsh ./spbackup.ps1 library discover [--as-config]
  pwsh ./spbackup.ps1 library verify --out "<dir>" [--sample <percent>] [--repair]
  pwsh ./spbackup.ps1 library diagnose [--url "<URL>"] [--verbose]

  Or via the unified entry point:
  pwsh ./spbackup.ps1 library backup --url "<URL>" --library "<name>" --out "<dir>"

COMMANDS:
  backup      Mirror a document library to <dir>/files
  enumerate   List the document libraries in one SharePoint site
  discover    List every site, subsite and library the app can see (needs Sites.Read.All).
              --as-config prints them as jobs:  discover --as-config > backup-config-auto.psd1
  verify      Check the backup against its index.  --repair queues the files
              that fail, so the next backup downloads them again
  diagnose    Check auth, decode JWT, test Graph API access
  help        Show this usage information

BACKUP OPTIONS:
  --url <URL>           SharePoint site URL (required)
  --library <name>      Document library display name (required unless --library-id)
  --library-id <id>     Drive GUID (alternative to --library)
  --out <dir>           Output directory (required)
  --concurrency <N>     Parallel downloads, 1-16 (default: 4)
  --retain-days <N>     Days to keep archived versions and deleted files
                        (default: $($script:DEFAULT_RETAIN_DAYS); 0 = keep forever)
  --since <ISO date>    Only files modified after this date
  --state <path>        State file path (default: <out>/.state.json)
  --force               Re-download everything
  --dry-run             Report what a run would do; write nothing
  --verbose             Per-event console output

VERIFY OPTIONS:
  --sample <percent>    Re-hash only this share of files (existence and size
                        are always checked for all of them)

ENVIRONMENT VARIABLES (required):
  TENANT_ID             Entra tenant ID
  CLIENT_ID             App registration client ID

CERTIFICATE (one of the following):
  CERT_THUMBPRINT       Certificate in the current user's store (recommended on Windows)
  CERT_PATH             Path to a .pfx file (default: ./certs/spbackup.pfx)
  CERT_PASSWORD         Password for the .pfx (if any)
"@
    Write-Host $usage
}

function Main {
    [CmdletBinding()]
    param([string[]]$RawArgs)

    $parsed  = Parse-Arguments -RawArgs $RawArgs
    $command = $parsed.Command
    $opts    = $parsed.Options

    $script:VerboseOutput = [bool]$opts['verbose']

    switch ($command) {
        'enumerate' { Invoke-LibraryEnumerateCommand -Opts $opts }
        'libraries' { Invoke-LibraryEnumerateCommand -Opts $opts }   # alias
        'discover'  { Invoke-LibraryDiscoverCommand -Opts $opts }
        'backup'    { Invoke-LibraryBackupCommand -Opts $opts }
        'verify'    { Invoke-LibraryVerifyCommand -Opts $opts }
        'diagnose'  { Invoke-LibraryDiagnoseCommand -Opts $opts }
        'help'      { Show-LibraryUsage }
        default {
            Write-Error "Unknown command: $command"
            Show-LibraryUsage
            exit 1
        }
    }
}

# Run when invoked directly (not dot-sourced)
if ($MyInvocation.InvocationName -ne '.') {
    Main -RawArgs $args
    exit $script:ExitCode
}
