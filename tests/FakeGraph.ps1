# ─────────────────────────────────────────────────────────────────────────────
# FakeGraph.ps1 — a local stand-in for the Graph drive API, for tests
# ─────────────────────────────────────────────────────────────────────────────
# Serves one site with one drive ("D") over http://127.0.0.1:<port>/v1.0:
# site and drive lookup, plus the three endpoints the sync engine uses
# (root/delta, items/{id} and items/{id}/content).  Tests change the drive with Set-FakeItem /
# Remove-FakeItem and steer failures through the $World settings below.
# ─────────────────────────────────────────────────────────────────────────────

$script:FAKE_SERVER_SCRIPT = @'
param($World)

function Get-FolderPath($id) {
    $segments = @()
    while ($id -and $id -ne 'ROOT') { $segments = ,$World.Items[$id].name + $segments; $id = $World.Items[$id].parentId }
    return ($segments -join '/')
}
function Get-ItemJson($item) {
    if ($item.deleted) { return @{ id = $item.id; deleted = @{ state = 'deleted' } } }
    $json = @{
        id                   = $item.id
        name                 = $item.name
        eTag                 = "`"{$($item.id)},$($item.version)`""
        lastModifiedDateTime = $item.modified
    }
    if ($item.id -eq 'ROOT') { $json.root = @{}; $json.folder = @{ childCount = 0 }; $json.parentReference = @{ driveId = 'D' }; return $json }
    $json.parentReference = @{ driveId = 'D'; id = $item.parentId }
    if (-not $World.OmitPaths) {
        $folderPath = Get-FolderPath $item.parentId
        $json.parentReference.path = '/drives/D/root:' + $(if ($folderPath) { "/$folderPath" })
    }
    if ($item.folder) { $json.folder = @{ childCount = 0 } }
    else { $json.file = @{ mimeType = 'application/octet-stream' }; $json.size = $(if ($null -ne $item.listedSize) { $item.listedSize } else { $item.content.Length }) }
    return $json
}

while ($World.Listener.IsListening) {
    # Poll, so the loop notices the listener being stopped (a blocking
    # GetContext is not reliably interrupted by Stop on every platform).
    try {
        $accept = $World.Listener.GetContextAsync()
        while (-not $accept.Wait(200)) { if (-not $World.Listener.IsListening) { return } }
        $context = $accept.Result
    } catch { break }
    $request  = $context.Request
    $response = $context.Response
    try {
        $path  = $request.Url.AbsolutePath
        $query = [System.Web.HttpUtility]::ParseQueryString($request.Url.Query)
        [void]$World.Requests.Add("$($request.HttpMethod) $($request.Url.PathAndQuery)")
        $status = 200; $body = $null; $bytes = $null

        if ($path -match '/drives/D/root/delta$') {
            $World.DeltaRequests++
            $token = $query['token']
            $skip  = [int]($query['skip'] ?? 0)
            if ($World.FailDeltaOnRequest -eq $World.DeltaRequests) {
                $status = 400; $body = @{ error = @{ code = 'badRequest'; message = 'injected delta failure' } }
            } elseif ($token -and $World.GoneTokens.Contains($token)) {
                $status = 410; $body = @{ error = @{ code = 'resyncRequired'; message = 'token expired' } }
            } else {
                $upto = [int]($query['upto'] ?? $World.Log.Count)
                $ids  = if ($token) {
                    $changed = @($World.Log)[([int]$token)..($upto - 1)]
                    if ([int]$token -ge $upto) { @() } else { @($changed | Select-Object -Unique) }
                } else {
                    @($World.Order | Where-Object { -not $World.Items[$_].deleted })
                }
                $ids   = @($ids | Where-Object { $_ -notin $World.HideFromDelta })
                $page  = @($ids | Select-Object -Skip $skip -First $World.PageSize)
                $body  = @{ value = @($page | ForEach-Object { Get-ItemJson $World.Items[$_] }) }
                $base  = "$($World.BaseUrl)/v1.0/drives/D/root/delta"
                if ($skip + $World.PageSize -lt $ids.Count) {
                    $body['@odata.nextLink'] = "${base}?token=$token&skip=$($skip + $World.PageSize)&upto=$upto"
                } else {
                    $body['@odata.deltaLink'] = "${base}?token=$upto"
                }
            }
        } elseif ($path -match '/drives/D/items/([^/]+)/content$') {
            $item = $World.Items[$Matches[1]]
            $fail = $World.Fail[$Matches[1]]
            if ($fail -and $fail.Times -ne 0) {
                if ($fail.Times -gt 0) { $fail.Times-- }
                $status = $fail.Status
                if ($fail.RetryAfter) { $response.Headers.Add('Retry-After', [string]$fail.RetryAfter) }
                $body = @{ error = @{ code = 'injected'; message = 'injected content failure' } }
            } elseif (-not $item -or $item.deleted -or $item.folder) {
                $status = 404; $body = @{ error = @{ code = 'itemNotFound'; message = 'not found' } }
            } else {
                [System.Threading.Monitor]::Enter($World.SyncRoot)
                try { $World.InFlight++; if ($World.InFlight -gt $World.MaxInFlight) { $World.MaxInFlight = $World.InFlight } }
                finally { [System.Threading.Monitor]::Exit($World.SyncRoot) }
                try {
                    if ($World.ContentDelayMs) { Start-Sleep -Milliseconds $World.ContentDelayMs }
                    $bytes = $item.content
                    if ($World.StallOnce.Contains($item.id)) {
                        # Send the headers and half the body, then go quiet.
                        [void]$World.StallOnce.Remove($item.id)
                        $response.ContentLength64 = $bytes.Length
                        $response.OutputStream.Write($bytes, 0, [int]($bytes.Length / 2))
                        $response.OutputStream.Flush()
                        Start-Sleep -Seconds 20
                        $response.Abort()
                        continue
                    }
                } finally {
                    [System.Threading.Monitor]::Enter($World.SyncRoot)
                    try { $World.InFlight-- } finally { [System.Threading.Monitor]::Exit($World.SyncRoot) }
                }
            }
        } elseif ($path -match '/drives/D/items/([^/]+)$') {
            $item = $World.Items[$Matches[1]]
            if (-not $item -or $item.deleted) { $status = 404; $body = @{ error = @{ code = 'itemNotFound'; message = 'not found' } } }
            else { $body = Get-ItemJson $item }
        } elseif ($path -match '/v1\.0/sites/getAllSites$') {
            $body = @{ value = @($World.Sites) }
        } elseif ($path -match '/v1\.0/sites/([^/]+)/drive$') {
            $body = @{ quota = @{ used = $World.SiteUsed[$Matches[1]] } }
        } elseif ($path -match '/v1\.0/sites/([^/]+)/sites$') {
            $body = @{ value = @(if ($World.Subsites.ContainsKey($Matches[1])) { $World.Subsites[$Matches[1]] }) }
        } elseif ($path -match '/v1\.0/sites/[^/]+:/') {
            $body = @{ id = 'SITE'; displayName = 'Team'; name = 'Team'; webUrl = 'https://contoso.sharepoint.com/sites/Team' }
        } elseif ($path -match '/v1\.0/sites/[^/:]+$') {
            $body = @{ id = 'ROOT'; displayName = ''; name = ''; webUrl = 'https://contoso.sharepoint.com' }
        } elseif ($path -match '/v1\.0/sites/([^/]+)/drives$') {
            $body = if ($World.SiteDrives.ContainsKey($Matches[1])) { @{ value = @($World.SiteDrives[$Matches[1]]) } }
                    else { @{ value = @(@{ id = 'D'; name = 'Documents'; driveType = 'documentLibrary'; webUrl = 'https://contoso.sharepoint.com/sites/Team/Shared%20Documents' }) } }
        } else {
            $status = 404; $body = @{ error = @{ code = 'notFound'; message = "no route for $path" } }
        }

        $response.StatusCode = $status
        if ($null -eq $bytes) {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes(($body | ConvertTo-Json -Depth 8 -Compress))
            $response.ContentType = 'application/json'
        }
        $response.ContentLength64 = $bytes.Length
        $response.OutputStream.Write($bytes, 0, $bytes.Length)
        $response.Close()
    } catch {
        [void]$World.ServerErrors.Add($_.ToString())
        try { $response.Abort() } catch { }
    }
}
'@

function New-FakeGraph {
    <#
    .SYNOPSIS
        Start the fake and return its $World: Items / Order / Log hold the
        drive and its change history; the rest are knobs and counters.
    #>
    $probe = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
    $probe.Start(); $port = $probe.LocalEndpoint.Port; $probe.Stop()

    $world = [hashtable]::Synchronized(@{
        BaseUrl            = "http://127.0.0.1:$port"
        Items              = [hashtable]::Synchronized(@{})
        Order              = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        Log                = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        Requests           = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        ServerErrors       = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        Fail               = [hashtable]::Synchronized(@{})   # id -> @{ Status; Times (-1 = always); RetryAfter }
        StallOnce          = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        GoneTokens         = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        HideFromDelta      = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        Sites              = @()                               # what getAllSites returns
        SiteUsed           = [hashtable]::Synchronized(@{})    # site id -> bytes used
        Subsites           = [hashtable]::Synchronized(@{})    # site id -> its direct subsites
        SiteDrives         = [hashtable]::Synchronized(@{})    # site id -> its libraries (default: one, 'Documents')
        PageSize           = 3
        OmitPaths          = $true     # as SharePoint may: no parentReference.path
        ContentDelayMs     = 0
        FailDeltaOnRequest = 0         # nth delta request returns 400
        DeltaRequests      = 0
        InFlight           = 0
        MaxInFlight        = 0
        Listener           = [System.Net.HttpListener]::new()
        Servers            = @()
    })
    $world.Listener.Prefixes.Add("$($world.BaseUrl)/")
    $world.Listener.Start()
    $world.Servers = @(1..6 | ForEach-Object {
        $ps = [powershell]::Create()
        [void]$ps.AddScript($script:FAKE_SERVER_SCRIPT).AddArgument($world)
        @{ PS = $ps; Handle = $ps.BeginInvoke() }
    })
    $world.Items['ROOT'] = @{ id = 'ROOT'; name = 'root'; folder = $true; parentId = $null; version = 1; modified = '2026-01-01T00:00:00Z' }
    [void]$world.Order.Add('ROOT')
    return $world
}

function Set-FakeItem {
    <# Create or change a file (-Content) or folder (-Folder).  Every call is one change in the delta feed. #>
    param($World, [string]$Id, [string]$Name, [string]$ParentId = 'ROOT', [string]$Content, [switch]$Folder)
    $item = $World.Items[$Id]
    if (-not $item) {
        $item = @{ id = $Id; version = 0; folder = [bool]$Folder; deleted = $false }
        $World.Items[$Id] = $item
        [void]$World.Order.Add($Id)
    }
    $item.version++
    $item.name     = $Name
    $item.parentId = $ParentId
    $item.modified = '2026-02-{0:00}T10:00:00Z' -f $item.version
    if (-not $Folder) { $item.content = [System.Text.Encoding]::UTF8.GetBytes($Content) }
    [void]$World.Log.Add($Id)
}

function Remove-FakeItem {
    param($World, [string]$Id)
    $World.Items[$Id].deleted = $true
    [void]$World.Log.Add($Id)
}

function Stop-FakeGraph {
    param($World)
    $World.Listener.Stop()
    foreach ($server in $World.Servers) {
        [void]$server.Handle.AsyncWaitHandle.WaitOne(2000)
        [void]$server.PS.BeginStop($null, $null)
    }
}
