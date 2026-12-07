# ─────────────────────────────────────────────────────────────────────────────
# GraphApi.ps1 — HTTP wrappers for Microsoft Graph & SharePoint REST APIs
# ─────────────────────────────────────────────────────────────────────────────
# Provides:
#   Invoke-GraphRequest       — Graph API call with retry / throttle handling
#   Save-GraphFile            — single-pass download that hashes while writing
#   Invoke-SharePointRequest  — SharePoint REST API call with retry / throttle
#
# Retry policy (Get-RetryDelay), shared by all of them:
#   429, 503, 504 and network errors — up to $script:MAX_RETRIES attempts
#   500, 502 and caller-supplied codes — up to 3 attempts
# A throttled response (429/503 with Retry-After) also pauses every other
# request until the Retry-After has passed, including those of the library
# backup's download workers, which share $script:Throttle.
# ─────────────────────────────────────────────────────────────────────────────

$script:RETRY_STATUS_CODES       = @(0, 429, 503, 504)
$script:SHORT_RETRY_STATUS_CODES = @(500, 502)
$script:DOWNLOAD_STALL_SECONDS   = 120
$script:HttpClient               = $null
if (-not (Get-Variable -Name Throttle -Scope Script -ErrorAction SilentlyContinue)) {
    $script:Throttle = [hashtable]::Synchronized(@{ PauseUntil = [datetime]::MinValue })
}

function Wait-GraphThrottle {
    <# Sleep until any pause set by a throttled request has passed. #>
    $wait = ($script:Throttle.PauseUntil - [datetime]::UtcNow).TotalSeconds
    if ($wait -gt 0) { Start-Sleep -Seconds ([math]::Ceiling($wait)) }
}

function Get-HttpStatusCode {
    <# HTTP status of a failed web cmdlet call (pass the ErrorRecord), or 0 for a network-level failure. #>
    param($ErrorRecord)
    $exception = $ErrorRecord.Exception
    if ($exception.PSObject.Properties['Response'] -and $exception.Response) { return [int]$exception.Response.StatusCode }
    return 0
}

function Get-RetryAfterSeconds {
    <# Read Retry-After from an HttpResponseMessage, in either its seconds or HTTP-date form.  0 if absent. #>
    param([object]$Response)
    if (-not $Response -or -not $Response.Headers.RetryAfter) { return 0 }
    $retryAfter = $Response.Headers.RetryAfter
    if ($null -ne $retryAfter.Delta) { return [int][math]::Ceiling($retryAfter.Delta.TotalSeconds) }
    if ($null -ne $retryAfter.Date) {
        return [int][math]::Max(0, [math]::Ceiling(($retryAfter.Date - [DateTimeOffset]::UtcNow).TotalSeconds))
    }
    return 0
}

function Get-RetryDelay {
    <#
    .SYNOPSIS
        Decide whether a failed request is retried.  Returns the seconds to
        wait first, or -1 when the caller should give up.
    .PARAMETER StatusCode
        HTTP status, or 0 for a network-level failure.
    .PARAMETER Attempt
        The attempt that just failed (1-based).
    #>
    param(
        [int]$StatusCode,
        [int]$Attempt,
        [int]$RetryAfter = 0,
        [int[]]$ExtraRetryStatusCodes = @()
    )
    $maxAttempts = if ($StatusCode -in $script:RETRY_STATUS_CODES) {
        $script:MAX_RETRIES
    } elseif ($StatusCode -in $script:SHORT_RETRY_STATUS_CODES -or $StatusCode -in $ExtraRetryStatusCodes) {
        [math]::Min(3, $script:MAX_RETRIES)
    } else {
        0
    }
    if ($Attempt -ge $maxAttempts) { return -1 }

    if ($RetryAfter -gt 0 -and $StatusCode -in 429, 503) {
        $until = [datetime]::UtcNow.AddSeconds($RetryAfter)
        if ($until -gt $script:Throttle.PauseUntil) { $script:Throttle.PauseUntil = $until }
    }
    # Network-level errors get a longer minimum backoff (SharePoint connection throttling)
    if ($StatusCode -eq 0 -and $RetryAfter -lt 10) { $RetryAfter = 10 }
    return [math]::Max($RetryAfter, [math]::Pow(2, $Attempt) + (Get-Random -Minimum 0.0 -Maximum 1.0))
}

function Get-HttpClient {
    <# One HttpClient per runspace, used by Save-GraphFile. #>
    if (-not $script:HttpClient) {
        $client = [System.Net.Http.HttpClient]::new()
        # Requests set their own limits: Save-GraphFile aborts on a stall, not on total time.
        $client.Timeout = [System.Threading.Timeout]::InfiniteTimeSpan
        [void]$client.DefaultRequestHeaders.TryAddWithoutValidation('User-Agent', $script:USER_AGENT)
        $script:HttpClient = $client
    }
    return $script:HttpClient
}

function Invoke-GraphRequest {
    [CmdletBinding()]
    param(
        [string]$Uri,
        [string]$Method     = 'GET',
        [object]$Body       = $null,
        [string]$ContentType = 'application/json',
        [switch]$Raw,
        [string]$OutFile    = '',
        [string]$SiteId     = '',
        [string]$ListId     = '',
        [string]$DriveId    = '',
        [string]$ItemId     = '',
        [int[]]$ExtraRetryStatusCodes = @()
    )
    $attempt = 0
    while ($true) {
        $attempt++
        Wait-GraphThrottle
        $token = Get-GraphToken

        $headers = @{ Authorization = "Bearer $token" }

        $params = @{
            Uri             = $Uri
            Method          = $Method
            Headers         = $headers
            UserAgent       = $script:USER_AGENT
            ErrorAction     = 'Stop'
        }
        if ($Body) {
            if ($Body -is [string]) {
                $params['Body'] = $Body
            } else {
                $params['Body'] = ($Body | ConvertTo-Json -Depth 10)
            }
            $params['ContentType'] = $ContentType
        }
        if ($OutFile -ne '') {
            $params['OutFile'] = $OutFile
        }

        try {
            if ($Raw) {
                $response = Invoke-WebRequest @params -UseBasicParsing
                if ($OutFile -ne '') {
                    Write-LogJsonl -Level 'DEBUG' -Event 'graph_download' -Url $Uri `
                        -SiteId $SiteId -ListId $ListId -DriveId $DriveId -ItemId $ItemId `
                        -Attempt $attempt -StatusCode 200 -Message "Downloaded to $OutFile"
                    return $true
                }
                return $response
            } else {
                $response = Invoke-RestMethod @params
                Write-LogJsonl -Level 'DEBUG' -Event 'graph_request' -Url $Uri `
                    -SiteId $SiteId -ListId $ListId -DriveId $DriveId -ItemId $ItemId `
                    -Attempt $attempt -StatusCode 200 -Message 'OK'
                return $response
            }
        } catch {
            $ex = $_.Exception
            $statusCode = 0
            $retryAfter = 0
            $errorBody  = ''

            if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
                $errorBody = $_.ErrorDetails.Message
            }

            if ($ex.PSObject.Properties['Response'] -and $ex.Response) {
                $statusCode = [int]$ex.Response.StatusCode
                $retryAfter = Get-RetryAfterSeconds $ex.Response
            }

            # Parse Graph error code from response body
            $graphErrorCode = ''
            $graphErrorMsg  = ''
            if ($errorBody) {
                try {
                    $errObj = $errorBody | ConvertFrom-Json
                    $errInner = Get-SafeProp $errObj 'error'
                    if ($errInner) {
                        $graphErrorCode = Get-SafeProp $errInner 'code'
                        $graphErrorMsg  = Get-SafeProp $errInner 'message'
                    }
                } catch {}
            }

            $displayMsg = $ex.Message
            if ($script:CachedToken) { $displayMsg = $displayMsg.Replace($script:CachedToken, '***') }
            $displayMsg = Get-ConciseErrorMessage $displayMsg
            if ($graphErrorCode) {
                $graphErrorMsg = Get-ConciseErrorMessage $graphErrorMsg
                $displayMsg += " [Graph error: $graphErrorCode — $graphErrorMsg]"
            }

            $delay = Get-RetryDelay -StatusCode $statusCode -Attempt $attempt -RetryAfter $retryAfter `
                -ExtraRetryStatusCodes $ExtraRetryStatusCodes

            Write-LogJsonl -Level $(if ($delay -ge 0) { 'WARN' } else { 'ERROR' }) `
                           -Event 'graph_error' -Url $Uri `
                           -SiteId $SiteId -ListId $ListId -DriveId $DriveId -ItemId $ItemId `
                           -Attempt $attempt -StatusCode $statusCode `
                           -Message $displayMsg

            if ($delay -ge 0) {
                Write-LogJsonl -Level 'INFO' -Event 'retry_wait' -Url $Uri -Attempt $attempt -Message "Waiting ${delay}s before retry"
                Start-Sleep -Seconds $delay
                continue
            }

            throw
        }
    }
}

function Save-GraphFile {
    <#
    .SYNOPSIS
        Download a Graph URL to a file in a single pass, hashing while writing.
    .DESCRIPTION
        <Path> should be a temporary location: it is overwritten, and removed
        again if the download fails, so the caller moves it into place only
        after a successful return.
        Throttling, server and network errors are retried (see Get-RetryDelay).
        A 404 is retried twice, 3 s apart, because Graph can briefly 404 on an
        item it has just listed.  A download that receives no data for
        $script:DOWNLOAD_STALL_SECONDS is aborted and retried.
    .OUTPUTS
        Hashtable.  Success: Ok = $true, Size, Sha256.
        Failure: Ok = $false, StatusCode (0 = network error), Error, and
        DiskFull = $true when the local volume ran out of space.
    #>
    param(
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][string]$Path
    )

    for ($attempt = 1; ; $attempt++) {
        Wait-GraphThrottle
        $statusCode = 0
        $retryAfter = 0
        $errMsg     = ''
        $saved      = $null
        $response   = $null
        $cancel     = [System.Threading.CancellationTokenSource]::new()
        try {
            $request = [System.Net.Http.HttpRequestMessage]::new('GET', $Uri)
            $request.Headers.Authorization =
                [System.Net.Http.Headers.AuthenticationHeaderValue]::new('Bearer', (Get-GraphToken))
            # This limit covers the wait for response headers only.
            $cancel.CancelAfter([timespan]::FromSeconds($script:DOWNLOAD_STALL_SECONDS))
            $response = (Get-HttpClient).SendAsync($request, 'ResponseHeadersRead', $cancel.Token).GetAwaiter().GetResult()
            $statusCode = [int]$response.StatusCode
            if ($response.IsSuccessStatusCode) {
                $cancel.CancelAfter([System.Threading.Timeout]::InfiniteTimeSpan)
                $saved = Copy-ResponseToFile -Response $response -Path $Path -Cancel $cancel
            } else {
                $retryAfter = Get-RetryAfterSeconds $response
                $errMsg     = "HTTP $statusCode ($($response.ReasonPhrase))"
            }
        } catch {
            $inner = $_.Exception.GetBaseException()
            $errMsg = $inner.Message
            if ($inner -is [System.OperationCanceledException]) { $errMsg = "No data for $($script:DOWNLOAD_STALL_SECONDS)s; download aborted" }
            # ERROR_DISK_FULL / ENOSPC: retrying cannot help
            if (($inner.HResult -band 0xFFFF) -in 0x70, 0x27 -or $inner.Message -match 'No space left|not enough space') {
                Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
                return @{ Ok = $false; StatusCode = 0; Error = "Disk full: $errMsg"; DiskFull = $true }
            }
            $statusCode = 0
        } finally {
            if ($response) { $response.Dispose() }
            $cancel.Dispose()
        }

        if ($saved) {
            return @{ Ok = $true; Size = $saved.Size; Sha256 = $saved.Sha256 }
        }
        Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue

        $delay = if ($statusCode -eq 404 -and $attempt -lt 3) { 3 }
                 else { Get-RetryDelay -StatusCode $statusCode -Attempt $attempt -RetryAfter $retryAfter }
        if ($delay -lt 0) {
            return @{ Ok = $false; StatusCode = $statusCode; Error = $errMsg }
        }
        Write-LogJsonl -Level 'WARN' -Event 'download_retry' -Url $Uri -Attempt $attempt -StatusCode $statusCode `
            -Message "$errMsg; retrying in ${delay}s"
        Start-Sleep -Seconds $delay
    }
}

function Copy-ResponseToFile {
    <#
    .SYNOPSIS
        Stream a response body to a file, computing its SHA-256 on the way
        through.  Cancels (so the copy throws) when no bytes arrive for
        $script:DOWNLOAD_STALL_SECONDS.  Returns @{ Size; Sha256 }.
    #>
    param(
        [System.Net.Http.HttpResponseMessage]$Response,
        [string]$Path,
        [System.Threading.CancellationTokenSource]$Cancel
    )
    $source  = $Response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
    $sha     = [System.Security.Cryptography.SHA256]::Create()
    $file    = [System.IO.FileStream]::new($Path, 'Create', 'Write', 'None', 1MB)
    # A hash algorithm used as a CryptoStream transform passes the data
    # through unchanged, so everything written here lands in $file.
    $hashing = [System.Security.Cryptography.CryptoStream]::new($file, $sha, 'Write')
    try {
        $copy     = $source.CopyToAsync($hashing, 1MB, $Cancel.Token)
        $lastSize = -1L
        $idle     = 0
        while (-not $copy.Wait(5000)) {
            if ($file.Position -ne $lastSize) { $lastSize = $file.Position; $idle = 0 } else { $idle += 5 }
            if ($idle -ge $script:DOWNLOAD_STALL_SECONDS) { $Cancel.Cancel() }
        }
        $hashing.FlushFinalBlock()
        return @{
            Size   = $file.Length
            Sha256 = [BitConverter]::ToString($sha.Hash).Replace('-', '').ToLowerInvariant()
        }
    } finally {
        $hashing.Dispose()
        $file.Dispose()
        $sha.Dispose()
        $source.Dispose()
    }
}

function Invoke-SharePointRequest {
    <#
    .SYNOPSIS
        Call a SharePoint REST API endpoint with retry logic.
        Requires a certificate-based SharePoint token (Get-SharePointToken).
    #>
    [CmdletBinding()]
    param(
        [string]$Uri,
        [string]$Method  = 'GET',
        [string]$OutFile = '',
        [string]$SiteId  = '',
        [string]$ListId  = '',
        [string]$ItemId  = ''
    )
    $attempt = 0
    while ($true) {
        $attempt++
        $spToken = Get-SharePointToken
        if (-not $spToken) { throw 'No SharePoint token available.' }

        $headers = @{
            Authorization = "Bearer $spToken"
            Accept        = 'application/json;odata=nometadata'
        }

        try {
            $params = @{
                Uri             = $Uri
                Method          = $Method
                Headers         = $headers
                UseBasicParsing = $true
                UserAgent       = $script:USER_AGENT
                ErrorAction     = 'Stop'
            }
            if ($OutFile) { $params['OutFile'] = $OutFile }

            if ($OutFile) {
                # Use Invoke-WebRequest for binary file downloads to avoid
                # Invoke-RestMethod attempting XML/JSON deserialization.
                Invoke-WebRequest @params | Out-Null
                Write-LogJsonl -Level 'DEBUG' -Event 'sp_download' -Url $Uri -Message "Downloaded to $OutFile"
                return $true
            }

            $response = Invoke-RestMethod @params
            Write-LogJsonl -Level 'DEBUG' -Event 'sp_request' -Url $Uri -Message 'OK'
            return $response
        } catch {
            $statusCode = Get-HttpStatusCode $_   # 0 for a connection error, which has no response

            if ($statusCode -eq 429 -or $statusCode -ge 500 -or $statusCode -eq 0) {
                if ($attempt -ge $script:MAX_RETRIES) { throw }
                $retryAfter = 2 * [math]::Pow(2, $attempt - 1)
                # Network-level errors get a longer minimum backoff
                if ($statusCode -eq 0 -and $retryAfter -lt 10) { $retryAfter = 10 }
                $serverDelay = if ($statusCode) { Get-RetryAfterSeconds $_.Exception.Response } else { 0 }
                if ($serverDelay -gt 0) { $retryAfter = $serverDelay }
                $label = if ($statusCode -eq 0) { 'connection error' } else { "HTTP $statusCode" }
                Write-LogJsonl -Level 'WARN' -Event 'sp_throttle' -Url $Uri -Message "$label — retrying in ${retryAfter}s (attempt $attempt)"
                Start-Sleep -Seconds $retryAfter
                continue
            }

            $conciseErr = Get-ConciseErrorMessage $_.Exception.Message
            Write-LogJsonl -Level 'ERROR' -Event 'sp_error' -Url $Uri -SiteId $SiteId -ListId $ListId -ItemId $ItemId -Message $conciseErr
            throw
        }
    }
}
