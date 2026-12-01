# ─────────────────────────────────────────────────────────────────────────────
# GraphAuth.ps1 — Graph & SharePoint token acquisition (certificate only)
# ─────────────────────────────────────────────────────────────────────────────
# Provides:
#   Get-GraphToken               — app-only token for Microsoft Graph
#   Get-SharePointToken          — app-only token for the SharePoint REST API
#   Test-SharePointAccess        — quick connectivity check for the SP REST API
#   Find-Certificate             — load the signing certificate (user store or PFX)
#   Get-CertificateExpiryNotice  — warning text when the certificate is near expiry
#   Show-AuthDiagnostic          — credential summary for the diagnose commands
#   New-ClientAssertion          — build an RFC 7523 JWT client assertion
# ─────────────────────────────────────────────────────────────────────────────

$script:CERT_WARN_DAYS      = 30
$script:CertificateSource   = $null
$script:SecretWarningLogged = $false

# ── Shared helpers ────────────────────────────────────────────────────────────

function Find-Certificate {
    <#
    .SYNOPSIS
        Load the certificate that signs token requests.  Throws a clear message
        if none is configured, it has no private key, or it has expired.
    .DESCRIPTION
        Sources, in order:
          1. CERT_THUMBPRINT — a certificate in the current user's store
             (Cert:\CurrentUser\My on Windows).  Its private key can be
             non-exportable, so nothing sensitive sits on disk.
          2. CERT_PATH, else certs/spbackup.pfx — a PFX file, with
             CERT_PASSWORD if it is protected.
    .OUTPUTS
        X509Certificate2, which the caller disposes.  $script:CertificateSource
        is set to 'user store' or the PFX path.
    #>
    [CmdletBinding()]
    param()

    $thumbprint = $env:CERT_THUMBPRINT
    if ($thumbprint) {
        # Thumbprints copied from the certificate dialog carry spaces and
        # sometimes an invisible leading character.
        $thumbprint = $thumbprint -replace '[^0-9A-Fa-f]', ''
        $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
        $store.Open('ReadOnly')
        try {
            $found = $store.Certificates.Find('FindByThumbprint', $thumbprint, $false)
        } finally {
            $store.Close()
        }
        if ($found.Count -eq 0) {
            throw ("CERT_THUMBPRINT is set, but no certificate with thumbprint $thumbprint is in the current " +
                   "user's certificate store. The store is per-user: the certificate must be created or " +
                   'imported by the account that runs the backup.')
        }
        $cert   = $found[0]
        $source = 'user store'
    } else {
        $certPath = $env:CERT_PATH
        if (-not $certPath) { $certPath = Join-Path $script:ProjectRoot 'certs' 'spbackup.pfx' }
        if (-not (Test-Path -LiteralPath $certPath)) {
            throw ("No certificate found at $certPath. Set CERT_THUMBPRINT (a certificate in the user store), " +
                   'or place a PFX at certs/spbackup.pfx (CERT_PATH overrides that location).')
        }
        try {
            $cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
                $certPath, [string]$env:CERT_PASSWORD,
                [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet)
        } catch {
            throw "Failed to load certificate from ${certPath}: $($_.Exception.Message)"
        }
        $source = $certPath
    }

    $expires = $cert.NotAfter
    $problem = if (-not $cert.HasPrivateKey) {
        'has no private key'
    } elseif ($expires -lt (Get-Date)) {
        "expired on $($expires.ToString('yyyy-MM-dd'))"
    }
    if ($problem) {
        $thumb = $cert.Thumbprint
        $cert.Dispose()
        throw "Certificate $thumb ($source) $problem."
    }

    $script:CertificateSource = $source
    Write-LogJsonl -Level 'INFO' -Event 'cert_loaded' `
        -Message "Certificate $($cert.Thumbprint) from $source, expires $($expires.ToString('yyyy-MM-dd'))"
    return $cert
}

function Get-CertificateExpiryNotice {
    <#
    .SYNOPSIS
        Returns a one-line warning when the certificate expires within
        $script:CERT_WARN_DAYS days, otherwise $null.  Throws (via
        Find-Certificate) when the certificate is missing or already expired.
    #>
    [CmdletBinding()]
    param()

    $cert = Find-Certificate
    try {
        $daysLeft = [math]::Floor(($cert.NotAfter - (Get-Date)).TotalDays)
        if ($daysLeft -gt $script:CERT_WARN_DAYS) { return $null }
        return "Certificate $($cert.Thumbprint) expires in $daysLeft day(s), on $($cert.NotAfter.ToString('yyyy-MM-dd')). Renew it and upload the new public key to the app registration."
    } finally {
        $cert.Dispose()
    }
}

function Show-AuthDiagnostic {
    <#
    .SYNOPSIS
        First step of each tool's diagnose command: print the tenant, client
        and certificate in use.  Returns $false if authentication cannot work.
    #>
    [CmdletBinding()]
    param()

    Write-Host '1. Credentials' -ForegroundColor Yellow
    Write-Host "   TENANT_ID:   $(if ($env:TENANT_ID) { $env:TENANT_ID } else { '(NOT SET)' })"
    Write-Host "   CLIENT_ID:   $(if ($env:CLIENT_ID) { $env:CLIENT_ID } else { '(NOT SET)' })"
    if ($env:CLIENT_SECRET) {
        Write-Host '   CLIENT_SECRET is set but ignored: authentication is certificate-only.' -ForegroundColor DarkYellow
    }
    try {
        $cert = Find-Certificate
        $daysLeft = [math]::Floor(($cert.NotAfter - (Get-Date)).TotalDays)
        Write-Host "   Certificate: $($cert.Subject)" -ForegroundColor Green
        Write-Host "     thumbprint $($cert.Thumbprint)"
        Write-Host "     source     $($script:CertificateSource)"
        Write-Host "     expires    $($cert.NotAfter.ToString('yyyy-MM-dd')) ($daysLeft days)" `
            -ForegroundColor $(if ($daysLeft -le $script:CERT_WARN_DAYS) { 'Yellow' } else { 'Gray' })
        $cert.Dispose()
    } catch {
        Write-Host "   Certificate: FAIL — $($_.Exception.Message)" -ForegroundColor Red
        return $false
    }
    Write-Host ''
    if (-not $env:TENANT_ID -or -not $env:CLIENT_ID) {
        Write-Host '   FAIL: TENANT_ID and CLIENT_ID are required.' -ForegroundColor Red
        return $false
    }
    return $true
}

function New-ClientAssertion {
    <#
    .SYNOPSIS
        Build an RFC 7523 JWT client assertion signed with the given certificate.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,
        [Parameter(Mandatory)][string]$ClientId,
        [Parameter(Mandatory)][string]$TokenUrl
    )

    # Header
    $thumbprintBytes = $Certificate.GetCertHash()
    $x5t = [Convert]::ToBase64String($thumbprintBytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
    $jwtHeader = @{ alg = 'RS256'; typ = 'JWT'; x5t = $x5t } | ConvertTo-Json -Compress
    $headerB64 = [Convert]::ToBase64String(
        [System.Text.Encoding]::UTF8.GetBytes($jwtHeader)
    ).TrimEnd('=').Replace('+', '-').Replace('/', '_')

    # Payload
    $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $jwtPayload = @{
        aud = $TokenUrl
        exp = $now + 600
        iss = $ClientId
        jti = [guid]::NewGuid().ToString()
        nbf = $now
        sub = $ClientId
    } | ConvertTo-Json -Compress
    $payloadB64 = [Convert]::ToBase64String(
        [System.Text.Encoding]::UTF8.GetBytes($jwtPayload)
    ).TrimEnd('=').Replace('+', '-').Replace('/', '_')

    # Signature
    $dataToSign = [System.Text.Encoding]::UTF8.GetBytes("$headerB64.$payloadB64")
    $rsaKey = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
    $sigBytes = $rsaKey.SignData($dataToSign,
        [System.Security.Cryptography.HashAlgorithmName]::SHA256,
        [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $sigB64 = [Convert]::ToBase64String($sigBytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')

    return "$headerB64.$payloadB64.$sigB64"
}

# ── Token acquisition ─────────────────────────────────────────────────────────

function Request-AppToken {
    <#
    .SYNOPSIS
        Request a client-credentials token for $Scope, signed with the
        certificate.  Returns the token response.  Network errors and 5xx
        responses are retried briefly; anything else throws with Entra's own
        error description.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Scope)

    $tenantId = $env:TENANT_ID
    $clientId = $env:CLIENT_ID
    if ([string]::IsNullOrWhiteSpace($tenantId)) { throw 'Environment variable TENANT_ID is not set.' }
    if ([string]::IsNullOrWhiteSpace($clientId)) { throw 'Environment variable CLIENT_ID is not set.' }

    if ($env:CLIENT_SECRET -and -not $script:SecretWarningLogged) {
        $script:SecretWarningLogged = $true
        Write-LogJsonl -Level 'WARN' -Event 'client_secret_ignored' `
            -Message 'CLIENT_SECRET is set but no longer used; authentication is certificate-only.'
    }

    $tokenUrl = $script:TOKEN_URL_TEMPLATE -f $tenantId

    for ($attempt = 1; ; $attempt++) {
        # A fresh assertion per attempt: each carries a unique ID and a 10-minute lifetime.
        $cert = Find-Certificate
        try {
            $assertion = New-ClientAssertion -Certificate $cert -ClientId $clientId -TokenUrl $tokenUrl
        } finally {
            $cert.Dispose()
        }
        $body = @{
            client_id             = $clientId
            client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'
            client_assertion      = $assertion
            grant_type            = 'client_credentials'
            scope                 = $Scope
        }
        try {
            return Invoke-RestMethod -Uri $tokenUrl -Method POST -Body $body `
                -ContentType 'application/x-www-form-urlencoded'
        } catch {
            $statusCode = 0
            if ($_.Exception.PSObject.Properties['Response'] -and $_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            if (($statusCode -eq 0 -or $statusCode -ge 500) -and $attempt -lt 4) {
                Write-LogJsonl -Level 'WARN' -Event 'auth_retry' -Attempt $attempt -StatusCode $statusCode `
                    -Message "Token request failed ($($_.Exception.Message)); retrying"
                Start-Sleep -Seconds (5 * $attempt)
                continue
            }
            $errMsg = $_.Exception.Message
            try {
                $detail = $_.ErrorDetails.Message | ConvertFrom-Json
                if ($detail.error_description) { $errMsg = $detail.error_description }
            } catch { }
            throw $errMsg
        }
    }
}

function Get-GraphToken {
    <#
    .SYNOPSIS
        Return a (cached) app-only access token for Microsoft Graph.
    #>
    [CmdletBinding()]
    param()

    if ($script:CachedToken -and $script:CachedTokenExpiry -gt (Get-Date).AddMinutes(2)) {
        return $script:CachedToken
    }

    try {
        $response = Request-AppToken -Scope 'https://graph.microsoft.com/.default'
    } catch {
        Write-LogJsonl -Level 'ERROR' -Event 'auth_failure' -Message $_.Exception.Message
        throw "Failed to acquire Graph access token: $($_.Exception.Message)"
    }

    $accessToken = Get-SafeProp $response 'access_token'
    $expiresIn   = Get-SafeProp $response 'expires_in'
    if (-not $accessToken) {
        throw "Token response did not contain access_token. Response keys: $(($response.PSObject.Properties.Name) -join ', ')"
    }

    $script:CachedToken       = $accessToken
    $script:CachedTokenExpiry = (Get-Date).AddSeconds(($expiresIn ?? 3600))

    Write-LogJsonl -Level 'INFO' -Event 'auth_success' -Message "Graph token acquired, expires in ${expiresIn}s"
    return $script:CachedToken
}

function Get-SharePointToken {
    <#
    .SYNOPSIS
        Return a (cached) app-only token for the SharePoint REST API, used for
        list attachments.  Returns $null if the token cannot be obtained, e.g.
        when the app lacks SharePoint > Sites.Read.All (Application).
    #>
    [CmdletBinding()]
    param()

    if ($script:CachedSpToken -and $script:CachedSpTokenExpiry -gt (Get-Date).AddMinutes(2)) {
        return $script:CachedSpToken
    }

    if (-not $script:SharePointHostname) {
        throw 'SharePoint hostname not set. Resolve a site URL first.'
    }

    try {
        $response = Request-AppToken -Scope "https://$($script:SharePointHostname)/.default"
    } catch {
        Write-LogJsonl -Level 'WARN' -Event 'sp_auth_failure' -Message "SharePoint token request failed: $($_.Exception.Message)"
        return $null
    }

    $accessToken = Get-SafeProp $response 'access_token'
    $expiresIn   = Get-SafeProp $response 'expires_in'
    if (-not $accessToken) { return $null }

    $script:CachedSpToken       = $accessToken
    $script:CachedSpTokenExpiry = (Get-Date).AddSeconds(($expiresIn ?? 3600))

    Write-LogJsonl -Level 'INFO' -Event 'sp_auth_success' -Message "SharePoint token acquired, expires in ${expiresIn}s"
    return $script:CachedSpToken
}

function Test-SharePointAccess {
    <#
    .SYNOPSIS
        Test whether the app has SharePoint REST API access via certificate auth.
    #>
    [CmdletBinding()]
    param([string]$SiteWebUrl)

    $spToken = Get-SharePointToken
    if (-not $spToken) { return $false }

    try {
        $headers = @{
            Authorization = "Bearer $spToken"
            Accept        = 'application/json;odata=nometadata'
        }
        $testUri = "$SiteWebUrl/_api/web/title"
        $null = Invoke-RestMethod -Uri $testUri -Headers $headers -Method Get -UseBasicParsing -ErrorAction Stop
        return $true
    } catch {
        $errDetail = ''
        try {
            if ($_.Exception.Response) {
                $stream = $_.Exception.Response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
                $reader = [System.IO.StreamReader]::new($stream)
                $errDetail = $reader.ReadToEnd()
                $reader.Dispose()
            }
        } catch { }
        Write-LogJsonl -Level 'WARN' -Event 'sp_access_test_fail' -Message "SharePoint REST API not accessible: $errDetail"
        return $false
    }
}
