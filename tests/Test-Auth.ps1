#!/usr/bin/env pwsh
# Tests for certificate handling in lib/GraphAuth.ps1.  No network: nothing
# here requests a token.  Throwaway certificates are created in a temp
# directory and (briefly) in the current user's certificate store.
#
#   pwsh tests/Test-Auth.ps1

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "spbackup-auth-tests-$PID"
[void](New-Item -ItemType Directory -Path $tempRoot -Force)
# Off Windows the user store is a folder under HOME; point it at the temp directory.
if (-not $IsWindows) { $env:HOME = $tempRoot }

$script:ProjectRoot = $tempRoot          # so the default PFX path is <temp>/certs/spbackup.pfx
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'lib' 'Common.ps1')
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'lib' 'GraphAuth.ps1')
. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

function New-TestCertificate {
    <# A self-signed certificate valid from yesterday until $ValidDays from now. #>
    param([string]$Name, [int]$ValidDays = 365)
    $rsa     = [System.Security.Cryptography.RSA]::Create(2048)
    $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
        "CN=$Name", $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256,
        [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    return $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddDays(-1), [DateTimeOffset]::UtcNow.AddDays($ValidDays))
}

function Add-ToUserStore {
    param([System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
    $store.Open('ReadWrite')
    try { $store.Add($Certificate) } finally { $store.Close() }
    $script:StoreCertificates += $Certificate
}

function Assert-Throws {
    param([scriptblock]$Body, [string]$Pattern)
    try { & $Body } catch {
        if ($_.Exception.Message -notmatch $Pattern) { throw "Error did not match /$Pattern/: $($_.Exception.Message)" }
        return
    }
    throw "Expected an error matching /$Pattern/, but nothing was thrown"
}

$script:StoreCertificates = @()
$storeCert = New-TestCertificate 'spbackup-test-store'
$pfxCert   = New-TestCertificate 'spbackup-test-pfx'
Add-ToUserStore $storeCert
[void](New-Item -ItemType Directory -Path (Join-Path $tempRoot 'certs') -Force)
[System.IO.File]::WriteAllBytes((Join-Path $tempRoot 'certs' 'spbackup.pfx'), $pfxCert.Export('Pfx', ''))

try {
    Test 'CERT_THUMBPRINT selects the certificate from the user store, ahead of the PFX' {
        # As pasted from the Windows certificate dialog: spaced, lower case.
        $env:CERT_THUMBPRINT = ($storeCert.Thumbprint -replace '(..)', '$1 ').ToLower()
        $cert = Find-Certificate
        Assert-Equal $storeCert.Thumbprint $cert.Thumbprint 'thumbprint'
        Assert-Equal 'user store' $script:CertificateSource 'source'
        $cert.Dispose()
    }

    Test 'without a thumbprint, the PFX in certs/ is used' {
        $env:CERT_THUMBPRINT = $null
        $cert = Find-Certificate
        Assert-Equal $pfxCert.Thumbprint $cert.Thumbprint 'thumbprint'
        $cert.Dispose()
    }

    Test 'a thumbprint that is not in the store is an error, not a silent fall-back to the PFX' {
        $env:CERT_THUMBPRINT = 'AB' * 20
        Assert-Throws { Find-Certificate } 'no certificate with thumbprint'
    }

    Test 'an expired certificate and one without a private key are rejected with the reason' {
        $expired = New-TestCertificate 'spbackup-test-expired' -ValidDays 0
        Start-Sleep -Milliseconds 1100
        Add-ToUserStore $expired
        $env:CERT_THUMBPRINT = $expired.Thumbprint
        Assert-Throws { Find-Certificate } 'expired on'

        $source     = New-TestCertificate 'spbackup-test-public-only'
        $publicOnly = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($source.Export('Cert'))
        Add-ToUserStore $publicOnly
        $env:CERT_THUMBPRINT = $publicOnly.Thumbprint
        Assert-Throws { Find-Certificate } 'has no private key'
    }

    Test 'the expiry notice appears only in the last 30 days' {
        $env:CERT_THUMBPRINT = $storeCert.Thumbprint
        Assert-Equal $null (Get-CertificateExpiryNotice) 'a year left'

        $closing = New-TestCertificate 'spbackup-test-closing' -ValidDays 12
        Add-ToUserStore $closing
        $env:CERT_THUMBPRINT = $closing.Thumbprint
        Assert-True ((Get-CertificateExpiryNotice) -match 'expires in 1[12] day') 'notice names the days left'
    }

    Test 'the client assertion is a JWT that the certificate''s public key verifies' {
        $env:CERT_THUMBPRINT = $storeCert.Thumbprint
        $cert = Find-Certificate
        $jwt  = New-ClientAssertion -Certificate $cert -ClientId 'client-id' -TokenUrl 'https://login.example/token'
        $cert.Dispose()

        $parts  = $jwt.Split('.')
        Assert-Equal 3 $parts.Count 'JWT parts'
        $decode = { param($text) $padded = $text.Replace('-', '+').Replace('_', '/'); [Convert]::FromBase64String($padded + ('=' * ((4 - $padded.Length % 4) % 4))) }
        $claims = [System.Text.Encoding]::UTF8.GetString((& $decode $parts[1])) | ConvertFrom-Json
        Assert-Equal 'client-id' $claims.iss 'issuer'
        Assert-Equal 'https://login.example/token' $claims.aud 'audience'
        $publicKey = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($storeCert)
        Assert-True ($publicKey.VerifyData([System.Text.Encoding]::UTF8.GetBytes("$($parts[0]).$($parts[1])"), (& $decode $parts[2]),
            [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)) 'signature verifies'
    }
} finally {
    $env:CERT_THUMBPRINT = $null
    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
    $store.Open('ReadWrite')
    foreach ($certificate in $script:StoreCertificates) { $store.Remove($certificate) }
    $store.Close()
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
}
Complete-Tests
