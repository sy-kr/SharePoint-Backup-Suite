#!/usr/bin/env pwsh
#Requires -Version 7.0
<#
.SYNOPSIS
    Check that every library job in the config points at a site and a library
    that exist, without listing any files.

.DESCRIPTION
    A quick check before a first run.  For each library job it finds the site
    and the library the same way a backup does, and says whether the output
    folder already holds a backup.  It takes a second or two per job.

    Run-Backups.ps1 -DryRun is the full rehearsal: it also lists every file of
    a library that has no backup yet, which takes hours on a large one.

    List and Loop jobs are not checked.

.PARAMETER Config
    Path to the config file.  Default: backup-config.psd1 in the suite's folder.

.OUTPUTS
    One line per job.  Exit code 0 if every library was found, 1 otherwise.
#>
param([string]$Config = (Join-Path (Split-Path -Parent $PSScriptRoot) 'backup-config.psd1'))

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Test-LibraryJob {
    <#
    Find one library job's site and library.  Returns Ok ($true, $false, or
    $null when the job is not checked) and Text, the line to show for it.
    Needs lib/backup-library.ps1 loaded.
    #>
    param([hashtable]$Job, [string]$BackupBase)

    if ($Job.Tool -ne 'library') { return [pscustomobject]@{ Ok = $null; Text = "SKIP  $($Job.Label): $($Job.Tool) jobs are not checked" } }
    if (-not $Job['Library'])    { return [pscustomobject]@{ Ok = $null; Text = "SKIP  $($Job.Label): no Library setting to look up" } }
    try {
        $site    = Resolve-SiteFromUrl -Url $Job.Url
        $drive   = Find-DriveByName -SiteId (Get-SafeProp $site 'id') -LibraryName $Job.Library
        $address = [System.Uri]::UnescapeDataString(([uri](Get-SafeProp $drive 'webUrl')).AbsolutePath)
        $index   = Join-Path ([System.IO.Path]::Combine($BackupBase, $Job.Out)) 'index.jsonl'
        $state   = (Test-Path -LiteralPath $index) ? 'has a backup' : 'first run'
        return [pscustomobject]@{ Ok = $true; Text = "OK    $($Job.Label): $address ($state)" }
    } catch {
        return [pscustomobject]@{ Ok = $false; Text = "FAIL  $($Job.Label): $($_.Exception.Message)" }
    }
}

# Run when invoked directly (not dot-sourced)
if ($MyInvocation.InvocationName -ne '.') {
    $root = Split-Path -Parent $PSScriptRoot
    . (Join-Path $root 'lib' 'BackupConfig.ps1')
    $cfg = Read-BackupConfig -Path $Config
    if ($IsWindows -and -not $env:TENANT_ID) { . (Join-Path $root 'lib' 'Load-Credentials.ps1') }
    . (Join-Path $root 'lib' 'backup-library.ps1')

    # A sign-in problem would fail every job the same way: report it once.
    try { [void](Get-GraphToken) } catch { Write-Host "Sign-in failed: $($_.Exception.Message)" -ForegroundColor Red; exit 1 }

    $failed = 0
    foreach ($job in $cfg.Jobs) {
        $result = Test-LibraryJob -Job $job -BackupBase $cfg.BackupBase
        if ($result.Ok -eq $false) { $failed++ }
        Write-Host $result.Text -ForegroundColor $(if ($result.Ok -eq $false) { 'Red' } elseif ($null -eq $result.Ok) { 'DarkGray' } else { 'Green' })
    }
    Write-Host ''
    Write-Host "$($cfg.Jobs.Count) job(s): $failed library job(s) could not be found."
    exit ($failed ? 1 : 0)
}
