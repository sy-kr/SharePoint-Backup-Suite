#!/usr/bin/env pwsh
#Requires -Version 7.0
<#
.SYNOPSIS
    Verify every library backup in the config file, one after another.

.DESCRIPTION
    Runs "spbackup.ps1 library verify --out <dir> --repair" for each library
    job in backup-config.psd1.  Files that are missing or damaged are queued,
    and the next backup run downloads them again.  Each library's output goes
    to <BackupBase>/orchestrator-logs/verify-<label>.log as well as the screen.

    A full check reads every file and can take days.  While a library is being
    checked, a backup of it that starts fails at once; a library whose backup
    is running when its turn comes is reported as NOT VERIFIED and skipped.

    On Windows, run it as a scheduled task rather than in a console, which
    dies when its session is signed out (see docs/windows.md).

.PARAMETER Config
    Path to the config file.  Default: backup-config.psd1 in the suite's folder.

.OUTPUTS
    Exit code 0 if every library verified clean, 1 otherwise.
#>
param([string]$Config = (Join-Path (Split-Path -Parent $PSScriptRoot) 'backup-config.psd1'))

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'lib' 'BackupConfig.ps1')

$cfg    = Read-BackupConfig -Path $Config
$logDir = Join-Path $cfg.BackupBase 'orchestrator-logs'
[void](New-Item -ItemType Directory -Path $logDir -Force)

$clean = $true
foreach ($job in $cfg.Jobs | Where-Object { $_.Tool -eq 'library' }) {
    $out = [System.IO.Path]::Combine($cfg.BackupBase, $job.Out)
    $log = Join-Path $logDir ("verify-{0}.log" -f ($job.Label -replace '[^a-zA-Z0-9\-]', '_'))
    & {
        "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Verifying $out"
        try {
            & (Join-Path $root 'spbackup.ps1') library verify --out $out --repair
            if ($LASTEXITCODE -ne 0) { $script:clean = $false }
        } catch {
            "NOT VERIFIED: $($_.Exception.Message)"
            $script:clean = $false
        }
        "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Finished $out"
    } *>&1 | Tee-Object -FilePath $log
}
exit ($clean ? 0 : 1)
