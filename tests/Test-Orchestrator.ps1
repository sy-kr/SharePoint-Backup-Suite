#!/usr/bin/env pwsh
# Tests for Run-Backups.ps1.  The orchestrator runs from a copy of the project
# in which spbackup.ps1 is a stand-in, so no job touches the network.
#
#   pwsh tests/Test-Orchestrator.ps1

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

$project  = Split-Path -Parent $PSScriptRoot
$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "spbackup-orchestrator-tests-$PID"
$copy     = Join-Path $tempRoot 'project'
[void](New-Item -ItemType Directory -Path $copy -Force)
Copy-Item -LiteralPath (Join-Path $project 'Run-Backups.ps1') -Destination $copy
Copy-Item -LiteralPath (Join-Path $project 'lib') -Destination $copy -Recurse
# The stand-in: a job whose URL contains 'broken' fails, every other succeeds.
Set-Content -LiteralPath (Join-Path $copy 'spbackup.ps1') -Value @'
if ("$args" -match 'broken') { 'Backup incomplete: 1 file(s) failed'; exit 1 }
'Backup complete: 0 file(s) downloaded'
exit 0
'@

Test 'a large config loads, and the report lists a quiet job only when it fails' {
    $base = Join-Path $tempRoot 'backups'
    # 122 jobs is more than 500 settings, the most a .psd1 holds unless the limit is lifted.
    $quiet = foreach ($n in 1..120) { "        @{ Label = 'Pages $n'; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/s$n'; Library = 'Pages'; Out = 'pages-$n'; Quiet = `$true }" }
    $config = Join-Path $tempRoot 'backup-config.psd1'
    Set-Content -LiteralPath $config -Value @"
@{
    BackupBase = '$base'
    Jobs = @(
        @{ Label = 'Team Documents'; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/team';   Library = 'Documents'; Out = 'team' }
$($quiet -join "`n")
        @{ Label = 'Broken Pages';   Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/broken'; Library = 'Pages';     Out = 'broken'; Quiet = `$true }
    )
}
"@
    $env:TENANT_ID = 'test'   # keeps the orchestrator away from Credential Manager on Windows
    try {
        $null = & pwsh -NoProfile -File (Join-Path $copy 'Run-Backups.ps1') -Config $config -Headless
        $exit = $LASTEXITCODE
    } finally { $env:TENANT_ID = $null }
    Assert-Equal 1 $exit 'exit code when a job failed'

    $report = Get-Content -Raw -LiteralPath (Get-Item (Join-Path $base 'orchestrator-logs' 'backup-report-*.txt')).FullName
    Assert-True ($report -match 'Jobs:\s+122 total, 121 succeeded, 1 failed') "every job is counted in: $($report.Substring(0, 400))"
    Assert-True ($report -match 'Not listed: 120 quiet job\(s\) that succeeded, \d\d:\d\d:\d\d in total') 'the quiet jobs are summed up in one line'
    Assert-True ($report -match '\[OK\] Team Documents') 'an ordinary job is listed'
    Assert-True ($report -match '\[FAIL\] Broken Pages') 'a quiet job that failed is listed'
    Assert-True ($report -notmatch 'Pages 7\b') 'a quiet job that succeeded is not'
}

Remove-Item -LiteralPath $tempRoot -Recurse -Force
Complete-Tests
