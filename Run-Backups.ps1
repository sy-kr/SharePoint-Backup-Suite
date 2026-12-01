<#
.SYNOPSIS
    Orchestrator script - runs multiple SharePoint backups and sends an
    email report on completion.

.DESCRIPTION
    Cross-platform orchestrator (Windows + Linux/macOS).  Runs each backup
    job sequentially, captures exit codes, timing, and per-job log files,
    then sends a single summary email via SMTP (with STARTTLS).

    Jobs, output location and SMTP settings come from a config file
    (backup-config.psd1 next to this script, or -Config <path>).  Copy
    backup-config.example.psd1 to get started.

    Credentials come from environment variables (TENANT_ID, CLIENT_ID,
    CERT_THUMBPRINT or CERT_PATH, SMTP_PASSWORD).  On Windows, if TENANT_ID is not already
    set, they are loaded from Credential Manager via Load-Credentials.ps1.

    By default (interactive), job output is streamed to both the console and
    per-job log files via Tee-Object, so --verbose output is visible in real
    time.

    Use -Headless when running from Task Scheduler, cron, or other
    non-interactive hosts.  This suppresses all console output (including
    progress bars), writing only to log files.  The report is still saved
    to disk and emailed.

    Exit codes from spbackup.ps1:
      0  - success (all items backed up)
      1  - partial failure (some downloads / exports failed) or fatal error
      2  - verify mismatch

    This script's own exit code:
      0  - every job succeeded (exit code 0)
      1  - one or more jobs returned non-zero

.EXAMPLE
    # Interactive - verbose job output streams to console and log file:
    pwsh -NoProfile -File "C:\spbackup\Run-Backups.ps1"

    # Headless (Task Scheduler / cron) - all output goes to log files only:
    pwsh -NoProfile -File "C:\spbackup\Run-Backups.ps1" -Headless
#>
param(
    [string]$Config = (Join-Path $PSScriptRoot 'backup-config.psd1'),
    [switch]$Headless
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Suppress progress bars and console output in headless mode to prevent
# pipeline congestion under Task Scheduler or other non-interactive hosts.
# The report is still written to a log file and emailed.
if ($Headless) {
    $ProgressPreference = 'SilentlyContinue'
}

function Write-Console {
    <# Write-Host wrapper that is suppressed in headless mode. #>
    param(
        [Parameter(Position = 0)] [object]$Object = '',
        [string]$ForegroundColor
    )
    if ($Headless) { return }
    $p = @{}
    if ($ForegroundColor) { $p['ForegroundColor'] = $ForegroundColor }
    Write-Host $Object @p
}

function Get-JobFileChanges {
    <#
    .SYNOPSIS
        Summarise what a job did, from the structured log each tool writes to
        <out>/logs/run-*.log.jsonl.  Works without --verbose.
    .PARAMETER Since
        When the job started; only a log written after this is the job's own.
    .OUTPUTS
        Ordered hashtable: Downloaded, Exported and Failed (each with Count and
        up to $MaxNames Names), and Deleted (a count).
    #>
    param(
        [string]$OutDir,
        [string]$Tool,
        [datetime]$Since,
        [int]$MaxNames = 25
    )
    $changes = [ordered]@{ Deleted = 0 }
    foreach ($kind in 'Downloaded', 'Exported', 'Failed') {
        $changes[$kind] = [pscustomobject]@{ Count = 0; Names = [System.Collections.Generic.List[string]]::new() }
    }
    $note = {
        param($list, [string]$name)
        $list.Count++
        if ($list.Names.Count -lt $MaxNames) { $list.Names.Add($name) }
    }

    try {
        $log = Get-ChildItem -LiteralPath (Join-Path $OutDir 'logs') -Filter 'run-*.log.jsonl' -ErrorAction Stop |
               Where-Object { $_.LastWriteTime -ge $Since } | Sort-Object LastWriteTime | Select-Object -Last 1
        if (-not $log) { return $changes }

        $failedNames    = [System.Collections.Generic.HashSet[string]]::new()
        $lastExportName = '(unknown)'
        foreach ($line in [System.IO.File]::ReadLines($log.FullName)) {
            if ($line -notmatch '"event":"([a-z_]+)"') { continue }
            $event = $Matches[1]
            # A big first run logs millions of downloads: once the list of names
            # is full, count them without parsing each line.
            if ($event -eq 'file_downloaded' -and $changes.Downloaded.Names.Count -ge $MaxNames) {
                $changes.Downloaded.Count++
                continue
            }
            if ($event -notmatch '^(file_downloaded|file_removed|folder_removed|file_download_fail|export_start|export_complete|export_(meta|loop|html|md)_fail|export_item_error|download_attachment_success|items_fetched)$') { continue }
            $message = ($line | ConvertFrom-Json).message

            switch -Regex ($event) {
                '^file_downloaded$' {
                    & $note $changes.Downloaded ($message -replace '^Downloaded: ' -replace ' \(\d+ bytes\)$')
                }
                '^file_removed$'   { $changes.Deleted++ }
                '^folder_removed$' { if ($message -match '\((\d+) file\(s\)\)$') { $changes.Deleted += [int]$Matches[1] } }
                # \u2014 is the em dash in the log message; escaped so this file
                # stays ASCII and survives being re-saved in any encoding.
                '^file_download_fail$' {
                    & $note $changes.Failed ($message -replace '^Failed: ' -replace ' \u2014 .*$')
                }
                '^export_start$'    { $lastExportName = ($message -replace '^Exporting: ').Trim() }
                '^export_complete$' { & $note $changes.Exported ($message -replace '^Done: ').Trim() }
                '^export_((meta|loop|html|md)_fail|item_error)$' {
                    if ($failedNames.Add($lastExportName)) { & $note $changes.Failed $lastExportName }
                }
                '^download_attachment_success$' { & $note $changes.Downloaded ($message -replace '^Downloaded: ').Trim() }
                '^items_fetched$' {
                    if ($message -match 'Found (\d+) items' -and [int]$Matches[1] -gt 0) {
                        & $note $changes.Exported "$($Matches[1]) list item(s) exported to CSV"
                    }
                }
            }
        }
    } catch {
        # Non-fatal - the report simply has no (or a partial) changes section
    }
    return $changes
}

function Format-FileChangeLines {
    <#
    .SYNOPSIS
        Render Get-JobFileChanges output as report lines.  Returns nothing if no activity.
    #>
    param([System.Collections.Specialized.OrderedDictionary]$Changes)
    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($kind in 'Downloaded', 'Exported') {
        $list = $Changes[$kind]
        if ($list.Count -eq 0) { continue }
        $lines.Add("      $kind ($($list.Count)):")
        foreach ($name in $list.Names) { $lines.Add("        - $name") }
        if ($list.Count -gt $list.Names.Count) { $lines.Add("        ... and $($list.Count - $list.Names.Count) more") }
    }
    if ($Changes.Deleted -gt 0) {
        $lines.Add("      Deleted on SharePoint: $($Changes.Deleted)")
    }
    if ($Changes.Failed.Count -gt 0) {
        $lines.Add("      Failed ($($Changes.Failed.Count)):")
        foreach ($name in $Changes.Failed.Names) { $lines.Add("        - $name") }
        if ($Changes.Failed.Count -gt $Changes.Failed.Names.Count) {
            $lines.Add("        ... and $($Changes.Failed.Count - $Changes.Failed.Names.Count) more")
        }
    }
    return $lines
}

# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------
function Read-BackupConfig {
    <#
    .SYNOPSIS
        Load and validate the .psd1 config file.  Throws a message naming the
        offending setting, so mistakes surface before any job runs.
    .OUTPUTS
        Hashtable with BackupBase (string), RetainDays (int, or $null for the
        tool's default), Jobs (hashtable[]) and Smtp (hashtable with defaults
        applied, or $null when email is disabled).
    #>
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Config file not found: $Path`nCopy backup-config.example.psd1 to backup-config.psd1 and edit it."
    }
    $cfg = Import-PowerShellDataFile -LiteralPath $Path

    $unknown = @($cfg.Keys | Where-Object { $_ -notin 'BackupBase', 'RetainDays', 'Smtp', 'Jobs' })
    if ($unknown) { throw "Config: unknown setting(s): $($unknown -join ', ')" }

    $backupBase = $cfg['BackupBase']
    if ($backupBase -isnot [string] -or [string]::IsNullOrWhiteSpace($backupBase)) {
        throw 'Config: BackupBase must be a non-empty path.'
    }

    $retainDays = $cfg['RetainDays']
    if ($null -ne $retainDays -and ($retainDays -isnot [int] -or $retainDays -lt 0)) {
        throw 'Config: RetainDays must be a whole number of days (0 = keep forever).'
    }

    if (-not $cfg['Jobs']) { throw 'Config: Jobs must contain at least one job.' }
    $jobs = @($cfg['Jobs'])
    foreach ($job in $jobs) {
        if ($job -isnot [hashtable]) { throw 'Config: each entry in Jobs must be a @{ ... } block.' }
        $name = "job '$($job['Label'])'"
        foreach ($key in 'Label', 'Tool', 'Url', 'Out') {
            if ($job[$key] -isnot [string] -or [string]::IsNullOrWhiteSpace($job[$key])) {
                throw "Config: $name is missing $key."
            }
        }
        $unknown = @($job.Keys | Where-Object { $_ -notin 'Label', 'Tool', 'Url', 'Out', 'Library', 'List', 'Args' })
        if ($unknown) { throw "Config: $name has unknown setting(s): $($unknown -join ', ')" }
        if ($job.Tool -notin 'library', 'list', 'loop') {
            throw "Config: $name has Tool '$($job.Tool)'; expected library, list or loop."
        }
        if ($job['Library'] -and $job.Tool -ne 'library') { throw "Config: $name sets Library, which only applies to Tool = 'library'." }
        if ($job['List'] -and $job.Tool -ne 'list')       { throw "Config: $name sets List, which only applies to Tool = 'list'." }
    }
    # Labels name the per-job log files and Out holds each job's state, so
    # neither may be shared between jobs.
    foreach ($key in 'Label', 'Out') {
        $dupes = @($jobs | Group-Object { $_[$key] } | Where-Object Count -gt 1 | ForEach-Object Name)
        if ($dupes) { throw "Config: $key must be unique per job; repeated: $($dupes -join ', ')" }
    }

    $smtp = $null
    $s = $cfg['Smtp']
    if ($s -and $s['Server']) {
        $unknown = @($s.Keys | Where-Object { $_ -notin 'Server', 'Port', 'From', 'To', 'User', 'UseSsl' })
        if ($unknown) { throw "Config: Smtp has unknown setting(s): $($unknown -join ', ')" }
        if (-not $s['From']) { throw 'Config: Smtp.From is required when Smtp.Server is set.' }
        $to = @($s['To'] | Where-Object { $_ })
        if ($to.Count -eq 0) { throw 'Config: Smtp.To needs at least one recipient.' }
        $smtp = @{
            Server = [string]$s['Server']
            Port   = [int]($s['Port'] ?? 587)
            From   = [string]$s['From']
            To     = [string[]]$to
            User   = [string]$s['User']             # empty = anonymous relay
            UseSsl = [bool]($s['UseSsl'] ?? $true)  # STARTTLS
        }
    }

    return @{ BackupBase = $backupBase; RetainDays = $retainDays; Jobs = $jobs; Smtp = $smtp }
}

function Format-Duration {
    <# hh:mm:ss where the hours keep counting past a day (a first run can take weeks). #>
    param([timespan]$Span)
    return '{0:00}:{1:00}:{2:00}' -f [math]::Floor($Span.TotalHours), $Span.Minutes, $Span.Seconds
}

function Get-JobOutDir {
    <# A job's output directory: Out is relative to BackupBase (Combine also accepts an absolute Out). #>
    param([hashtable]$Job, [string]$BackupBase)
    return [System.IO.Path]::Combine($BackupBase, $Job.Out)
}

function Get-JobArguments {
    <# Turn one config job into the argument list for spbackup.ps1. #>
    param([hashtable]$Job, [hashtable]$Config)

    $jobArgs = @($Job.Tool, 'backup', '--url', $Job.Url)
    if ($Job['Library']) { $jobArgs += '--library', $Job.Library }
    if ($Job['List'])    { $jobArgs += '--list', $Job.List }
    $jobArgs += '--out', (Get-JobOutDir -Job $Job -BackupBase $Config.BackupBase)
    $extra = @($Job['Args'] | Where-Object { $_ })
    # Retention applies to library backups; a job's own --retain-days wins.
    if ($Job.Tool -eq 'library' -and $null -ne $Config.RetainDays -and '--retain-days' -notin $extra) {
        $jobArgs += '--retain-days', [string]$Config.RetainDays
    }
    return $jobArgs + $extra
}

function Send-ReportEmail {
    <# Send a plain-text email through the configured SMTP server.  Throws on failure. #>
    param(
        [hashtable]$Smtp,
        [string]$Password,
        [string]$Subject,
        [string]$Body,
        [string]$AttachmentPath = ''
    )
    $client  = [System.Net.Mail.SmtpClient]::new($Smtp.Server, $Smtp.Port)
    $message = [System.Net.Mail.MailMessage]::new()
    try {
        $client.EnableSsl = $Smtp.UseSsl
        if ($Smtp.User -and $Password) {
            $client.Credentials = [System.Net.NetworkCredential]::new($Smtp.User, $Password)
        }
        $message.From = [System.Net.Mail.MailAddress]::new($Smtp.From)
        foreach ($to in $Smtp.To) { $message.To.Add($to) }
        $message.Subject = $Subject
        $message.Body    = $Body
        if ($AttachmentPath -and (Test-Path -LiteralPath $AttachmentPath)) {
            $message.Attachments.Add([System.Net.Mail.Attachment]::new($AttachmentPath))
        }
        $client.Send($message)
    } finally {
        $message.Dispose()   # also disposes the attachment
        $client.Dispose()
    }
}

# Config problems go to stderr even in headless mode, so cron / Task Scheduler
# output shows why nothing ran.
try {
    $cfg = Read-BackupConfig -Path $Config
} catch {
    [Console]::Error.WriteLine("ERROR: $($_.Exception.Message)")
    exit 1
}
$BackupBase = $cfg.BackupBase
$Jobs       = $cfg.Jobs
$Smtp       = $cfg.Smtp

# Credentials come from the environment.  On Windows, fall back to Credential
# Manager when they have not been set by the caller.
if ($IsWindows -and -not $env:TENANT_ID) {
    . (Join-Path $PSScriptRoot 'Load-Credentials.ps1')
}

# Take the SMTP password out of the environment, so the backup jobs and the
# processes they start never see it.
$smtpPassword = $env:SMTP_PASSWORD
$env:SMTP_PASSWORD = $null

# Check the signing certificate once, up front: a problem (or an approaching
# expiry) goes at the top of the report instead of being buried in every job.
$script:ProjectRoot = $PSScriptRoot   # where the libraries look for certs/
. (Join-Path $PSScriptRoot 'lib' 'Common.ps1')
. (Join-Path $PSScriptRoot 'lib' 'GraphAuth.ps1')
$certNotice = try { Get-CertificateExpiryNotice } catch { "Certificate problem: $($_.Exception.Message)" }

$spbackupScript = Join-Path $PSScriptRoot 'spbackup.ps1'
if (-not (Test-Path $spbackupScript)) {
    Write-Error "spbackup.ps1 not found at $spbackupScript"
    exit 1
}

$runStart   = Get-Date
$hostName   = $env:COMPUTERNAME ?? (hostname)
$dateStr    = $runStart.ToString('dd-MM-yyyy')
$results    = [System.Collections.Generic.List[object]]::new()
$anyFailure = $false

Write-Console ''
Write-Console "=== SharePoint Backup Orchestrator ===" -ForegroundColor Cyan
Write-Console "  Host:    $hostName"
Write-Console "  Date:    $dateStr"
Write-Console "  Jobs:    $($Jobs.Count)"
Write-Console "  Output:  $BackupBase"
Write-Console ''

# Ensure per-job log directory exists (used by output capture below)
$logDir = Join-Path $BackupBase 'orchestrator-logs'
if (-not (Test-Path $logDir)) {
    New-Item -ItemType Directory -Path $logDir -Force | Out-Null
}

# -----------------------------------------------------------------------------
# Run each job
# -----------------------------------------------------------------------------
try {

foreach ($job in $Jobs) {
    $label    = $job.Label
    $tool     = $job.Tool
    $jobStart = Get-Date

    Write-Console "[$dateStr] Starting: $label" -ForegroundColor Cyan

    $fullArgs = Get-JobArguments -Job $job -Config $cfg

    # Capture all output streams to a per-job log file.  In interactive mode
    # (default) Tee-Object also streams to the console so --verbose output is
    # visible in real time.  In headless mode, Out-File sends everything to
    # the log only - no console output.
    $safeLabel = $label -replace '[^a-zA-Z0-9\-]', '_'
    $jobLog    = Join-Path $logDir "job-${safeLabel}.log"

    $jobError = $null
    try {
        if ($Headless) {
            & $spbackupScript @fullArgs *>&1 | Out-File -LiteralPath $jobLog -Encoding utf8
        } else {
            & $spbackupScript @fullArgs *>&1 | Tee-Object -LiteralPath $jobLog
        }
        $exitCode = $LASTEXITCODE
        if ($null -eq $exitCode) { $exitCode = 0 }
    } catch {
        $jobError = $_.Exception.Message
        $exitCode = 1
        # Best-effort: the job log may be the very thing that could not be written.
        try { $jobError | Out-File -LiteralPath $jobLog -Append -Encoding utf8 } catch { }
        Write-Console "  $jobError" -ForegroundColor Red
    }

    $jobEnd     = Get-Date
    $duration   = $jobEnd - $jobStart
    $durationStr = Format-Duration $duration

    $status = switch ($exitCode) {
        0       { 'SUCCESS' }
        2       { 'VERIFY_MISMATCH' }
        default { 'FAILED' }
    }

    if ($exitCode -ne 0) { $anyFailure = $true }

    $color = switch ($exitCode) {
        0       { 'Green' }
        2       { 'Yellow' }
        default { 'Red' }
    }
    Write-Console "[$dateStr] $label - $status (exit $exitCode, $durationStr)" -ForegroundColor $color

    # Record result FIRST so it's captured even if summary parsing fails
    $result = [ordered]@{
        Label      = $label
        Tool       = $tool
        Status     = $status
        ExitCode   = $exitCode
        Duration   = $durationStr
        Summary    = ''
        Changes    = $null
        StartTime  = $jobStart.ToString('HH:mm:ss')
        EndTime    = $jobEnd.ToString('HH:mm:ss')
        JobLog     = $jobLog
    }
    $results.Add($result)

    # Summary: the error that stopped the job, else the tool's own last line
    # from the job log (best-effort, non-fatal)
    try {
        if ($jobError) {
            $result.Summary = "Job did not complete: $jobError"
        } elseif (Test-Path -LiteralPath $jobLog) {
            [array]$tailLines = @(Get-Content -LiteralPath $jobLog -Tail 30 |
                                  Where-Object { $_.Trim() -ne '' })
            if ($tailLines.Count -gt 0) {
                $bcLine = @($tailLines | Where-Object { $_ -match 'Backup (complete|incomplete):' }) |
                          Select-Object -Last 1
                $result.Summary = if ($bcLine) { $bcLine.Trim() } else { $tailLines[-1].Trim() }
            }
        }
    } catch {
        $result.Summary = '(could not parse output)'
    }

    # File-level changes, from the tool's own structured log (best-effort, non-fatal)
    $result.Changes = Get-JobFileChanges -OutDir (Get-JobOutDir -Job $job -BackupBase $BackupBase) -Tool $tool -Since $jobStart
}

$runEnd      = Get-Date
$totalTime   = Format-Duration ($runEnd - $runStart)
$successCount = @($results | Where-Object { $_.ExitCode -eq 0 }).Count
$failCount    = @($results | Where-Object { $_.ExitCode -ne 0 }).Count

# -----------------------------------------------------------------------------
# Build report
# -----------------------------------------------------------------------------
$overallStatus = if ($anyFailure) { 'FAILURE' } else { 'SUCCESS' }

$reportLines = [System.Collections.Generic.List[string]]::new()
$reportLines.Add("SharePoint Backup Report - $hostName - $dateStr")
$reportLines.Add("=" * 60)
$reportLines.Add('')
if ($certNotice) {
    $reportLines.Add("NOTICE: $certNotice")
    $reportLines.Add('')
}
$reportLines.Add("Overall:    $overallStatus")
$reportLines.Add("Jobs:       $($results.Count) total, $successCount succeeded, $failCount failed")
$reportLines.Add("Total time: $totalTime")
$reportLines.Add("Started:    $($runStart.ToString('dd-MM-yyyy HH:mm:ss'))")
$reportLines.Add("Finished:   $($runEnd.ToString('dd-MM-yyyy HH:mm:ss'))")
$reportLines.Add('')
$reportLines.Add("-" * 60)

foreach ($r in $results) {
    $icon = if ($r.ExitCode -eq 0) { '[OK]' } elseif ($r.ExitCode -eq 2) { '[!!]' } else { '[FAIL]' }
    $reportLines.Add('')
    $reportLines.Add("$icon $($r.Label)")
    $reportLines.Add("    Tool:     $($r.Tool)")
    $reportLines.Add("    Status:   $($r.Status) (exit code $($r.ExitCode))")
    $reportLines.Add("    Time:     $($r.StartTime) - $($r.EndTime) ($($r.Duration))")
    if ($r.Summary) {
        $reportLines.Add("    Summary:  $($r.Summary)")
    }
    $reportLines.Add("    Log:      $($r.JobLog)")

    # File-level changes
    if ($r.Changes) {
        [array]$changeLines = @(Format-FileChangeLines -Changes $r.Changes)
        if ($changeLines.Count -gt 0) {
            $reportLines.Add('    Changes:')
            foreach ($cl in $changeLines) { $reportLines.Add($cl) }
        }
    }
}

$reportLines.Add('')
$reportLines.Add("-" * 60)
$reportLines.Add('')

# Add output tail for failed jobs
[array]$failedJobs = @($results | Where-Object { $_.ExitCode -ne 0 })
if ($failedJobs.Count -gt 0) {
    $reportLines.Add("DETAILED OUTPUT FOR FAILED JOBS")
    $reportLines.Add("=" * 60)

    foreach ($r in $failedJobs) {
        $reportLines.Add('')
        $reportLines.Add(">>> $($r.Label) (exit code $($r.ExitCode)) <<<")
        $reportLines.Add("    Log: $($r.JobLog)")
        $reportLines.Add('')
        if ($r.JobLog -and (Test-Path -LiteralPath $r.JobLog)) {
            [array]$logTail = @(Get-Content -LiteralPath $r.JobLog -Tail 100)
            if ($logTail.Count -ge 100) {
                $reportLines.Add('... (last 100 lines -- full log at path above) ...')
                $reportLines.Add('')
            }
            $reportLines.Add(($logTail -join "`r`n"))
        } else {
            $reportLines.Add('(no output captured)')
        }
        $reportLines.Add('')
    }
}

$reportText = $reportLines -join "`r`n"

# Print report to console
Write-Console ''
Write-Console $reportText

# -----------------------------------------------------------------------------
# Write report to file
# -----------------------------------------------------------------------------
$logFile = Join-Path $logDir "backup-report-$($runStart.ToString('ddMMyyyy-HHmmss')).txt"
$reportText | Out-File -FilePath $logFile -Encoding utf8
Write-Console "Report saved to: $logFile" -ForegroundColor DarkGray

# -----------------------------------------------------------------------------
# Send email
# -----------------------------------------------------------------------------
if ($Smtp) {
    $subject = if ($anyFailure) {
        "FAILED: SharePoint backup on $hostName - $dateStr ($failCount of $($results.Count) jobs failed)"
    } else {
        "SUCCESS: SharePoint backup on $hostName - $dateStr ($successCount jobs completed)"
    }

    try {
        Send-ReportEmail -Smtp $Smtp -Password $smtpPassword -Subject $subject -Body $reportText -AttachmentPath $logFile
        Write-Console "Email sent to: $($Smtp.To -join ', ')" -ForegroundColor Green
    } catch {
        # Headless runs have no console, so record the failure in the report
        # file - otherwise a broken mail setup is invisible.
        $emailError = "EMAIL NOT SENT: $($_.Exception.GetBaseException().Message)"
        Add-Content -LiteralPath $logFile -Value "`r`n$emailError" -Encoding utf8
        Write-Console "WARNING: $emailError" -ForegroundColor Yellow
        Write-Console "The backup report is still available at: $logFile" -ForegroundColor Yellow
    }
}

# -----------------------------------------------------------------------------
# Exit
# -----------------------------------------------------------------------------
$exitCode = if ($anyFailure) { 1 } else { 0 }
Write-Console ''
Write-Console "Orchestrator finished ($overallStatus, exit code $exitCode)" -ForegroundColor $(if ($anyFailure) { 'Yellow' } else { 'Green' })
exit $exitCode

} catch {
    # -- Crash handler - the orchestrator itself hit an unhandled error -----
    $crashMsg  = $_.Exception.Message
    $crashLine = $_.InvocationInfo.PositionMessage
    Write-Console "ORCHESTRATOR ERROR: $crashMsg" -ForegroundColor Red
    Write-Console $crashLine -ForegroundColor Red

    # Try to send a crash-notification email
    if ($Smtp) {
        try {
            $crashSubject = "CRASH: SharePoint backup orchestrator on $($env:COMPUTERNAME ?? (hostname)) - $((Get-Date).ToString('dd-MM-yyyy'))"
            $crashBody    = @"
The backup orchestrator script crashed with an unhandled error.

Error:     $crashMsg
Location:  $crashLine
Time:      $(Get-Date -Format 'dd-MM-yyyy HH:mm:ss')
Host:      $($env:COMPUTERNAME ?? (hostname))

Jobs completed before crash: $($results.Count) of $($Jobs.Count)

--- Completed job results ---
$(
    ($results | ForEach-Object {
        "$($_.Status) | $($_.Label) | exit $($_.ExitCode) | $($_.Duration)"
    }) -join "`r`n"
)

--- Full error ---
$($_ | Out-String)
"@

            Send-ReportEmail -Smtp $Smtp -Password $smtpPassword -Subject $crashSubject -Body $crashBody
            Write-Console "Crash notification email sent to: $($Smtp.To -join ', ')" -ForegroundColor Yellow
        } catch {
            Write-Console "WARNING: Failed to send crash email: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    exit 1
}
