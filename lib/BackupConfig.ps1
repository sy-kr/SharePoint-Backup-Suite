# ─────────────────────────────────────────────────────────────────────────────
# BackupConfig.ps1 — the orchestrator's config file and report email
# ─────────────────────────────────────────────────────────────────────────────
# Shared by Run-Backups.ps1 and Setup.ps1.  Provides:
#   Read-BackupConfig   — load and validate backup-config.psd1
#   Send-ReportEmail    — send a plain-text email through the configured SMTP server
# ─────────────────────────────────────────────────────────────────────────────

function Read-BackupConfig {
    <#
    .SYNOPSIS
        Load and validate the .psd1 config file.  Throws a message naming the
        offending setting, so mistakes surface before any job runs.
    .OUTPUTS
        Hashtable with BackupBase (string), RetainDays (int, or $null for the
        tool's default), Jobs (hashtable[]) and Smtp (hashtable with defaults
        applied, or $null when email is disabled).
    .PARAMETER AllowNoJobs
        Accept a config with no jobs yet (the setup script creates one).
    #>
    param([string]$Path, [switch]$AllowNoJobs)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Config file not found: $Path`nRun Setup.ps1 (Windows), or copy backup-config.example.psd1 to backup-config.psd1 and edit it."
    }
    # -SkipLimitCheck: without it a file with more than 500 settings (about 100 jobs) is refused.
    $cfg = Import-PowerShellDataFile -LiteralPath $Path -SkipLimitCheck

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

    $jobs = @($cfg['Jobs'] | Where-Object { $null -ne $_ })
    if ($jobs.Count -eq 0 -and -not $AllowNoJobs) { throw 'Config: Jobs must contain at least one job.' }
    foreach ($job in $jobs) {
        if ($job -isnot [hashtable]) { throw 'Config: each entry in Jobs must be a @{ ... } block.' }
        $name = "job '$($job['Label'])'"
        foreach ($key in 'Label', 'Tool', 'Url', 'Out') {
            if ($job[$key] -isnot [string] -or [string]::IsNullOrWhiteSpace($job[$key])) {
                throw "Config: $name is missing $key."
            }
        }
        $unknown = @($job.Keys | Where-Object { $_ -notin 'Label', 'Tool', 'Url', 'Out', 'Library', 'List', 'Args', 'Quiet' })
        if ($unknown) { throw "Config: $name has unknown setting(s): $($unknown -join ', ')" }
        if ($job.Tool -notin 'library', 'list', 'loop') {
            throw "Config: $name has Tool '$($job.Tool)'; expected library, list or loop."
        }
        if ($null -ne $job['Quiet'] -and $job['Quiet'] -isnot [bool]) { throw "Config: $name has Quiet set to something other than `$true or `$false." }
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
