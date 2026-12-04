#!/usr/bin/env pwsh
#Requires -Version 7.0
<#
.SYNOPSIS
    Guided setup for a Windows server: certificate, app registration,
    credentials, config file, dry run and scheduled task.

.DESCRIPTION
    Run it as the account that will run the backups.  The certificate lives in
    that account's certificate store and the settings in its Credential
    Manager, so nothing sensitive is written to disk and no other account can
    use them.  Administrator rights are not needed.

    It is safe to stop at any point and run again: each step shows what is
    already in place and keeps it unless you choose otherwise.

      1. Certificate         created in the user store, private key not exportable
      2. App registration    instructions, then a sign-in and permission check
      3. Backup folder and email   writes backup-config.psd1, sends a test email
      4. Jobs                you add them to backup-config.psd1
      5. Dry run             every job lists what it would do
      6. Schedule            creates the Task Scheduler task

.PARAMETER TaskName
    Name of the scheduled task to create.

.EXAMPLE
    pwsh -ExecutionPolicy Bypass -File .\Setup.ps1
#>
param(
    [string]$TaskName = 'SharePoint Backup'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ProjectRoot = $PSScriptRoot
. (Join-Path $PSScriptRoot 'lib' 'Common.ps1')
. (Join-Path $PSScriptRoot 'lib' 'GraphAuth.ps1')
. (Join-Path $PSScriptRoot 'lib' 'GraphApi.ps1')
. (Join-Path $PSScriptRoot 'lib' 'BackupConfig.ps1')

$script:InstallDir  = $PSScriptRoot
$script:ConfigPath  = Join-Path $PSScriptRoot 'backup-config.psd1'
$script:TaskXmlPath = Join-Path $PSScriptRoot 'spbackup-task.xml'
$script:DAY_NAMES   = 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'
# Credential Manager entry -> the environment variable the tools read
$script:SETTING_ENV = [ordered]@{ TenantId = 'TENANT_ID'; ClientId = 'CLIENT_ID'; CertThumbprint = 'CERT_THUMBPRINT' }

# ─────────────────────────────────────────────────────────────────────────────
# Windows specifics.  Kept small and separate: the tests replace them.
# ─────────────────────────────────────────────────────────────────────────────
function Get-StoredSetting {
    <# Read SPBackup:<Name> from this account's Credential Manager ($null if absent). #>
    param([string]$Name)
    return [CredManager]::Read("SPBackup:$Name")
}

function Set-StoredSetting {
    param([string]$Name, [string]$Value)
    [CredManager]::Write("SPBackup:$Name", $Value)
}

function Get-CurrentUser {
    return [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
}

function New-BackupCertificate {
    <# Create the signing certificate in this account's store and return its thumbprint. #>
    param([string]$Subject)
    $cert = New-SelfSignedCertificate -Subject $Subject -CertStoreLocation 'Cert:\CurrentUser\My' `
        -KeyExportPolicy NonExportable -KeySpec Signature -KeyLength 2048 -NotAfter (Get-Date).AddYears(2)
    return [string]$cert.Thumbprint
}

function Invoke-DryRun {
    <# Run every job with --dry-run in a fresh process.  Returns its exit code. #>
    $arguments = '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$(Join-Path $script:InstallDir 'Run-Backups.ps1')`"", '-DryRun'
    return (Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $arguments -NoNewWindow -Wait -PassThru).ExitCode
}

function Test-BackupTask {
    param([string]$Name)
    schtasks.exe /Query /TN $Name 2>$null | Out-Null
    return $LASTEXITCODE -eq 0
}

function Register-BackupTask {
    <#
        Create (or replace) the task from $XmlPath.  schtasks asks for the
        account's password itself, so this script never handles it; it is
        started directly on the console so that its prompt is visible.
        Returns $true on success.
    #>
    param([string]$Name, [string]$XmlPath, [string]$User)
    $arguments = '/Create', '/TN', "`"$Name`"", '/XML', "`"$XmlPath`"", '/RU', "`"$User`"", '/RP', '*', '/F'
    return (Start-Process -FilePath 'schtasks.exe' -ArgumentList $arguments -NoNewWindow -Wait -PassThru).ExitCode -eq 0
}

# ─────────────────────────────────────────────────────────────────────────────
# Prompts
# ─────────────────────────────────────────────────────────────────────────────
function Read-Answer {
    <# Ask for a line of text; Enter accepts $Default. #>
    param([string]$Prompt, [string]$Default = '')
    $answer = (Read-Host "$Prompt$(if ($Default) { " [$Default]" })").Trim()
    return $(if ($answer) { $answer } else { $Default })
}

function Read-YesNo {
    param([string]$Prompt, [bool]$Default = $true)
    while ($true) {
        $answer = (Read-Host "$Prompt $(if ($Default) { '[Y/n]' } else { '[y/N]' })").Trim().ToLower()
        if (-not $answer)            { return $Default }
        if ($answer -in 'y', 'yes')  { return $true }
        if ($answer -in 'n', 'no')   { return $false }
    }
}

function Read-Secret {
    <# Prompt without echoing and return the plain text ('' if Enter was pressed). #>
    param([string]$Prompt)
    $secure = Read-Host $Prompt -AsSecureString
    $bstr   = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try {
        return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    } finally {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

function Read-Guid {
    param([string]$Prompt, [string]$Default = '')
    while ($true) {
        $answer = Read-Answer -Prompt $Prompt -Default $Default
        $guid   = [guid]::Empty
        if ([guid]::TryParse($answer, [ref]$guid)) { return $guid.ToString() }
        Write-Host '  That is not an ID: expected the form xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx.' -ForegroundColor Yellow
    }
}

function Write-Step {
    param([int]$Number, [string]$Title)
    Write-Host ''
    Write-Host "[$Number/6] $Title" -ForegroundColor Cyan
}

function Write-Ok      { param([string]$Text) Write-Host "  OK  $Text" -ForegroundColor Green }
function Write-Problem { param([string]$Text) Write-Host "  !!  $Text" -ForegroundColor Yellow }

# ─────────────────────────────────────────────────────────────────────────────
# Step 1: certificate
# ─────────────────────────────────────────────────────────────────────────────
function Export-PublicCertificate {
    <# Write the public half (.cer) for uploading to the app registration.  Returns its path. #>
    param([System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
    $dir  = Join-Path $script:InstallDir 'certs'
    $path = Join-Path $dir "spbackup-$([Environment]::MachineName).cer"
    [void][System.IO.Directory]::CreateDirectory($dir)
    [System.IO.File]::WriteAllBytes($path, $Certificate.Export('Cert'))
    return $path
}

function Invoke-CertificateStep {
    <#
        Keep the certificate already configured, or create one.  Sets
        $script:PublicCertPath, and $script:CertificateIsNew when the app
        registration does not know this certificate yet.
    #>
    Write-Step 1 'Certificate'
    $script:CertificateIsNew = $false
    $script:PublicCertPath   = $null

    $cert = $null
    try { $cert = Find-Certificate } catch {
        # Nothing configured yet is the normal first run; a stored thumbprint that no longer works is worth showing.
        if ($env:CERT_THUMBPRINT) { Write-Problem $_.Exception.Message }
    }

    if ($cert) {
        Write-Ok "$($cert.Subject), expires $($cert.NotAfter.ToString('yyyy-MM-dd')) ($($script:CertificateSource))"
        if (Read-YesNo '  Keep using this certificate?') {
            $script:PublicCertPath = Export-PublicCertificate $cert
            $cert.Dispose()
            return
        }
        $cert.Dispose()
    }

    Write-Host '  Creating a certificate in your certificate store. Its private key cannot be exported,'
    Write-Host '  so it works only for this account on this server.'
    $thumbprint = New-BackupCertificate -Subject "CN=spbackup-$([Environment]::MachineName)"
    Set-StoredSetting -Name 'CertThumbprint' -Value $thumbprint
    $env:CERT_THUMBPRINT = $thumbprint

    $cert = Find-Certificate
    $script:PublicCertPath   = Export-PublicCertificate $cert
    $script:CertificateIsNew = $true
    Write-Ok "Created $($cert.Subject), expires $($cert.NotAfter.ToString('yyyy-MM-dd'))"
    $cert.Dispose()
}

# ─────────────────────────────────────────────────────────────────────────────
# Step 2: app registration and sign-in check
# ─────────────────────────────────────────────────────────────────────────────
function Show-AppRegistrationHelp {
    Write-Host ''
    Write-Host '  One app registration serves every server; each server adds its own certificate.'
    Write-Host ''
    Write-Host '  1. Open https://entra.microsoft.com > Applications > App registrations.'
    Write-Host '     New registration: give it a name (e.g. "SharePoint Backup"), leave the other'
    Write-Host '     settings and click Register.  (Or open the existing registration.)'
    Write-Host '  2. Certificates & secrets > Certificates > Upload certificate, and choose:'
    Write-Host "       $($script:PublicCertPath)" -ForegroundColor White
    Write-Host '  3. API permissions > Add a permission > Microsoft Graph > Application permissions.'
    Write-Host '     Add Sites.Read.All and Files.Read.All, then click "Grant admin consent".'
    Write-Host '       - Lists with attachments also need SharePoint > Application permissions > Sites.Read.All.'
    Write-Host '       - Loop workspaces need one more command: see "SharePoint Embedded" in docs\app-registration.md.'
    Write-Host '       - That page also describes a narrower alternative, Sites.Selected.'
    Write-Host '  4. The Overview page shows the two IDs asked for next.'
    Write-Host ''
}

function Get-SignInHint {
    <# A plain-language cause for the common Entra sign-in errors ('' if unknown). #>
    param([string]$Message)
    switch -Regex ($Message) {
        'AADSTS700027' { return 'The certificate is not on this app registration, or not yet. Upload the .cer file under Certificates & secrets > Certificates. ' +
                                'If you have just uploaded it, wait: a new certificate can take up to 5 minutes to work, so retry every minute or so.' }
        'AADSTS700016' { return 'No app with that Application (client) ID exists in this tenant. Check both IDs.' }
        'AADSTS90002'  { return 'No tenant has that Directory (tenant) ID. Check it.' }
    }
    return ''
}

function Test-SignIn {
    <#
    .SYNOPSIS
        Request a Graph token and look at what it allows.
    .OUTPUTS
        Hashtable: Ok, Problem (what to fix, '' when Ok) and Roles.
    #>
    $script:CachedToken = $null   # always ask Entra, never a token from an earlier attempt
    try {
        $token = Get-GraphToken
    } catch {
        $message = $_.Exception.Message
        $hint    = Get-SignInHint $message
        return @{ Ok = $false; Roles = @(); Problem = "Sign-in failed.$(if ($hint) { " $hint" })`n      $(Get-ConciseErrorMessage $message)" }
    }

    $claims = Get-TokenClaims -Token $token
    $roles  = @(if ($claims -and $claims.PSObject.Properties['roles']) { $claims.roles })
    Write-Ok 'Signed in to Microsoft Entra ID with the certificate'

    if ($roles.Count -eq 0) {
        return @{ Ok = $false; Roles = $roles; Problem = 'The app has no permissions yet. Add them under API permissions and click "Grant admin consent".' }
    }
    $sites = @($roles | Where-Object { $_ -in 'Sites.Read.All', 'Sites.ReadWrite.All', 'Sites.FullControl.All' })
    $files = @($roles | Where-Object { $_ -in 'Files.Read.All', 'Files.ReadWrite.All' })
    if ($sites -and $files) {
        Write-Ok "Permissions: $($roles -join ', ')"
        try {
            $root = Invoke-GraphRequest -Uri "$($script:GRAPH_BASE)/sites/root?`$select=webUrl"
            Write-Ok "Connected to $(Get-SafeProp $root 'webUrl')"
        } catch {
            return @{ Ok = $false; Roles = $roles; Problem = "Signed in, but SharePoint did not answer: $(Get-ConciseErrorMessage $_.Exception.Message)" }
        }
        return @{ Ok = $true; Roles = $roles; Problem = '' }
    }
    if ('Sites.Selected' -in $roles) {
        Write-Ok 'Permission: Sites.Selected (the app reads only the sites you grant it; see docs\app-registration.md)'
        return @{ Ok = $true; Roles = $roles; Problem = '' }
    }
    $missing = @(if (-not $sites) { 'Sites.Read.All' }; if (-not $files) { 'Files.Read.All' })
    return @{ Ok = $false; Roles = $roles
              Problem = "Missing permission: $($missing -join ', '). Add it under API permissions and click `"Grant admin consent`"." }
}

function Invoke-AppRegistrationStep {
    <# Collect the tenant and client IDs and loop until sign-in works.  Returns $false if the user quits. #>
    Write-Step 2 'App registration'

    $haveIds = $env:TENANT_ID -and $env:CLIENT_ID
    if (-not $haveIds -or $script:CertificateIsNew) {
        Show-AppRegistrationHelp
        if ($haveIds) { [void](Read-Host '  Press Enter once the certificate is uploaded') }
    }

    while ($true) {
        if (-not $haveIds) {
            $env:TENANT_ID = Read-Guid -Prompt '  Directory (tenant) ID' -Default ([string]$env:TENANT_ID)
            $env:CLIENT_ID = Read-Guid -Prompt '  Application (client) ID' -Default ([string]$env:CLIENT_ID)
            Set-StoredSetting -Name 'TenantId' -Value $env:TENANT_ID
            Set-StoredSetting -Name 'ClientId' -Value $env:CLIENT_ID
            $haveIds = $true
        }

        Write-Host '  Checking sign-in...'
        $check = Test-SignIn
        if ($check.Ok) { return $true }

        Write-Problem $check.Problem
        Write-Host ''
        switch ((Read-Answer -Prompt '  [R]etry, show the [I]nstructions and re-enter the IDs, [C]ontinue anyway, or [Q]uit' -Default 'R').Substring(0, 1).ToUpper()) {
            'I' { Show-AppRegistrationHelp; $haveIds = $false }
            'C' { return $true }
            'Q' { return $false }
        }
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# Step 3: backup folder and email (backup-config.psd1)
# ─────────────────────────────────────────────────────────────────────────────
function ConvertTo-Psd1String {
    <# Quote a value for a .psd1 file. #>
    param([string]$Value)
    return "'" + $Value.Replace("'", "''") + "'"
}

function New-BackupConfigText {
    <#
    .SYNOPSIS
        The text of a new backup-config.psd1: the output folder, optional SMTP
        settings, and an empty Jobs list with examples to copy.
    .PARAMETER Smtp
        Server, Port, From, To (string[]) and User ('' for none), or $null for no email.
    #>
    param([string]$BackupBase, [hashtable]$Smtp)

    $smtpBlock = if ($Smtp) {
        $lines = @(
            '    # Email report after each run.  The password is in Credential Manager (Setup.ps1).'
            '    Smtp = @{'
            "        Server = $(ConvertTo-Psd1String $Smtp.Server)"
            "        Port   = $([int]$Smtp.Port)"
            "        From   = $(ConvertTo-Psd1String $Smtp.From)"
            $(if ($Smtp['User']) { "        User   = $(ConvertTo-Psd1String $Smtp['User'])" })
            "        To     = @($((@($Smtp.To) | ForEach-Object { ConvertTo-Psd1String $_ }) -join ', '))"
            '    }'
        )
        ($lines | Where-Object { $_ }) -join "`n"
    } else {
        '    # No email report.  To add one, copy the Smtp block from backup-config.example.psd1.'
    }

    return @"
# Configuration for Run-Backups.ps1, created by Setup.ps1.  It holds no secrets.
@{
    # Each job writes to its own 'Out' folder below this one; reports and
    # per-job logs go to orchestrator-logs.
    BackupBase = $(ConvertTo-Psd1String $BackupBase)

    # Days a library backup keeps previous versions of changed files, and files
    # deleted on SharePoint, in its archive folder.  0 = forever.
    RetainDays = 180

$smtpBlock

    # One block per backup.  Label and Out must be unique.
    #   Tool     library | list | loop
    #   Url      site, list or Loop workspace URL
    #   Out      output folder, relative to BackupBase
    #   Library  document library name            (library only)
    #   List     list name, if not in the URL     (list only, optional)
    #   Args     extra spbackup.ps1 flags, e.g. @('--verbose')   (optional)
    Jobs = @(
        # Remove the leading # from the examples you need, and edit them.

        # @{
        #     Label   = 'Team Site - Documents'
        #     Tool    = 'library'
        #     Url     = 'https://contoso.sharepoint.com/sites/TeamSite'
        #     Library = 'Documents'
        #     Out     = 'TeamSite\Documents'
        # }
        # @{
        #     Label = 'Project Tasks (List)'
        #     Tool  = 'list'
        #     Url   = 'https://contoso.sharepoint.com/sites/Projects/Lists/Tasks/AllItems.aspx'
        #     Out   = 'Lists\ProjectTasks'
        # }
        # @{
        #     Label = 'Team Wiki (Loop)'
        #     Tool  = 'loop'
        #     Url   = 'https://loop.cloud.microsoft/p/<your-loop-workspace-id>'
        #     Out   = 'TeamWiki'
        # }
    )
}
"@
}

function Read-NewBackupConfig {
    <# Ask for the output folder and email settings, and write backup-config.psd1. #>
    while ($true) {
        $backupBase = Read-Answer -Prompt '  Folder to store the backups in (e.g. D:\SharePointBackups)'
        if (-not [System.IO.Path]::IsPathFullyQualified($backupBase)) {
            Write-Host '  Give a full path, including the drive.' -ForegroundColor Yellow
            continue
        }
        try {
            [void][System.IO.Directory]::CreateDirectory($backupBase)
            break
        } catch {
            Write-Host "  Cannot create that folder: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    $smtp = $null
    if (Read-YesNo -Prompt '  Email a report after each run?' -Default $false) {
        $smtp = @{ Server = Read-Answer -Prompt '  SMTP server (e.g. smtp.office365.com)' }
        do { $port = Read-Answer -Prompt '  Port (STARTTLS is used)' -Default '587' } until ($port -match '^\d{1,5}$')
        $smtp.Port = [int]$port
        $smtp.From = Read-Answer -Prompt '  From address'
        $smtp.To   = @((Read-Answer -Prompt '  Send to (separate several with commas)') -split '[,;\s]+' | Where-Object { $_ })
        $user      = Read-Answer -Prompt "  SMTP user name ('none' if the server needs no sign-in)" -Default $smtp.From
        $smtp.User = if ($user -eq 'none') { '' } else { $user }
    }

    $text = (New-BackupConfigText -BackupBase $backupBase -Smtp $smtp) -replace "`r?`n", "`r`n"
    [System.IO.File]::WriteAllText($script:ConfigPath, $text)
    Write-Ok "Wrote $($script:ConfigPath)"
}

function Invoke-ConfigStep {
    <# Create or load backup-config.psd1, then set the SMTP password and send a test email.  Returns the config, or $null to stop. #>
    Write-Step 3 'Backup folder and email'

    if (-not (Test-Path -LiteralPath $script:ConfigPath)) { Read-NewBackupConfig }
    try {
        $config = Read-BackupConfig -Path $script:ConfigPath -AllowNoJobs
    } catch {
        Write-Problem "$($_.Exception.Message)`n      Fix it in $($script:ConfigPath), then run Setup again."
        return $null
    }
    Write-Ok "Backups go to $($config.BackupBase)"

    $smtp = $config.Smtp
    if (-not $smtp) {
        Write-Host '  Email report: off.  (To turn it on, add an Smtp block to backup-config.psd1; see backup-config.example.psd1.)'
        return $config
    }
    Write-Ok "Email report: $($smtp.To -join ', ') via $($smtp.Server):$($smtp.Port)"

    $password = ''
    if ($smtp.User) {
        $password = [string](Get-StoredSetting 'SmtpPassword')
        if (-not $password -or (Read-YesNo -Prompt "  A password for $($smtp.User) is stored. Replace it?" -Default $false)) {
            $entered = Read-Secret "  Password for $($smtp.User)"
            if ($entered) {
                Set-StoredSetting -Name 'SmtpPassword' -Value $entered
                $password = $entered
                Write-Ok 'Password stored in Credential Manager'
            }
        }
    }

    if (Read-YesNo '  Send a test email now?') {
        try {
            Send-ReportEmail -Smtp $smtp -Password $password -Subject "SharePoint backup: test email from $([Environment]::MachineName)" `
                -Body 'Email reports are working. This message was sent by Setup.ps1.'
            Write-Ok "Sent. Check that it arrived at $($smtp.To -join ', ')"
        } catch {
            Write-Problem ("The test email failed: $($_.Exception.GetBaseException().Message)`n" +
                           "      Correct the Smtp settings in backup-config.psd1 (or the password, by running Setup again).")
        }
    }
    return $config
}

# ─────────────────────────────────────────────────────────────────────────────
# Steps 4 and 5: jobs and dry run
# ─────────────────────────────────────────────────────────────────────────────
function Invoke-JobsStep {
    <# List the configured jobs.  Returns $false (after explaining how to add them) when there are none. #>
    param([hashtable]$Config)
    Write-Step 4 'Jobs'

    if ($Config.Jobs.Count -gt 0) {
        foreach ($job in $Config.Jobs) { Write-Ok "$($job.Label) ($($job.Tool))" }
        return $true
    }
    Write-Host '  There are no jobs yet. Open this file and add one block per library, list or'
    Write-Host '  Loop workspace; it contains examples to copy:'
    Write-Host "      $($script:ConfigPath)" -ForegroundColor White
    Write-Host ''
    Write-Host '  To see what there is to back up:'
    Write-Host '      pwsh .\spbackup.ps1 library enumerate --url <site URL>     libraries in one site'
    Write-Host '      pwsh .\spbackup.ps1 list enumerate --url <site URL>        lists in one site'
    Write-Host '      pwsh .\spbackup.ps1 library discover --as-config > backup-config-auto.psd1'
    Write-Host '                                                             ready-made jobs for every site'
    Write-Host ''
    Write-Host '  Then run Setup again: it will test the jobs and create the schedule.' -ForegroundColor Cyan
    return $false
}

function Invoke-DryRunStep {
    <# Offer a dry run of every job.  Returns $false if it failed and the user chose to stop. #>
    Write-Step 5 'Dry run'
    Write-Host '  A dry run signs in and lists what each job would back up. Nothing is downloaded.'
    Write-Host '  It reads the whole listing of each library, which takes a while for very large ones.'
    if (-not (Read-YesNo '  Run it now?')) { return $true }

    $exitCode = Invoke-DryRun
    if ($exitCode -eq 0) {
        Write-Ok 'Every job passed its dry run'
        return $true
    }
    Write-Problem 'At least one job had a problem; see the report above. Correct backup-config.psd1 and run Setup again.'
    return (Read-YesNo -Prompt '  Go on to the schedule anyway?' -Default $false)
}

# ─────────────────────────────────────────────────────────────────────────────
# Step 6: scheduled task
# ─────────────────────────────────────────────────────────────────────────────
function ConvertTo-TaskDays {
    <#
    .SYNOPSIS
        Turn 'daily' or a list such as 'Mon, Wed, Sat' into full day names,
        Monday first.  Throws on anything it does not recognise.
    #>
    param([string]$Text)
    $wanted = $Text.Trim().ToLower()
    if ($wanted -in 'daily', 'every day', 'all') { return $script:DAY_NAMES }

    $chosen = foreach ($word in ($wanted -split '[,;\s]+' | Where-Object { $_ })) {
        $day = @($script:DAY_NAMES | Where-Object { $word.Length -ge 3 -and $_.ToLower().StartsWith($word) })
        if ($day.Count -ne 1) { throw "'$word' is not a day of the week." }
        $day[0]
    }
    if (-not $chosen) { throw 'No days given.' }
    return @($script:DAY_NAMES | Where-Object { $_ -in $chosen })
}

function New-BackupTaskXml {
    <#
    .SYNOPSIS
        Task Scheduler XML for a task that runs the orchestrator headless.
    .DESCRIPTION
        Runs whether or not the user is logged on, never two at once, with no
        time limit (a first backup can take days) and at priority 4: the
        default of 7 gives the process low disk priority, which can slow a
        backup enormously on a busy disk.  The Task Scheduler window cannot
        set the priority, and resets it when the task is edited there.
    .PARAMETER Days
        Full day names, from ConvertTo-TaskDays.
    .PARAMETER Time
        Start time, HH:mm.
    #>
    param(
        [string]$User,
        [string[]]$Days,
        [string]$Time,
        [string]$PwshPath,
        [string]$InstallDir
    )
    $escape    = { param($text) [System.Security.SecurityElement]::Escape($text) }
    $runScript = Join-Path $InstallDir 'Run-Backups.ps1'
    $schedule  = if ($Days.Count -eq 7) {
        '<ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>'
    } else {
        "<ScheduleByWeek><DaysOfWeek>$(($Days | ForEach-Object { "<$_ />" }) -join '')</DaysOfWeek><WeeksInterval>1</WeeksInterval></ScheduleByWeek>"
    }
    return @"
<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>SharePoint backup (Run-Backups.ps1). Created by Setup.ps1; run it again to change the schedule.</Description>
  </RegistrationInfo>
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>$((Get-Date).ToString('yyyy-MM-dd'))T$($Time):00</StartBoundary>
      <Enabled>true</Enabled>
      $schedule
    </CalendarTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>$(& $escape $User)</UserId>
      <LogonType>Password</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <AllowHardTerminate>true</AllowHardTerminate>
    <StartWhenAvailable>false</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>false</RunOnlyIfNetworkAvailable>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <RunOnlyIfIdle>false</RunOnlyIfIdle>
    <WakeToRun>false</WakeToRun>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Priority>4</Priority>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>$(& $escape $PwshPath)</Command>
      <Arguments>-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$(& $escape $runScript)" -Headless</Arguments>
      <WorkingDirectory>$(& $escape $InstallDir)</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
"@
}

function Invoke-ScheduleStep {
    <# Ask when to run and create the scheduled task. #>
    Write-Step 6 'Schedule'
    $user = Get-CurrentUser

    if (Test-BackupTask -Name $TaskName) {
        Write-Ok "The scheduled task '$TaskName' exists"
        if (-not (Read-YesNo -Prompt '  Replace it with a new schedule?' -Default $false)) { return }
    }

    $days = $null
    while (-not $days) {
        try { $days = @(ConvertTo-TaskDays (Read-Answer -Prompt "  Which days should it run? 'daily', or e.g. Mon,Wed,Sat" -Default 'daily')) }
        catch { Write-Host "  $($_.Exception.Message)" -ForegroundColor Yellow }
    }
    $time = $null
    while (-not $time) {
        $answer = Read-Answer -Prompt '  Start time, 24-hour' -Default '23:00'
        if ($answer -match '^([01]?\d|2[0-3]):([0-5]\d)$') { $time = '{0:00}:{1}' -f [int]$Matches[1], $Matches[2] }
        else { Write-Host '  Give the time as HH:mm, e.g. 23:00.' -ForegroundColor Yellow }
    }

    $xml = New-BackupTaskXml -User $user -Days $days -Time $time -PwshPath (Get-Process -Id $PID).Path -InstallDir $script:InstallDir
    [System.IO.File]::WriteAllText($script:TaskXmlPath, $xml, [System.Text.Encoding]::Unicode)

    $when    = "$(if ($days.Count -eq 7) { 'every day' } else { $days -join ', ' }) at $time"
    $command = "schtasks /Create /TN `"$TaskName`" /XML `"$($script:TaskXmlPath)`" /RU `"$user`" /RP * /F"
    Write-Host "  The task will run $when as $user, whether or not anyone is logged on."
    Write-Host '  Windows needs that account''s password to do so, and asks for it itself.'
    if (-not (Read-YesNo '  Create the task now?')) {
        Write-Host "  To create it later:  $command"
        return
    }
    if (Register-BackupTask -Name $TaskName -XmlPath $script:TaskXmlPath -User $user) {
        Write-Ok "Task '$TaskName' created: $when"
        Write-Host '  Change the schedule by running Setup again. Editing the task in Task Scheduler'
        Write-Host '  resets its priority, which can make backups much slower.'
    } else {
        Write-Problem "The task was not created. After fixing the cause, run:`n      $command"
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# Entry point
# ─────────────────────────────────────────────────────────────────────────────
function Invoke-Setup {
    Write-Host ''
    Write-Host '=== SharePoint Backup setup ===' -ForegroundColor Cyan
    Write-Host "  Running as: $(Get-CurrentUser)"
    Write-Host '  Everything is stored for this account only, so the scheduled backup must run'
    Write-Host '  as this account. You can stop at any time and run Setup again.'

    foreach ($name in $script:SETTING_ENV.Keys) {
        [Environment]::SetEnvironmentVariable($script:SETTING_ENV[$name], (Get-StoredSetting $name))
    }

    Invoke-CertificateStep
    if (-not (Invoke-AppRegistrationStep)) { return }
    $config = Invoke-ConfigStep
    if (-not $config) { return }
    if (-not (Invoke-JobsStep -Config $config)) { return }
    if (-not (Invoke-DryRunStep)) { return }
    Invoke-ScheduleStep

    Write-Host ''
    Write-Host 'Setup is complete.' -ForegroundColor Green
    Write-Host '  To run a backup now and watch it:   pwsh .\Run-Backups.ps1'
    Write-Host '  The first run downloads everything. For a large library, see'
    Write-Host '  "First run of a large library" in docs\windows.md before you start.'
    Write-Host "  Reports and logs:  $(Join-Path $config.BackupBase 'orchestrator-logs')"
    Write-Host ''
}

# Run when invoked directly (not dot-sourced)
if ($MyInvocation.InvocationName -ne '.') {
    if (-not $IsWindows) {
        Write-Host 'Setup.ps1 is for Windows. On Linux, follow docs/linux.md.' -ForegroundColor Yellow
        exit 1
    }
    # Files from a downloaded zip are marked as coming from the internet, which
    # makes PowerShell refuse to run them outside this setup.
    Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -File | Where-Object Extension -in '.ps1', '.psd1' |
        Unblock-File -ErrorAction SilentlyContinue
    . (Join-Path $PSScriptRoot 'lib' 'Load-Credentials.ps1') -AllowMissing   # defines [CredManager]
    $env:SMTP_PASSWORD = $null
    Invoke-Setup
}
