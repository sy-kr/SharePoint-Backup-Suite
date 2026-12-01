#!/usr/bin/env pwsh
# Tests for Setup.ps1.  The Windows-only pieces (Credential Manager, the
# certificate cmdlet, Task Scheduler) and the network are replaced by fakes;
# every prompt is answered from a queue, and an unexpected prompt fails the test.
#
#   pwsh tests/Test-Setup.ps1

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "spbackup-setup-tests-$PID"
[void](New-Item -ItemType Directory -Path $tempRoot -Force)
# Off Windows the user certificate store is a folder under HOME; point it at the temp directory.
if (-not $IsWindows) { $env:HOME = $tempRoot }

. (Join-Path (Split-Path -Parent $PSScriptRoot) 'Setup.ps1')
. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

$script:ProjectRoot = $tempRoot
$script:InstallDir  = $tempRoot
$script:ConfigPath  = Join-Path $tempRoot 'backup-config.psd1'
$script:TaskXmlPath = Join-Path $tempRoot 'spbackup-task.xml'

# ── Fakes ────────────────────────────────────────────────────────────────────
$script:Store        = @{}        # Credential Manager
$script:Calls        = [System.Collections.Generic.List[string]]::new()
$script:Answers      = [System.Collections.Generic.Queue[string]]::new()
$script:TokenRoles   = [System.Collections.Generic.Queue[object]]::new()   # one entry per sign-in; the last one repeats
$script:TaskExists   = $false
$script:Certificates = @()

function Get-StoredSetting { param([string]$Name) return $script:Store[$Name] }
function Set-StoredSetting { param([string]$Name, [string]$Value) $script:Store[$Name] = $Value }
function Get-CurrentUser   { return 'CONTOSO\svc-backup' }

function New-BackupCertificate {
    param([string]$Subject)
    $rsa     = [System.Security.Cryptography.RSA]::Create(2048)
    $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
        $Subject, $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256,
        [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $cert  = $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddDays(-1), [DateTimeOffset]::UtcNow.AddYears(2))
    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
    $store.Open('ReadWrite')
    try { $store.Add($cert) } finally { $store.Close() }
    $script:Certificates += $cert
    $script:Calls.Add('certificate')
    return $cert.Thumbprint
}

function Get-GraphToken {
    # A token whose payload carries the next set of roles (or throws the next error).
    $next = if ($script:TokenRoles.Count -gt 1) { $script:TokenRoles.Dequeue() } else { $script:TokenRoles.Peek() }
    if ($next -is [string] -and $next -match '^AADSTS') { throw $next }
    $payload = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes((@{ roles = @($next) } | ConvertTo-Json -Compress)))
    return "e30.$($payload.TrimEnd('=').Replace('+', '-').Replace('/', '_')).sig"
}

function Invoke-GraphRequest { return [pscustomobject]@{ webUrl = 'https://contoso.sharepoint.com' } }
function Send-ReportEmail    { param($Smtp, $Password, $Subject, $Body) $script:Calls.Add("email to $($Smtp.To -join '+') as $($Smtp.User)/$Password") }
function Invoke-DryRun       { $script:Calls.Add('dry run'); return 0 }
function Test-BackupTask     { param($Name) return $script:TaskExists }
function Register-BackupTask { param($Name, $XmlPath, $User) $script:Calls.Add("task '$Name' for $User"); $script:TaskExists = $true; return $true }

function Read-Host {
    param([Parameter(Position = 0)][string]$Prompt, [switch]$AsSecureString)
    if ($script:Answers.Count -eq 0) { throw "Unexpected prompt: $Prompt" }
    return $script:Answers.Dequeue()
}
function Read-Secret { param([string]$Prompt) return (Read-Host $Prompt) }

function Start-Setup {
    <# Run the whole setup with these answers; returns everything it printed. #>
    param([string[]]$Answers)
    $script:Calls.Clear()
    $script:Answers.Clear()
    foreach ($answer in $Answers) { $script:Answers.Enqueue($answer) }
    $output = (Invoke-Setup 6>&1 | Out-String)
    Assert-Equal 0 $script:Answers.Count 'answers left unused'
    return $output
}

$ALL_PERMISSIONS = 'Sites.Read.All', 'Files.Read.All'
$TENANT = '11111111-2222-3333-4444-555555555555'
$CLIENT = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'

try {
    Test 'a first run creates the certificate, checks sign-in, writes the config and stops for jobs' {
        $script:TokenRoles.Enqueue($ALL_PERMISSIONS)
        $backupBase = Join-Path $tempRoot 'backups'

        $output = Start-Setup @(
            $TENANT, $CLIENT                              # the two IDs
            $backupBase                                   # folder
            'y', 'smtp.example.com', '', 'backups@example.com', 'a@example.com, b@example.com', ''   # email settings
            "pass'word"                                   # SMTP password
            ''                                            # send a test email: yes
        )

        Assert-Equal $TENANT $script:Store['TenantId'] 'stored tenant ID'
        Assert-Equal $CLIENT $script:Store['ClientId'] 'stored client ID'
        Assert-Equal $script:Certificates[0].Thumbprint $script:Store['CertThumbprint'] 'stored thumbprint'
        Assert-Equal "pass'word" $script:Store['SmtpPassword'] 'stored SMTP password'

        $cer = Join-Path $tempRoot 'certs' "spbackup-$([Environment]::MachineName).cer"
        Assert-True (Test-Path -LiteralPath $cer) 'the public certificate is exported for upload'
        Assert-True ($output -match [regex]::Escape($cer)) 'the instructions name the file to upload'
        Assert-True ($output -notmatch "pass'word") 'the password is never printed'

        $config = Read-BackupConfig -Path $script:ConfigPath -AllowNoJobs
        Assert-Equal $backupBase $config.BackupBase 'BackupBase'
        Assert-Equal 180 $config.RetainDays 'RetainDays'
        Assert-Equal 587 $config.Smtp.Port 'default port'
        Assert-Equal 'a@example.com b@example.com' ($config.Smtp.To -join ' ') 'recipients'
        Assert-Equal 'backups@example.com' $config.Smtp.User 'user defaults to the From address'
        Assert-Equal 0 $config.Jobs.Count 'no jobs yet'

        Assert-Equal "certificate; email to a@example.com+b@example.com as backups@example.com/pass'word" ($script:Calls -join '; ') 'actions taken'
        Assert-True ($output -match 'There are no jobs yet') 'explains how to add jobs'
    }

    Test 'running again keeps what is in place, then dry-runs the jobs and creates the task' {
        $text = [System.IO.File]::ReadAllText($script:ConfigPath)
        $job  = "    Jobs = @(`r`n        @{ Label = 'Docs'; Tool = 'library'; Url = 'https://contoso.sharepoint.com/sites/x'; Library = 'Documents'; Out = 'x' }"
        [System.IO.File]::WriteAllText($script:ConfigPath, $text.Replace("    Jobs = @(", $job))
        $storeBefore = $script:Store | ConvertTo-Json

        $output = Start-Setup @(
            ''              # keep the certificate
            '', 'n'         # keep the SMTP password; no test email
            ''              # dry run: yes
            'sat, mon,wed'  # days
            '2:30'          # time
            ''              # create the task: yes
        )

        Assert-Equal $storeBefore ($script:Store | ConvertTo-Json) 'stored settings are untouched'
        Assert-Equal "dry run; task 'SharePoint Backup' for CONTOSO\svc-backup" ($script:Calls -join '; ') 'actions taken'
        Assert-True ($output -match 'Setup is complete') 'reaches the end'

        $task = [xml][System.IO.File]::ReadAllText($script:TaskXmlPath)
        $ns   = [System.Xml.XmlNamespaceManager]::new($task.NameTable)
        $ns.AddNamespace('t', 'http://schemas.microsoft.com/windows/2004/02/mit/task')
        $get  = { param($xpath) $task.SelectSingleNode($xpath, $ns) }
        Assert-Equal 'Monday Wednesday Saturday' ((& $get '//t:DaysOfWeek').ChildNodes.Name -join ' ') 'days, in week order'
        Assert-True ((& $get '//t:StartBoundary').InnerText -match 'T02:30:00$') 'start time'
        Assert-Equal '4' (& $get '//t:Priority').InnerText 'priority'
        Assert-Equal 'PT0S' (& $get '//t:ExecutionTimeLimit').InnerText 'no time limit'
        Assert-Equal 'IgnoreNew' (& $get '//t:MultipleInstancesPolicy').InnerText 'never two at once'
        Assert-Equal 'CONTOSO\svc-backup' (& $get '//t:UserId').InnerText 'runs as the account that ran setup'
        Assert-True ((& $get '//t:Arguments').InnerText -match 'Run-Backups\.ps1" -Headless$') 'runs the orchestrator headless'
    }

    Test 'a sign-in problem is explained and the check can be retried' {
        $script:TokenRoles.Clear()
        $script:TokenRoles.Enqueue('AADSTS700027: The certificate with identifier used to sign the client assertion is not registered on application.')
        $script:TokenRoles.Enqueue(@())                    # signed in, but no permissions granted
        $script:TokenRoles.Enqueue(@('Sites.Read.All'))    # one of the two
        $script:TokenRoles.Enqueue($ALL_PERMISSIONS)
        $script:Answers.Clear()
        foreach ($answer in '', '', '') { $script:Answers.Enqueue($answer) }   # retry three times

        $script:CertificateIsNew = $false
        $output = (& { $script:SignInResult = Invoke-AppRegistrationStep } 6>&1 | Out-String)

        Assert-True $script:SignInResult 'the step succeeds once sign-in does'
        Assert-True ($output -match 'not on this app registration') 'explains an unknown certificate'
        Assert-True ($output -match 'no permissions yet') 'explains missing consent'
        Assert-True ($output -match 'Missing permission: Files\.Read\.All') 'names the missing permission'
        Assert-True ($output -match 'Connected to https://contoso\.sharepoint\.com') 'ends connected'
    }

    Test 'day lists are understood, and nonsense is rejected' {
        Assert-Equal 7 @(ConvertTo-TaskDays 'Daily').Count 'daily'
        Assert-Equal 'Tuesday Friday Sunday' ((ConvertTo-TaskDays 'sunday; FRI tue') -join ' ') 'names in any order and case'
        foreach ($bad in 'm', 'someday', '') {
            $threw = $false
            try { [void](ConvertTo-TaskDays $bad) } catch { $threw = $true }
            Assert-True $threw "'$bad' is rejected"
        }
    }
} finally {
    if ($script:Certificates) {
        $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
        $store.Open('ReadWrite')
        foreach ($cert in $script:Certificates) { $store.Remove($cert); $cert.Dispose() }
        $store.Close()
    }
    foreach ($name in 'TENANT_ID', 'CLIENT_ID', 'CERT_THUMBPRINT') { [Environment]::SetEnvironmentVariable($name, $null) }
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
}

Complete-Tests
