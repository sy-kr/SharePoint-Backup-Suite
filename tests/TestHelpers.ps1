# Minimal test helpers (no Pester dependency).  Dot-source, call Test / Assert-*,
# then finish with Complete-Tests, which sets the exit code.

$script:TestFailures = 0
$script:TestCount    = 0

function Test {
    param([string]$Name, [scriptblock]$Body)
    $script:TestCount++
    try {
        & $Body
        Write-Host "PASS  $Name" -ForegroundColor Green
    } catch {
        $script:TestFailures++
        Write-Host "FAIL  $Name" -ForegroundColor Red
        Write-Host "      $($_.Exception.Message)"
        Write-Host "      $(($_.ScriptStackTrace -split "`n")[0])"
    }
}

function Assert-Equal {
    param($Expected, $Actual, [string]$What = 'value')
    if ($Expected -ne $Actual) { throw "${What}: expected <$Expected>, got <$Actual>" }
}

function Assert-True {
    param($Condition, [string]$What)
    if (-not $Condition) { throw "Expected: $What" }
}

function Complete-Tests {
    Write-Host ''
    Write-Host "$($script:TestCount - $script:TestFailures) of $script:TestCount passed"
    exit $(if ($script:TestFailures) { 1 } else { 0 })
}
