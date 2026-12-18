<#
.SYNOPSIS
    Plain PowerShell tests for Add-LegacyCardCredentials.ps1.
    No Pester, no network, no API. Exits non-zero on any failure.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$scriptPath = Join-Path $repoRoot 'Add-LegacyCardCredentials.ps1'

# Dot-sourcing must load the functions without running the main flow.
. $scriptPath

$script:passed = 0
$script:failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Name)
    if ($Condition) {
        $script:passed++
        Write-Host "PASS: $Name"
    }
    else {
        $script:failed++
        Write-Host "FAIL: $Name"
    }
}

function Assert-Equal {
    param($Expected, $Actual, [string]$Name)
    Assert-True ($Expected -eq $Actual) "$Name (expected '$Expected', got '$Actual')"
}

$tempDir = Join-Path ([System.IO.Path]::GetTempPath()) `
    ("legacy-credential-import-tests-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempDir | Out-Null

try {
    # --- Merge: match, unmatched, ambiguous, invalid format ---
    $legacy = @(
        [pscustomobject]@{ 'Card Owner' = 'Example, Alice'; 'Card Data' = '100001' }
        [pscustomobject]@{ 'Card Owner' = ' example ,  BOB '; 'Card Data' = '100002' }
        [pscustomobject]@{ 'Card Owner' = 'Sample, Carol'; 'Card Data' = '100003' }
        [pscustomobject]@{ 'Card Owner' = 'Duplicate, Dana'; 'Card Data' = '100004' }
        [pscustomobject]@{ 'Card Owner' = 'Twin, Erin'; 'Card Data' = '100005' }
        [pscustomobject]@{ 'Card Owner' = 'Twin, Erin'; 'Card Data' = '100006' }
        [pscustomobject]@{ 'Card Owner' = 'NoCommaName'; 'Card Data' = '100007' }
        [pscustomobject]@{ 'Card Owner' = ''; 'Card Data' = '100008' }
        [pscustomobject]@{ 'Card Owner' = 'Example, Frank'; 'Card Data' = '' }
    )
    $command = @(
        [pscustomobject]@{ firstName = 'Alice'; lastName = 'Example'; email = 'alice.example@example.com' }
        [pscustomobject]@{ firstName = 'Bob'; lastName = 'Example'; email = 'bob.example@example.com' }
        [pscustomobject]@{ firstName = 'Dana'; lastName = 'Duplicate'; email = 'dana.one@example.com' }
        [pscustomobject]@{ firstName = 'Dana'; lastName = 'Duplicate'; email = 'dana.two@example.com' }
        [pscustomobject]@{ firstName = 'Erin'; lastName = 'Twin'; email = 'erin.twin@example.com' }
    )
    $merge = Merge-CardData -LegacyRows $legacy -CommandUsers $command

    Assert-Equal 2 $merge.Matched.Count 'merge matches two people'
    Assert-Equal 'alice.example@example.com' $merge.Matched[0].Email 'merge keeps the matched email'
    Assert-Equal '100002' $merge.Matched[1].CardNumber 'merge normalizes case and whitespace'
    Assert-Equal 7 $merge.Unmatched.Count 'merge reports every unmatched row'
    Assert-Equal 3 $merge.AmbiguousCount 'merge counts ambiguous rows on both sides'

    $reasons = @($merge.Unmatched | ForEach-Object { $_.Reason })
    Assert-True ($reasons -contains 'No matching Command user') 'unmatched reason: no match'
    Assert-True ($reasons -contains 'Ambiguous: duplicate name among Command users') 'unmatched reason: duplicate Command name'
    Assert-True ($reasons -contains 'Ambiguous: duplicate name in the legacy export') 'unmatched reason: duplicate legacy name'
    Assert-True ($reasons -contains 'Invalid card owner format, expected "Last, First"') 'unmatched reason: invalid format'
    Assert-True ($reasons -contains 'Missing card owner') 'unmatched reason: missing owner'
    Assert-True ($reasons -contains 'Missing card number') 'unmatched reason: missing card number'

    # --- Facility codes: required, de-duplicated ---
    $codes = Resolve-FacilityCodes -FacilityCodes @('101', '202', '101')
    Assert-Equal 2 $codes.Count 'facility codes are de-duplicated'
    $codesFromString = Resolve-FacilityCodes -FacilityCodes @('101,202')
    Assert-Equal 2 $codesFromString.Count 'comma-separated facility codes split'

    $threw = $false
    try { Resolve-FacilityCodes -FacilityCodes @() | Out-Null }
    catch { $threw = $_.Exception.Message -match 'facility code is required' }
    Assert-True $threw 'empty facility codes are rejected'

    $threw = $false
    try { Resolve-FacilityCodes -FacilityCodes @('101', ' ') | Out-Null }
    catch { $threw = $_.Exception.Message -match 'must not be empty' }
    Assert-True $threw 'blank facility code entries are rejected'

    # --- Column validation names the missing column ---
    $badCsv = Join-Path $tempDir 'bad.csv'
    Set-Content -LiteralPath $badCsv -Value @('Card Owner,Number', '"Example, Alice",100001')
    $threw = $false
    try {
        Assert-CsvColumns -Path $badCsv -Description 'Legacy' `
            -RequiredColumns @('Card Owner', 'Card Data')
    }
    catch { $threw = $_.Exception.Message -match "missing required column 'Card Data'" }
    Assert-True $threw 'column validation names the missing column'

    # --- API key from config file ---
    $configPath = Join-Path $tempDir 'config.env'
    Set-Content -LiteralPath $configPath -Value @('# comment', 'VERKADA_API_KEY=test-key-123')
    $savedKey = $env:VERKADA_API_KEY
    try {
        Remove-Item Env:VERKADA_API_KEY -ErrorAction SilentlyContinue
        Assert-Equal 'test-key-123' (Get-VerkadaApiKey -ConfigPath $configPath) 'API key read from config.env'
        $env:VERKADA_API_KEY = 'env-key-456'
        Assert-Equal 'env-key-456' (Get-VerkadaApiKey -ConfigPath $configPath) 'environment API key takes precedence'
    }
    finally {
        if ($null -eq $savedKey) {
            Remove-Item Env:VERKADA_API_KEY -ErrorAction SilentlyContinue
        }
        else {
            $env:VERKADA_API_KEY = $savedKey
        }
    }

    # --- Live adds: ADDED, USER_NOT_FOUND, FAILED, run continues ---
    $matched = @(
        [pscustomobject]@{ Email = 'alice.example@example.com'; CardNumber = '100001' }
        [pscustomobject]@{ Email = 'ghost.example@example.com'; CardNumber = '100009' }
        [pscustomobject]@{ Email = 'bob.example@example.com'; CardNumber = '100002' }
    )
    $usersByEmail = @{
        'alice.example@example.com' = [pscustomobject]@{ user_id = 'user-alice' }
        'bob.example@example.com'   = [pscustomobject]@{ user_id = 'user-bob' }
    }
    $fakeAdd = {
        param($UserId, $CardType, $FacilityCode, $CardNumber)
        if ($UserId -eq 'user-bob') { throw 'simulated API failure' }
    }
    $liveResults = Invoke-CredentialAdds -Matched $matched `
        -FacilityCodes @('101') -CardType 'HID34' -Live `
        -AccessUsersByEmail $usersByEmail -AddCardAction $fakeAdd
    Assert-Equal 3 $liveResults.Count 'live mode produces one row per person per code'
    Assert-Equal 'ADDED' $liveResults[0].Status 'live mode records ADDED'
    Assert-Equal 'USER_NOT_FOUND' $liveResults[1].Status 'live mode records USER_NOT_FOUND'
    Assert-Equal 'FAILED' $liveResults[2].Status 'live mode records FAILED and continues'
    Assert-Equal 'simulated API failure' $liveResults[2].Error 'live mode keeps the error text'

    # --- Full dry run against the synthetic examples ---
    $outputCsv = Join-Path $tempDir 'output.csv'
    $unmatchedCsv = Join-Path $tempDir 'unmatched.csv'
    $summary = & $scriptPath `
        -LegacyCsv (Join-Path $repoRoot 'examples/legacy-cards.csv') `
        -CommandUsersCsv (Join-Path $repoRoot 'examples/command-users.csv') `
        -FacilityCodes @('101', '202', '101') `
        -OutputCsv $outputCsv -UnmatchedCsv $unmatchedCsv

    Assert-Equal 2 $summary.Matched 'dry run summary: matched'
    Assert-Equal 2 $summary.Unmatched 'dry run summary: unmatched'
    Assert-Equal 1 $summary.Ambiguous 'dry run summary: ambiguous'
    Assert-Equal 4 $summary.Attempted 'dry run summary: attempted is matched times codes'
    Assert-Equal 0 $summary.Added 'dry run summary: nothing added'
    Assert-Equal 0 $summary.Failed 'dry run summary: nothing failed'

    $outputRows = @(Import-Csv -LiteralPath $outputCsv)
    Assert-Equal 4 $outputRows.Count 'dry run writes one row per person per facility code'
    Assert-True (@($outputRows | Where-Object Status -ne 'DRY_RUN').Count -eq 0) 'dry run rows are all DRY_RUN'
    Assert-True (@($outputRows | Where-Object FacilityCode -eq '101').Count -eq 2) 'dry run covers facility code 101'
    Assert-True (@($outputRows | Where-Object FacilityCode -eq '202').Count -eq 2) 'dry run covers facility code 202'
    Assert-True (@($outputRows | Where-Object CardType -ne 'HID34').Count -eq 0) 'dry run defaults to HID34'

    $unmatchedRows = @(Import-Csv -LiteralPath $unmatchedCsv)
    Assert-Equal 2 $unmatchedRows.Count 'dry run writes the unmatched file'
    Assert-True (@($unmatchedRows | Where-Object { $_.Reason -match 'Ambiguous' }).Count -eq 1) 'unmatched file carries the ambiguous reason'
    Assert-True (@($unmatchedRows | Where-Object { $_.Reason -eq 'No matching Command user' }).Count -eq 1) 'unmatched file carries the no-match reason'
}
finally {
    Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "Tests: $script:passed passed, $script:failed failed"
if ($script:failed -gt 0) { exit 1 }
exit 0
