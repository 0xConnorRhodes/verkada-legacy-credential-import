<#
.SYNOPSIS
    Adds legacy access card numbers to Verkada Command access users
    under every candidate facility code.

.DESCRIPTION
    A legacy access control system export often carries each person's
    card number but no facility code. When badges were bought in
    batches over years, several facility codes are in circulation and
    there is no record of which code a given badge carries.

    This script matches legacy card owners ("Last, First") to Verkada
    Command access users by name, then adds each card number once
    under every candidate facility code. One combination is the real
    badge, so the person has a working credential immediately. The
    extra combinations correspond to badges that do not exist. With
    auto-deactivate of unused credentials enabled in Command, the
    never-used combinations deactivate on their own over time,
    leaving the one real credential.

    Dry run is the default: it performs the merge and writes exactly
    what live mode would attempt, without an API key, without
    importing verkadaModule, and without connecting. Live writes
    require the explicit -Live switch.

.PARAMETER LegacyCsv
    Path to the legacy export CSV. Required columns: "Card Owner"
    (in "Last, First" form) and "Card Data" (the card number).

.PARAMETER CommandUsersCsv
    Path to the Verkada Command access users CSV. Required columns:
    firstName, lastName, and email.

.PARAMETER FacilityCodes
    The candidate facility codes, for example -FacilityCodes 101,202.
    Required. Empty entries are rejected and duplicates are removed.

.PARAMETER CardType
    The credential card type to add. Defaults to HID34.

.PARAMETER ConfigPath
    Path to a config.env file holding VERKADA_API_KEY. Defaults to
    config.env beside this script. The VERKADA_API_KEY environment
    variable takes precedence. Only used in live mode.

.PARAMETER OutputCsv
    Where to write the per-credential results. Defaults to a
    timestamped credential-import-output CSV in the current folder.

.PARAMETER UnmatchedCsv
    Where to write legacy rows that did not match, with a reason for
    each. Defaults to a timestamped credential-import-unmatched CSV
    in the current folder.

.PARAMETER Live
    Actually add the credentials through the Verkada API. Without
    this switch the script is a dry run and writes nothing to
    Verkada.

.EXAMPLE
    ./Add-LegacyCardCredentials.ps1 -LegacyCsv examples/legacy-cards.csv -CommandUsersCsv examples/command-users.csv -FacilityCodes 101,202

    Dry run against the synthetic examples. Writes the output and
    unmatched CSVs and prints summary counts.

.EXAMPLE
    ./Add-LegacyCardCredentials.ps1 -LegacyCsv legacy.csv -CommandUsersCsv command-users.csv -FacilityCodes 101,202 -Live

    Live run. Reads the API key from config.env or the
    VERKADA_API_KEY environment variable and adds one credential per
    matched person per facility code.

.NOTES
    Live mode requires PowerShell 7 and the verkadaModule module:
    https://github.com/bepsoccer/verkadaModule
#>
[CmdletBinding()]
param(
    [string]$LegacyCsv,
    [string]$CommandUsersCsv,
    [string[]]$FacilityCodes,
    [string]$CardType = 'HID34',
    [string]$ConfigPath,
    [string]$OutputCsv,
    [string]$UnmatchedCsv,
    [switch]$Live
)

function Get-NameKey {
    param(
        [AllowEmptyString()][string]$FirstName,
        [AllowEmptyString()][string]$LastName
    )
    $first = ([string]$FirstName).Trim().ToLowerInvariant()
    $last = ([string]$LastName).Trim().ToLowerInvariant()
    return "$last,$first"
}

function Assert-CsvColumns {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string[]]$RequiredColumns,
        [Parameter(Mandatory = $true)][string]$Description
    )
    if (-not (Test-Path -LiteralPath $Path)) {
        throw "$Description CSV not found: $Path"
    }
    $headerLine = Get-Content -LiteralPath $Path -TotalCount 1
    if ([string]::IsNullOrWhiteSpace($headerLine)) {
        throw "$Description CSV is empty: $Path"
    }
    $headers = @($headerLine.TrimStart([char]0xFEFF) -split ',' |
        ForEach-Object { $_.Trim().Trim('"').ToLowerInvariant() })
    foreach ($column in $RequiredColumns) {
        if ($headers -notcontains $column.ToLowerInvariant()) {
            throw "$Description CSV is missing required column '$column': $Path"
        }
    }
}

function Resolve-FacilityCodes {
    param([string[]]$FacilityCodes)

    $codes = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in @($FacilityCodes)) {
        foreach ($part in ([string]$entry -split ',')) {
            $code = $part.Trim()
            if ([string]::IsNullOrWhiteSpace($code)) {
                throw 'Facility codes must not be empty.'
            }
            if (-not $codes.Contains($code)) {
                $codes.Add($code)
            }
        }
    }
    if ($codes.Count -eq 0) {
        throw 'At least one facility code is required. Pass -FacilityCodes with the candidate codes for the badges in circulation.'
    }
    return , $codes.ToArray()
}

function Merge-CardData {
    <#
    .SYNOPSIS
        Matches legacy card rows to Command users by normalized name.
        Returns matched rows, unmatched rows with reasons, and counts.
        Duplicate names on either side are ambiguous and are reported,
        never guessed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][array]$LegacyRows,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][array]$CommandUsers
    )

    # Command users grouped by normalized name key, so duplicates are
    # visible instead of silently overwriting a lookup entry.
    $commandByKey = @{}
    foreach ($user in $CommandUsers) {
        if ([string]::IsNullOrWhiteSpace([string]$user.firstName) -or
            [string]::IsNullOrWhiteSpace([string]$user.lastName)) {
            continue
        }
        $key = Get-NameKey -FirstName $user.firstName -LastName $user.lastName
        if (-not $commandByKey.ContainsKey($key)) {
            $commandByKey[$key] = [System.Collections.Generic.List[object]]::new()
        }
        $commandByKey[$key].Add($user)
    }

    # Parse legacy owners first so duplicate legacy names are known
    # before any matching happens.
    $parsed = [System.Collections.Generic.List[object]]::new()
    $legacyKeyCounts = @{}
    foreach ($row in $LegacyRows) {
        $owner = [string]$row.'Card Owner'
        $cardNumber = ([string]$row.'Card Data').Trim()
        $entry = [pscustomobject]@{
            Row        = $row
            Owner      = $owner
            CardNumber = $cardNumber
            Key        = $null
            Reason     = $null
        }
        if ([string]::IsNullOrWhiteSpace($owner)) {
            $entry.Reason = 'Missing card owner'
        }
        elseif ([string]::IsNullOrWhiteSpace($cardNumber)) {
            $entry.Reason = 'Missing card number'
        }
        else {
            $parts = $owner -split ',', 2
            if ($parts.Count -lt 2 -or
                [string]::IsNullOrWhiteSpace($parts[0]) -or
                [string]::IsNullOrWhiteSpace($parts[1])) {
                $entry.Reason = 'Invalid card owner format, expected "Last, First"'
            }
            else {
                $entry.Key = Get-NameKey -FirstName $parts[1] -LastName $parts[0]
                if (-not $legacyKeyCounts.ContainsKey($entry.Key)) {
                    $legacyKeyCounts[$entry.Key] = 0
                }
                $legacyKeyCounts[$entry.Key]++
            }
        }
        $parsed.Add($entry)
    }

    $matched = [System.Collections.Generic.List[object]]::new()
    $unmatched = [System.Collections.Generic.List[object]]::new()
    $ambiguousCount = 0

    foreach ($entry in $parsed) {
        $reason = $entry.Reason
        if (-not $reason) {
            if ($legacyKeyCounts[$entry.Key] -gt 1) {
                $reason = 'Ambiguous: duplicate name in the legacy export'
                $ambiguousCount++
            }
            elseif (-not $commandByKey.ContainsKey($entry.Key)) {
                $reason = 'No matching Command user'
            }
            elseif ($commandByKey[$entry.Key].Count -gt 1) {
                $reason = 'Ambiguous: duplicate name among Command users'
                $ambiguousCount++
            }
            elseif ([string]::IsNullOrWhiteSpace([string]$commandByKey[$entry.Key][0].email)) {
                $reason = 'Matching Command user has no email'
            }
        }

        if ($reason) {
            $unmatched.Add([pscustomobject]@{
                'Card Owner' = $entry.Owner
                'Card Data'  = $entry.CardNumber
                Reason       = $reason
            })
        }
        else {
            $matched.Add([pscustomobject]@{
                Email      = ([string]$commandByKey[$entry.Key][0].email).Trim()
                CardNumber = $entry.CardNumber
            })
        }
    }

    return [pscustomobject]@{
        Matched        = $matched.ToArray()
        Unmatched      = $unmatched.ToArray()
        AmbiguousCount = $ambiguousCount
    }
}

function Get-VerkadaApiKey {
    param([string]$ConfigPath)

    if (-not [string]::IsNullOrWhiteSpace($env:VERKADA_API_KEY)) {
        return $env:VERKADA_API_KEY.Trim()
    }
    if ($ConfigPath -and (Test-Path -LiteralPath $ConfigPath)) {
        foreach ($line in Get-Content -LiteralPath $ConfigPath) {
            $trimmed = $line.Trim()
            if ($trimmed -match '^VERKADA_API_KEY\s*=\s*(.+)$') {
                return $Matches[1].Trim().Trim('"').Trim("'")
            }
        }
    }
    return $null
}

function Invoke-CredentialAdds {
    <#
    .SYNOPSIS
        Produces one result row per matched person per facility code.
        In dry run every row is DRY_RUN. In live mode each add is
        attempted through the supplied action; one failure records a
        FAILED row with the error and the run continues.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][array]$Matched,
        [Parameter(Mandatory = $true)][string[]]$FacilityCodes,
        [Parameter(Mandatory = $true)][string]$CardType,
        [switch]$Live,
        [hashtable]$AccessUsersByEmail,
        [scriptblock]$AddCardAction
    )

    $results = [System.Collections.Generic.List[object]]::new()
    foreach ($person in $Matched) {
        foreach ($facilityCode in $FacilityCodes) {
            $entry = [pscustomobject]@{
                Email        = $person.Email
                CardNumber   = $person.CardNumber
                FacilityCode = $facilityCode
                CardType     = $CardType
                Status       = ''
                Error        = ''
            }

            if (-not $Live) {
                $entry.Status = 'DRY_RUN'
                Write-Host "[DRY RUN] Would add card: Email=$($person.Email) | CardNumber=$($person.CardNumber) | FacilityCode=$facilityCode | CardType=$CardType"
            }
            else {
                $emailKey = $person.Email.ToLowerInvariant()
                if (-not $AccessUsersByEmail -or -not $AccessUsersByEmail.ContainsKey($emailKey)) {
                    $entry.Status = 'USER_NOT_FOUND'
                    Write-Warning "Could not find Verkada access user with email: $($person.Email)"
                }
                else {
                    try {
                        $userId = $AccessUsersByEmail[$emailKey].user_id
                        & $AddCardAction -UserId $userId -CardType $CardType `
                            -FacilityCode $facilityCode -CardNumber $person.CardNumber
                        $entry.Status = 'ADDED'
                        Write-Host "[ADDED] Email=$($person.Email) | UserId=$userId | CardNumber=$($person.CardNumber) | FacilityCode=$facilityCode | CardType=$CardType"
                    }
                    catch {
                        $entry.Status = 'FAILED'
                        $entry.Error = $_.Exception.Message
                        Write-Warning "Failed to add card for $($person.Email) (facility code $facilityCode): $($_.Exception.Message)"
                    }
                }
            }
            $results.Add($entry)
        }
    }
    return , $results.ToArray()
}

function Export-ResultCsv {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][array]$Rows,
        [Parameter(Mandatory = $true)][string[]]$Columns,
        [Parameter(Mandatory = $true)][string]$Path
    )
    if ($Rows.Count -gt 0) {
        $Rows | Select-Object $Columns |
            Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding utf8
    }
    else {
        # Still write the header so downstream tooling sees the shape.
        $header = ($Columns | ForEach-Object { '"' + $_ + '"' }) -join ','
        Set-Content -LiteralPath $Path -Value $header -Encoding utf8
    }
}

function Invoke-LegacyCredentialImport {
    [CmdletBinding()]
    param(
        [string]$LegacyCsv,
        [string]$CommandUsersCsv,
        [string[]]$FacilityCodes,
        [string]$CardType = 'HID34',
        [string]$ConfigPath,
        [string]$OutputCsv,
        [string]$UnmatchedCsv,
        [switch]$Live
    )

    if ([string]::IsNullOrWhiteSpace($LegacyCsv)) {
        throw 'Pass -LegacyCsv with the path to the legacy export CSV.'
    }
    if ([string]::IsNullOrWhiteSpace($CommandUsersCsv)) {
        throw 'Pass -CommandUsersCsv with the path to the Command access users CSV.'
    }
    $codes = Resolve-FacilityCodes -FacilityCodes $FacilityCodes

    Assert-CsvColumns -Path $LegacyCsv -Description 'Legacy' `
        -RequiredColumns @('Card Owner', 'Card Data')
    Assert-CsvColumns -Path $CommandUsersCsv -Description 'Command users' `
        -RequiredColumns @('firstName', 'lastName', 'email')

    $legacyRows = @(Import-Csv -LiteralPath $LegacyCsv)
    $commandUsers = @(Import-Csv -LiteralPath $CommandUsersCsv)

    $merge = Merge-CardData -LegacyRows $legacyRows -CommandUsers $commandUsers

    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    if ([string]::IsNullOrWhiteSpace($OutputCsv)) {
        $OutputCsv = "credential-import-output-$stamp.csv"
    }
    if ([string]::IsNullOrWhiteSpace($UnmatchedCsv)) {
        $UnmatchedCsv = "credential-import-unmatched-$stamp.csv"
    }

    $results = $null
    if (-not $Live) {
        $results = Invoke-CredentialAdds -Matched $merge.Matched `
            -FacilityCodes $codes -CardType $CardType
    }
    else {
        $apiKey = Get-VerkadaApiKey -ConfigPath $ConfigPath
        if ([string]::IsNullOrWhiteSpace($apiKey)) {
            throw 'Live mode needs an API key: set VERKADA_API_KEY in config.env (see config.example.env) or in the environment.'
        }
        Import-Module verkadaModule -ErrorAction Stop
        Connect-Verkada -x_api_key $apiKey
        $accessUsers = @(Read-VerkadaAccessUsers -version v1)

        $usersByEmail = @{}
        foreach ($user in $accessUsers) {
            $email = ([string]$user.email).Trim().ToLowerInvariant()
            if ($email -and -not $usersByEmail.ContainsKey($email)) {
                $usersByEmail[$email] = $user
            }
        }

        $addCard = {
            param($UserId, $CardType, $FacilityCode, $CardNumber)
            Add-VerkadaAccessUserCard -userId $UserId -cardType $CardType `
                -facilityCode "$FacilityCode" -cardNumber "$CardNumber"
        }
        $results = Invoke-CredentialAdds -Matched $merge.Matched `
            -FacilityCodes $codes -CardType $CardType -Live `
            -AccessUsersByEmail $usersByEmail -AddCardAction $addCard
    }

    Export-ResultCsv -Rows $results -Path $OutputCsv `
        -Columns @('Email', 'CardNumber', 'FacilityCode', 'CardType', 'Status', 'Error')
    Export-ResultCsv -Rows $merge.Unmatched -Path $UnmatchedCsv `
        -Columns @('Card Owner', 'Card Data', 'Reason')

    $summary = [pscustomobject]@{
        Matched      = $merge.Matched.Count
        Unmatched    = $merge.Unmatched.Count
        Ambiguous    = $merge.AmbiguousCount
        Attempted    = $results.Count
        Added        = @($results | Where-Object Status -eq 'ADDED').Count
        Failed       = @($results | Where-Object Status -eq 'FAILED').Count
        OutputCsv    = $OutputCsv
        UnmatchedCsv = $UnmatchedCsv
        Live         = [bool]$Live
    }

    Write-Host "Output written to $OutputCsv"
    Write-Host "Unmatched rows written to $UnmatchedCsv"
    Write-Host ("Summary: matched={0} unmatched={1} ambiguous={2} attempted={3} added={4} failed={5}" -f `
        $summary.Matched, $summary.Unmatched, $summary.Ambiguous, `
        $summary.Attempted, $summary.Added, $summary.Failed)
    return $summary
}

# Run the main flow only when executed, not when dot-sourced by tests.
if ($MyInvocation.InvocationName -ne '.') {
    if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
        $ConfigPath = Join-Path $PSScriptRoot 'config.env'
    }
    Invoke-LegacyCredentialImport -LegacyCsv $LegacyCsv `
        -CommandUsersCsv $CommandUsersCsv -FacilityCodes $FacilityCodes `
        -CardType $CardType -ConfigPath $ConfigPath -OutputCsv $OutputCsv `
        -UnmatchedCsv $UnmatchedCsv -Live:$Live
}
