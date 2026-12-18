# Verkada Legacy Credential Import

A PowerShell tool that migrates legacy access card numbers into
Verkada Command when facility codes are unknown, adding each card
under every candidate facility code.

## The problem

I wrote this at Verkada to unblock a customer migration. The legacy
access control system export gave each person's access card number
but no facility code at all. The customer had bought badges in
batches over roughly a decade, so several different facility codes
were in circulation, with no way to know which code each person's
badge carried. People were effectively locked out and could not get
started in the new building.

## The fix

For each user, add the known card number to their Verkada Command
access user once under every candidate facility code. One of those
combinations is the real badge, so everyone has a working credential
immediately. The extra combinations correspond to badges that do not
exist. With auto-deactivate of unused credentials enabled, the
never-used combinations deactivate on their own over time, leaving
the one real credential.

## How it works

1. Reads the legacy export CSV (card owner in "Last, First" form,
   plus the card number).
2. Reads the Verkada Command access users CSV (first name, last
   name, email).
3. Matches legacy card owners to Command users by normalized first
   and last name (trimmed, case-insensitive). Duplicate names on
   either side are ambiguous: they are reported in the unmatched
   file, never guessed. Unmatched and invalid-format rows are also
   written there, each with a reason.
4. For every matched person, produces one credential per candidate
   facility code.
5. In live mode, connects to Verkada once, reads the access users
   once, looks each person up by email, and adds the credentials.
   One failed add records a FAILED status with the error and the run
   continues.

Dry run is the default. It performs the merge and writes exactly
what live mode would attempt, with no API key, no module import, and
no connection. Live writes require the explicit `-Live` switch.

## Requirements

- PowerShell 7.
- Live mode only: the
  [verkadaModule](https://github.com/bepsoccer/verkadaModule)
  PowerShell module, installed and importable as `verkadaModule`.
- Live mode only: a Verkada API key with Access Control write
  access.

## Setup

Copy `config.example.env` to `config.env` and fill in your API key:

```powershell
Copy-Item config.example.env config.env
```

Create the key in Verkada Command under Admin, then API Keys, and
give it Access Control write access. `config.env` is gitignored and
must never be committed. The `VERKADA_API_KEY` environment variable
also works and takes precedence over the file.

## Input formats

Legacy export CSV. Required columns are `Card Owner` and
`Card Data`:

```csv
"Card Owner","Card Data"
"Example, Alice",100001
"Example, Bob",100002
```

Command access users CSV. Required columns are `firstName`,
`lastName`, and `email`:

```csv
firstName,lastName,email
Alice,Example,alice.example@example.com
Bob,Example,bob.example@example.com
```

Small synthetic examples are in `examples/`. The example facility
codes used below, 101 and 202, are placeholders. Use the real
candidate codes for the badge batches in circulation at your site,
from badge order records or the legacy vendor's documentation.

## Usage

Dry run first, against the examples:

```powershell
./Add-LegacyCardCredentials.ps1 `
    -LegacyCsv examples/legacy-cards.csv `
    -CommandUsersCsv examples/command-users.csv `
    -FacilityCodes 101,202
```

Review the output CSV (one row per matched person per facility
code, status `DRY_RUN`) and the unmatched CSV (every legacy row
that did not match, with a reason). Fix name mismatches and
ambiguous duplicates in the source data, then dry run again.

When the dry run looks right, run it live with your real files:

```powershell
./Add-LegacyCardCredentials.ps1 `
    -LegacyCsv legacy.csv `
    -CommandUsersCsv command-users.csv `
    -FacilityCodes 101,202 `
    -Live
```

Parameters:

- `-LegacyCsv` and `-CommandUsersCsv`: input paths, required.
- `-FacilityCodes`: candidate facility codes, required. Duplicates
  are removed.
- `-CardType`: credential card type, defaults to `HID34`.
- `-ConfigPath`: path to `config.env`, defaults to `config.env`
  beside the script.
- `-OutputCsv` and `-UnmatchedCsv`: result paths, default to
  timestamped files in the current folder.
- `-Live`: actually add credentials. Without it, dry run.

## Outputs

The output CSV has one row per credential combination: `Email`,
`CardNumber`, `FacilityCode`, `CardType`, `Status`, and `Error`.
Statuses are `DRY_RUN`, `ADDED`, `USER_NOT_FOUND` (the matched email
has no access user in Command), and `FAILED` (the add was attempted
and the API returned an error, kept in the `Error` column).

The unmatched CSV has `Card Owner`, `Card Data`, and `Reason` for
every legacy row that did not produce credentials.

Each run ends with summary counts: matched, unmatched, ambiguous,
attempted, added, and failed.

## Cleanup: auto-deactivate unused credentials

The extra facility code combinations are the point of the tool, and
cleaning them up is part of the procedure, not an afterthought:

1. Before or right after the live import, enable auto-deactivate
   for unused credentials in your Verkada Command access control
   settings, with a window long enough for everyone to badge in at
   least once.
2. Each person badges in with their real badge. That combination is
   used, so it stays active.
3. The combinations that correspond to badges that do not exist are
   never used, so they deactivate on their own when the window
   passes.
4. Check back after the window and confirm each person is left with
   the one real credential. Anyone who never badged in during the
   window may need their credential re-added or reactivated.

## Safety notes

- Always dry run first and read both output files before going
  live.
- Test live mode on a small subset of users first, and confirm
  their badges work before importing everyone.
- The extra combinations are non-existent badges. They cannot be
  presented at a reader, but they are real credential records until
  auto-deactivate removes them, so do the cleanup step above.
- Keep customer CSVs, output files, and `config.env` out of version
  control. The `.gitignore` in this repo covers them; keep it that
  way in any copy you work from.
- Ambiguous names are never guessed. Resolve duplicates in the
  source data by hand so credentials land on the right person.

## Tests

Plain PowerShell tests, no Pester, no network, no API:

```powershell
pwsh -NoProfile -File tests/Test-AddLegacyCardCredentials.ps1
```

They cover the merge, unmatched and ambiguous handling, column
validation, facility code handling, config parsing, live-mode
statuses with a fake add action, and a full dry run against
`examples/`.

## License

MIT. See `LICENSE`.
