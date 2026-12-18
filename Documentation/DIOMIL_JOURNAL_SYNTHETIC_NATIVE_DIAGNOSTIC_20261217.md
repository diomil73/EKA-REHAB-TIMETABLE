# DIOMIL | Disposable Journal Persistence Native Diagnostic

> **CI GREEN (17 Dec 2026):** Exact executable test commit `1dc4f177e553620cdb12e7aa882165bf2c2b53f6` passed GitHub Actions run `50139029627`: 4/4 SUCCESS (full regression on Windows and Ubuntu, synthetic safety on both). The two-variant native COM diagnostic is now ready for the **operator PC test** using the disposable-only PowerShell block below. **Operator native results now GREEN for both fictional paths:** NORMAL exit 0, journal readback PREPARED → INPUT_AND_LEDGER_COMMITTED → PROJECTIONS_VERIFIED → REPLACEMENTS_RESOLVED; PENDING exit 0, same sequence with PENDING_OPERATOR_DECISION before REPLACEMENTS_RESOLVED. Both reported `SYNTHETIC_JOURNAL_NATIVE_PERSISTENCE=GREEN`, `PRODUCTION_APPLY_INVOKED=NO`, `OPERATION_LEVEL_ROLLBACK=NOT_TESTED`, `REAL_BUSINESS_PHASE_EVIDENCE=NOT_TESTED`. Local output names: `DIOMIL_JOURNAL_NORMAL_20261217_213330_240.xlsx` and `DIOMIL_JOURNAL_PENDING_20261217_213455_899.xlsx` under local `Excel/previews`. These outcomes are operator-reported, not independently accessed files in this session. **No need to rerun this same check.**

## Purpose and exact scope

Source: `Python/tools/diagnose_daily_input_journal_revisions_native.py`. This is a Windows Excel COM diagnostic that creates **one new fictional .xlsx workbook**, with a protected, veryHidden `DAILY_INPUT_JOURNAL`. By default it stages PREPARED -> INPUT_AND_LEDGER_COMMITTED -> PROJECTIONS_VERIFIED -> REPLACEMENTS_RESOLVED using only fictional metadata. The optional `--pending-decision` path stages PENDING_OPERATOR_DECISION between projections and replacements, then records fictional `manual_completed` resolution. Following each stage it performs Save / Close / independent macro-disabled read-only Excel reopen, compares the full journal and checks unchanged file bytes during the independent readback. The writer is a separately created Excel instance and the current journal prefix is rechecked before a subsequent append.

**IMPORTANT:** The names of these stages are test data only. No actual DAILY_INPUT, ledger, MASTER, therapist, replacement, archive or patient data are changed. This does **not** prove the phase requirements, authorize a verifier attestation, provide COMPLETE/ROLLED_BACK, verify full-operation rollback, or make the H10 demo functional. The production Apply gate remains locked.

## CI / execution gates

- Run repository CI at the exact test commit `daaf9d32d9a61c09b9d1e661da1246f55d23fec3` before operator native use.
- Execute on **Windows with native Microsoft Excel and pywin32**, only when the operator PC is available.
- Use an unused path under `Excel/previews`; the script **refuses an existing file** and never overwrites it.
- Never point the script at `Rehab_Center_System_v27_1.xlsm`, H10, a production .xlsm, or any real patient file.
- No macros are executed. Leave generated outputs intact on any failure.

## Safe operator PowerShell command (when CI green)

```powershell
$repo = Join-Path $HOME 'Documents\GitHub\EKA-REHAB-TIMETABLE'
if (!(Test-Path -LiteralPath $repo -PathType Container)) { throw 'SAFETY STOP: Repo missing' }
$branch = 'work/afternoon-medical-scope-20261115'
if ((git -C $repo branch --show-current) -ne $branch) { throw 'SAFETY STOP: Unexpected branch' }
if (git -C $repo status --porcelain) { throw 'SAFETY STOP: Preserve nonclean worktree' }
git -C $repo fetch origin $branch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fetch failed' }
git -C $repo merge --ff-only ('origin/' + $branch)
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fast-forward failed' }
$script = Join-Path $repo 'Python\tools\diagnose_daily_input_journal_revisions_native.py'
$dir = Join-Path $repo 'Excel\previews'
if (!(Test-Path -LiteralPath $script -PathType Leaf)) { throw 'SAFETY STOP: Native diagnostic missing' }
if (!(Test-Path -LiteralPath $dir -PathType Container)) { throw 'SAFETY STOP: Preview directory missing' }
$output = Join-Path $dir ('DIOMIL_SYNTHETIC_JOURNAL_REVISIONS_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff') + '.xlsx')
if (Test-Path -LiteralPath $output) { throw 'SAFETY STOP: Output already exists' }
python $script --output $output
$nativeCode = $LASTEXITCODE
"JOURNAL_SYNTHETIC_NATIVE_EXIT_CODE=$nativeCode"
"OUTPUT=$output"
if ($nativeCode -ne 0) { throw 'SAFETY STOP: Preserve native diagnostic output' }
$pendingOutput = Join-Path $dir ('DIOMIL_SYNTHETIC_JOURNAL_PENDING_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff') + '.xlsx')
if (Test-Path -LiteralPath $pendingOutput) { throw 'SAFETY STOP: Pending output already exists' }
python $script --output $pendingOutput --pending-decision
$pendingCode = $LASTEXITCODE
"JOURNAL_SYNTHETIC_PENDING_EXIT_CODE=$pendingCode"
"PENDING_OUTPUT=$pendingOutput"
if ($pendingCode -ne 0) { throw 'SAFETY STOP: Preserve pending diagnostic output' }
```

## Interpretation

Expected success markers: `SYNTHETIC_JOURNAL_NATIVE_PERSISTENCE=GREEN`, `PRODUCTION_APPLY_INVOKED=NO`, `OPERATION_LEVEL_ROLLBACK=NOT_TESTED` and `REAL_BUSINESS_PHASE_EVIDENCE=NOT_TESTED`. Record the actual exit code. This is a journal-persistence engineering gate only, **not** the final functional demo gate. If any step fails, preserve the synthetic .xlsx and the sanitized diagnostic output; no attempt to claim rollback.

## Next real functional work

Independently verify the full business effects of each durable phase, trust the phase evidence through a truly separate verifier/root, maintain one operation-level snapshot/recovery owner, and run injected-failure rollback acceptance. Only then authorize integration into a disposable H10 candidate, with separately approved real-data operator evaluation.

> **17 Dec applied archive source/test gate: 4/4 GREEN.** Exact executable test commit `4f44754480c182325c4ffdcf73337f0acf76ba70`, Actions run `50141939131`: full regression Windows/Ubuntu and synthetic safety Windows/Ubuntu all SUCCESS. This qualifies the fictional `.xlsx` diagnostic for operator PC execution, **not** operational Apply or archive-phase acceptance.

## Next isolated native check: fictional Applied Archive (not Apply)

New source-only tool: `Python/tools/diagnose_daily_input_applied_archive_native.py`. It creates a **new fictional macro-free .xlsx** with a single `DAILY_INPUT_APPLIED` chunk and an empty fictional DAILY_INPUT grid encoded in the applied archive. An independent native Excel instance opens it read-only with macros disabled. The verifier compares OOXML plus native exact chunk history and confirms unchanged workbook bytes. **No real patient file, H10, VBA Apply, rollback or clinical finalization is opened or executed.** Run it only if the latest code/test commit for the tool has 4/4 SUCCESS CI.

```powershell
$repo = Join-Path $HOME 'Documents\GitHub\EKA-REHAB-TIMETABLE'
$branch = 'work/afternoon-medical-scope-20261115'
if (!(Test-Path -LiteralPath $repo -PathType Container)) { throw 'SAFETY STOP: Repo missing' }
if ((git -C $repo branch --show-current) -ne $branch) { throw 'SAFETY STOP: Wrong branch' }
if (git -C $repo diff --name-only) { throw 'SAFETY STOP: Tracked edits present' }
if (git -C $repo diff --cached --name-only) { throw 'SAFETY STOP: Staged edits present' }
git -C $repo fetch origin $branch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fetch failed' }
git -C $repo merge --ff-only "origin/$branch"
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fast-forward failed, preserve files' }
$script = Join-Path $repo 'Python\tools\diagnose_daily_input_applied_archive_native.py'
$dir = Join-Path $repo 'Excel\previews'
if (!(Test-Path -LiteralPath $script -PathType Leaf)) { throw 'SAFETY STOP: Tool absent' }
if (!(Test-Path -LiteralPath $dir -PathType Container)) { throw 'SAFETY STOP: Preview folder absent' }
$output = Join-Path $dir ('DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff') + '.xlsx')
if (Test-Path -LiteralPath $output) { throw 'SAFETY STOP: Output collision' }
python $script --output $output
$code = $LASTEXITCODE
"APPLIED_ARCHIVE_SYNTHETIC_NATIVE_EXIT_CODE=$code"
"OUTPUT=$output"
if ($code -ne 0) { throw 'SAFETY STOP: Preserve fictional output for forensics' }
```

Expected success marker: `SYNTHETIC_APPLIED_ARCHIVE_NATIVE=GREEN` with `PHASE_ATTESTATION=NOT_AUTHORIZED`, `PRODUCTION_APPLY_INVOKED=NO`, and `OPERATION_LEVEL_ROLLBACK=NOT_TESTED`. This is **another technical subgate**, not a claim that the operational `APPLIED_ARCHIVE_VERIFIED` phase has passed.

> **OPERATOR NATIVE APPLIED ARCHIVE GREEN (17 Dec 2026):** The operator ran the isolated synthetic `.xlsx` diagnostic after fast-forward to `204e874b` and reported `SYNTHETIC_APPLIED_ARCHIVE_NATIVE=GREEN`, `ARCHIVE_DATES=1`, `ARCHIVE_ROWS=1`, `WORKBOOK_READONLY_VERIFICATION=GREEN`, `APPLIED_ARCHIVE_SYNTHETIC_NATIVE_EXIT_CODE=0`. The output is `Excel/previews/DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_20261217_214842_720.xlsx` on the operator PC. `PRODUCTION_APPLY_INVOKED=NO`, `OPERATION_LEVEL_ROLLBACK=NOT_TESTED`, `PHASE_ATTESTATION=NOT_AUTHORIZED`. **This native subgate is now accepted; do not rerun without a material source change.** No real H10 workbook has been opened by this diagnostic.

## Subsequent isolated fictional FAILED journal branch

The existing `diagnose_daily_input_journal_revisions_native.py` now accepts `--fictional-failure`, mutually exclusive with `--pending-decision`. This intentionally creates a **fresh separate** fictional `.xlsx` and verifies PREPARED → INPUT_AND_LEDGER_COMMITTED → FAILED with a saved, reopened journal at each transition. It must **not** create a `ROLLED_BACK` marker because independent recovery of the whole workbook has not happened. It cannot authorize production Apply or full rollback. The previously passing NORMAL/PENDING test outputs remain GREEN and need no retest.

When its exact commit has 4/4 CI SUCCESS, a Windows operator may execute only:

```powershell
$repo = Join-Path $HOME 'Documents\GitHub\EKA-REHAB-TIMETABLE'
$branch = 'work/afternoon-medical-scope-20261115'
if (!(Test-Path -LiteralPath $repo -PathType Container)) { throw 'SAFETY STOP: Repo missing' }
if ((git -C $repo branch --show-current) -ne $branch) { throw 'SAFETY STOP: Wrong branch' }
if (git -C $repo diff --name-only) { throw 'SAFETY STOP: Tracked worktree modified' }
if (git -C $repo diff --cached --name-only) { throw 'SAFETY STOP: Staged changes exist' }
git -C $repo fetch origin $branch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fetch failed' }
git -C $repo merge --ff-only "origin/$branch"
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fast-forward failed' }
$script = Join-Path $repo 'Python\tools\diagnose_daily_input_journal_revisions_native.py'
$dir = Join-Path $repo 'Excel\previews'
if (!(Test-Path -LiteralPath $script -PathType Leaf)) { throw 'SAFETY STOP: Tool absent' }
if (!(Test-Path -LiteralPath $dir -PathType Container)) { throw 'SAFETY STOP: Preview directory absent' }
$output = Join-Path $dir ('DIOMIL_SYNTHETIC_JOURNAL_FAILED_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff') + '.xlsx')
if (Test-Path -LiteralPath $output) { throw 'SAFETY STOP: Output collision' }
python $script --output $output --fictional-failure
$code = $LASTEXITCODE
"JOURNAL_FAILED_NATIVE_EXIT_CODE=$code"
"OUTPUT=$output"
if ($code -ne 0) { throw 'SAFETY STOP: Preserve fictional output for forensics' }
```

This branch is another journal persistence subtest, **not** an operation rollback test. Keep its saved bytes if a failure occurs.

> **18 Dec 2026 operator confirmation, fictional FAILED native branch: GREEN.** Reported `SYNTHETIC_JOURNAL_REVISIONS_READBACK=PREPARED,INPUT_AND_LEDGER_COMMITTED,FAILED`, `SYNTHETIC_JOURNAL_NATIVE_PERSISTENCE=GREEN`, `JOURNAL_FAILED_NATIVE_EXIT_CODE=0`, `PRODUCTION_APPLY_INVOKED=NO`, `OPERATION_LEVEL_ROLLBACK=NOT_TESTED`, `REAL_BUSINESS_PHASE_EVIDENCE=NOT_TESTED`. Retained operator-local output: `Excel/previews/DIOMIL_SYNTHETIC_JOURNAL_FAILED_20261218_205445_083.xlsx`. This closes the **fictional FAILED persistence/readback subgate only**. It does not assert verified recovery or authorize `ROLLED_BACK`. **NORMAL/PENDING/FAILED Journal and Applied Archive synthetic native readback are all GREEN. Do not request these again without a material source change.**
