# DIOMIL — Five-adapter Restore native acceptance gate
Date: 2026-12-13

## Current source checkpoint

- Branch: `work/afternoon-medical-scope-20261115`
- Exact HEAD: `5b67cfacd60818acc432a8891e3042a3e41cf77e`
- Exact-head GitHub Actions run: `49115157685`, SUCCESS, all 4 jobs green.
- Windows complete regression: 3,759 passed, 30 warnings.
- Ubuntu complete regression: 3,758 passed, 1 skipped, 28 warnings.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.
- Commit: [5b67cfacd60818acc432a8891e3042a3e41cf77e](https://github.com/diomil73/EKA-REHAB-TIMETABLE/commit/5b67cfacd60818acc432a8891e3042a3e41cf77e)

No native Excel test has been run for this checkpoint yet.

## What is prepared

The disposable native diagnostic is:
`Python/tools/diagnose_daily_restore_production_adapters_native.py`

It creates new fictional XLSM fixtures in a fresh output directory and exercises:
1. One successful five-adapter transaction through the actual in-session bridge.
2. Five independent fault injections, each raised immediately after the selected adapter's `commit_owned_state()` has completed.
3. Full transaction rollback, save, close, read-only reopen, and durable state verification for each injected failure.
4. Save, close, read-only reopen, and durable state verification for the successful commit.

The fixture uses the real production-specific adapters in fixed order:
- `DAILY_REPLACEMENT_FACTS`
- `DAILY_CHANGE_LEDGER`
- `THERAPIST_DAILY`
- `MASTER_SCHEDULE`
- `DAILY_STATISTICS`

The ledger fixture now uses `ChangeType=replacement`, so the test exercises the newly supported replacement Restore row control rather than only patient-absence history.

The read-only reopen assertions cover:
- Facts immutable A:I fields, selected J/Status, and VeryHidden visibility.
- Ledger immutable A:I fields, J/Status, K/RestoredAt, L/DisplayRow, and VeryHidden visibility.
- Therapist schedule sentinels, patient-centric patch, exact daily-panel anchor/content, A:G widths, foreign controls and OnAction values, bulk Restore controls, and active row controls after rollback.
- Master 11-column formula templates and out-of-schema N/P sentinels.
- Statistics title, A:C headers, all ten report keys/values, column widths, and D-column sentinels.
- VBA project persistence.

The diagnostic explicitly binds its own `DispatchEx` Excel application to the in-session bridge. This avoids an ambiguous `GetActiveObject` lookup attaching to another Excel instance if the operator already has Excel open. The ordinary production CLI path still uses `GetActiveObject` when no application object is supplied.

## Safety boundary

- Only new synthetic workbooks are opened.
- No existing workbook is opened.
- No real patient data is used.
- Macros are enabled only inside the synthetic diagnostic Excel instance to run the reviewed ledger renderer.
- The diagnostic does not call `RunAuthoritativeRestore`, Restore, Apply, or production write paths.
- The VBA guard `DailyRestoreNativeAccepted = False` and `vbObjectError + 2912` remains in place.
- A GREEN native result will prove this synthetic five-adapter transaction/rollback scope only. It does not by itself grant operational Restore acceptance or authorize use against a production workbook.

## Next PC action — exact command

Run only after local Git status is clean and the expected branch is checked out. In PowerShell:

```powershell
Set-Location "$HOME\Documents\GitHub\EKA-REHAB-TIMETABLE"

$expectedBranch = "work/afternoon-medical-scope-20261115"
$actualBranch = (git branch --show-current).Trim()
if ($actualBranch -ne $expectedBranch) {
    throw "SAFETY STOP: expected branch $expectedBranch; found $actualBranch"
}

$dirty = git status --porcelain
if ($dirty) {
    throw "SAFETY STOP: local worktree is not clean. Preserve and inspect local changes before pulling."
}

git pull --ff-only origin $expectedBranch
if ($LASTEXITCODE -ne 0) {
    throw "SAFETY STOP: Git fast-forward failed"
}

$source = "Python\tools\diagnose_daily_restore_production_adapters_native.py"
$output = Join-Path "$PWD\Excel\previews" ("DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_" + (Get-Date -Format "yyyyMMdd_HHmmss"))

python $source --output-dir $output
$nativeExit = $LASTEXITCODE
"DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE_EXIT_CODE=$nativeExit"
"OUTPUT=$output"

if ($nativeExit -ne 0) {
    throw "SAFETY STOP: preserve all synthetic outputs and the complete diagnostic output"
}
```

Expected final markers include:
```
DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE=GREEN
SUCCESS_CASE=YES
MACROS_ENABLED_FOR_SYNTHETIC_FIXTURES=YES
FAILURE_POINTS_TESTED=5
ALL_FIVE_PRODUCTION_ADAPTERS_ROLLBACK_AND_REOPEN_VERIFIED=YES
PREVIEW_WORKBOOKS_UNCHANGED=YES
EXISTING_WORKBOOKS_OPENED=NO
REAL_PATIENT_DATA_USED=NO
PRODUCTION_RESTORE_OR_APPLY_INVOKED=NO
VBA_RESTORE_GATE_REMAINS_CLOSED=YES
DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE_EXIT_CODE=0
```

If any SAFETY STOP or nonzero exit occurs, do not rerun immediately and do not delete the output directory. Return the complete PowerShell output and preserve the generated files for diagnosis.

## Status after native test

Until the operator's native result is received:
- Five-adapter source/CI: GREEN.
- Five-adapter native Excel transaction acceptance: PENDING.
- VBA Restore operational gate: CLOSED.
- Demo acceptance: 8/72; D01.1 IN_PROGRESS / NOT PASSED.
- Privacy acceptance: NO.
- Operational acceptance: NO.

Do not repeat the already-green standalone ledger schema/marker probes, daily restore transaction isolated probe, or previous five-sheet component tests unless the new integrated native result identifies a specific regression.


## 2026-12-13 — First native run stopped in preflight setup

Operator ran the integrated diagnostic and preserved output at:
`Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_153016`

Observed:
- `LEDGER_SOURCE_MATCH=YES`
- 798 expected/actual source lines.
- Expected and actual SHA256 match: `30e55a1e52a60974dad64f89b30404aebb2209cbca657481d45bad5ba9276aa3`
- Diagnostic stopped with `NameError: name 'Path' is not defined`, exit code 2.
- A synthetic workbook VBA renderer also displayed `Permission denied` from `RefreshDailyChangeLedgerView`; this is an independent issue and remains under investigation. The VBA renderer currently catches the error and displays only `Err.Description`, so the failing statement/stage is not yet identified.

Corrective commit:
`5cc4394f2b1b8f877543599e83cba3bce283a1fe`
- Added the missing `from pathlib import Path` import to `daily_restore_sheet_adapters.py`.
- Added a regression test for the imported dependency.
- Exact-head CI run `49116202002`: all 4 jobs green.
  - Ubuntu synthetic safety: 233 passed.
  - Ubuntu complete regression: 3,759 passed, 1 skipped.
  - Windows synthetic safety: 233 passed.
  - Windows complete regression: 3,760 passed.

Important: the NameError is fixed in source and CI. The Permission denied renderer dialog is NOT yet explained or accepted. Do not treat the first native run as a Restore test pass. Before rerunning the full integrated native diagnostic, inspect the saved synthetic workbook `FICTIONAL_RESTORE_TEMPLATE.xlsm` from the preserved output folder (if available) to diagnose the renderer state. No production workbook or real patient data was used. Restore gate remains closed.


## Uploaded synthetic template inspection and renderer diagnosis

Operator uploaded `FICTIONAL_RESTORE_TEMPLATE.xlsm` from the first native run.
- Size: 63,742 bytes.
- SHA256: `0720ffdf63d3542c8243798be27a387f5ae88287cfe6784ba07a50371c8d111d`.
- It is a valid macro-enabled XLSM with the six expected synthetic sheets and an embedded VBA project.
- All six sheets are unprotected.
- `DAILY_REPLACEMENT_FACTS` and `DAILY_CHANGE_LEDGER` are VeryHidden.
- The active replacement fixture and expected fictional patient/therapist values are present.
- The therapist ledger panel is fully rendered at rows 21–25; the owned row checkbox/button and both bulk buttons exist, and foreign controls remain. Their rendered captions and locations prove the first call to `RefreshDailyChangeLedgerView` completed successfully in `_create_template`.

Therefore, the displayed `Permission denied` is not demonstrated to originate from the first template render. The next renderer call is in `_create_preview`, when the copied template is refreshed after changing the facts/ledger status to RESTORED. The prior run's `FICTIONAL_RESTORE_PREVIEW_TEMPLATE.xlsm` is the most useful already-generated artifact to inspect if it is still available in the preserved output folder.

### Additional fixture defect found and corrected

The uploaded template contains an unintended missing external workbook link:
- `xl/externalLinks/externalLink1.xml` has `refreshError="1"`.
- Its relationship target is `PATIENT_PLANNER` with `TargetMode="External"` and relationship type `xlPathMissing`.
- `MASTER_SCHEDULE` formulas were serialized as external references such as `=[1]PATIENT_PLANNER!D2`, not local-sheet formulas.

Root cause in the synthetic fixture builder: `_add_master_and_planner` assigned MASTER_SCHEDULE formula templates before creating the local `PATIENT_PLANNER` sheet. Excel consequently interpreted the missing sheet name as an external workbook reference. The fixture builder has been corrected to create/populate the local planner sheet before assigning the master formulas. This is separate from the renderer's Permission denied and removes a misleading external-link condition from subsequent native runs.

### Diagnostic-only renderer instrumentation added

The native fixture now instruments only its disposable embedded VBA copy of `RefreshDailyChangeLedgerView`. It records the active renderer stage and original VBA error number/description, then raises a COM-visible error instead of showing an uninformative modal dialog. It does not alter the production VBA source or the Restore fail-closed gate.

Stages include worksheet resolution, ledger extent, owned-control deletion, prior-panel clearing, schedule Find, panel/header write, ledger-row/row-control rendering, each bulk control creation, and column-width formatting.

Source commits:
- Path import fix: `5cc4394f2b1b8f877543599e83cba3bce283a1fe`.
- Synthetic renderer instrumentation + local planner formula-order fix: `c3660abac1ce5c5750a09509d0d751c63d6a1b98`.
- Instrumentation test assertion correction: `84001cc3c85cb0c4ff11282a713e9442b18d7735`.

The exact-code-head CI run for `84001cc3c85cb0c4ff11282a713e9442b18d7735` is `49117114332`, completed SUCCESS with all four jobs green:
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.
- Ubuntu full regression: 3,761 passed, 1 skipped, 27 warnings.
- Windows full regression: 3,762 passed, 30 warnings.

A later documentation-only commit `b11c41c05b85764664f98df1e8b9f0f00d238b68` records these findings; it does not change the tested source code.

Native integrated acceptance remains PENDING. No production workbook or patient data has been opened. VBA Restore gate remains closed.
