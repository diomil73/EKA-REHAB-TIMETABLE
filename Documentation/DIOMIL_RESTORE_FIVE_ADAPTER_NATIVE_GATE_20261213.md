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


## 2026-12-13 — Renderer Permission denied root cause isolated and source fix committed

The operator supplied both generated files from the first native attempt:
- `FICTIONAL_RESTORE_TEMPLATE.xlsm` — SHA256 `0720ffdf63d3542c8243798be27a387f5ae88287cfe6784ba07a50371c8d111d`
- `FICTIONAL_RESTORE_PREVIEW_TEMPLATE.xlsm` — SHA256 `1ef8c6b677f48388a3c2cd9caae66861a9c56a4d2e28b084abc3bf29a3d2bf70`

Direct OOXML/VML inspection of the saved preview showed:
- Existing `ekaLedger_Restore_2`, `ekaLedger_RestoreSelected`, and `ekaLedger_RestoreAll` controls remained.
- `ekaLedger_Select_2` had been removed.
- A new default-named `Button 12` had been created at the same position as `ekaLedger_RestoreSelected`.
- The VML `FmlaMacro` values on the existing owned buttons were workbook-qualified, e.g. `[0]!RestoreDailyChangeRow`, `[0]!RestoreSelectedDailyChanges`, and `[0]!RestoreAllDailyChanges`.

The production VBA ownership predicate compared `CStr(shp.OnAction)` to the bare macro name. It therefore failed to recognize the existing buttons after Excel persisted the current-workbook qualifier. The checkbox was recognized and deleted because it has no OnAction. The old named bulk button remained, a new default Form Control was created, and assigning the duplicate expected name failed. The evidence is consistent with the observed `Permission denied` during the second renderer refresh, at creation of the bulk Restore Selected control. The original run did not capture the numeric VBA error; the new synthetic instrumentation now records stage and original error number/description if a failure recurs.

Source correction:
- Added `DailyLedgerActionMatches` to normalize the final macro name.
- Accepts unqualified action names, Excel's current-workbook `[0]!` qualifier, and explicit qualifiers matching `ThisWorkbook.Name`.
- Rejects qualifiers for another workbook.
- Updated all three owned button checks: row Restore, Restore Selected, Restore All.
- Kept the ownership checks for shape name, shape type, and FormControlType. Foreign controls with different actions remain outside the owned-control deletion rule.
- Added regression coverage for the qualified action matcher.
- Updated the native diagnostic to normalize action names on readback, reject stale restored-row controls, and reject any leftover default `Button <n>` controls.

The uploaded first-attempt files predate the already-committed fixture-order correction. The current diagnostic source creates `PATIENT_PLANNER` before assigning the `MASTER_SCHEDULE` formulas; a source contract test verifies this ordering. The uploaded old preview still contains `[1]PATIENT_PLANNER` external references and is not evidence against the current source version.

Commits:
- VBA ownership fix: `f6370edf8a46a7437d7d444c031badf720f077bf`
- VBA ownership regression test: `9514aea35306479ed1be6a50fbce40bcf979b510`
- Native readback assertions: `6ba5d13b8194d3241f951ef3bb677fa6cf395654`
- Native diagnostic contract test: `158c8bd54be93f2b25e81c2801a314cff862c1f0`

Exact-head CI run `49117770545` for HEAD `158c8bd54be93f2b25e81c2801a314cff862c1f0`: all 4 jobs SUCCESS.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.
- Ubuntu complete regression: 3,763 passed, 1 skipped.
- Windows complete regression: 3,764 passed.

## Next PC action

The next native run is now justified. It will generate fresh fixtures from the corrected VBA source; do not reuse or edit the preserved first-run workbooks. Use a new timestamped output folder. First require the exact branch and a clean worktree, then fast-forward:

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

Expected final result remains `DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE=GREEN`, `FAILURE_POINTS_TESTED=5`, full Save/Close/ReadOnly-Reopen rollback verification, no existing workbooks opened, no production Restore/Apply invoked, and VBA gate still closed. If it stops, send the complete output and preserve the new output folder; the instrumented error will now include `DIOMIL_RENDER_STAGE` and `ORIGINAL_VBA_ERROR`.

The first attempt is a diagnostic failure, not a transaction acceptance. Native five-adapter acceptance remains PENDING until the corrected run passes. VBA Restore operational gate remains CLOSED.


## 2026-12-13 — Second native attempt stopped inside diagnostic instrumentation, before adapter execution

Operator output from local run `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_155503`:

- `LEDGER_SOURCE_MATCH=YES`
- `LEDGER_EXPECTED_LINES=820`, `LEDGER_ACTUAL_LINES=820`
- Expected and actual ledger VBA SHA256 both `a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7`
- Failure: `Synthetic renderer instrumentation anchor missing: '    Dim statusText As String, changeType As String\n'`
- `PRESERVE_ALL_GENERATED_SYNTHETIC_OUTPUTS=YES`
- Exit code 2.

This is a diagnostic-harness setup failure while matching the VBA CodeModule text, not an Excel renderer/Restore-adapter failure. The exact production ledger source was positively matched before the instrumentation stage. VBIDE COM can return code text with Windows CRLF line endings; the instrumentation anchors were LF-only. Corrected the harness by:
- Normalizing CRLF, CR, and LF to LF before locating/replacing source anchors.
- Converting the instrumented source back to CRLF before `CodeModule.AddFromString`.
- Adding a focused contract test for mixed line endings and the round-trip conversion.

Commits:
- Harness normalization: `fc0e25acaf553aca29b915498fa7abf26b1bc7e0`
- Correct escaped line-ending literals: `79d0a06c6630ae8fe86f6945b4859a6c9fe69726`
- Mixed-line-ending regression test: `fd84380c8ec32400d7f3b332d2a2c84a6eedcc21`

The failed run's output folder is preserved and must not be deleted or reused. It may contain a partially generated fictional workbook; it is not an acceptance artifact. No evidence from this run indicates that the corrected production renderer or any production Restore adapter was executed.

### Local Git worktree caution

The operator's `git status --porcelain` check raised `SAFETY STOP: worktree is not clean`, but subsequent commands were still entered interactively and `git pull --ff-only` then fast-forwarded local HEAD from `bbfe3a2a` to `edd7f0a8`. Do not infer that the worktree is now clean. Do not reset, clean, stash, checkout, or overwrite anything. Before another pull or native run, inspect and report:
```powershell
git branch --show-current
git rev-parse --short HEAD
git status --short
git diff --stat
git diff --name-only
git ls-files --others --exclude-standard
```
Review all reported local modifications/untracked files and preserve them. Only after they are understood and safely reconciled should the local branch be fast-forwarded to the latest remote head.

The next native test must use a NEW timestamped output folder after the corrected source is present locally. Do not rerun until exact-head CI for the new line-ending fix is green and the local worktree changes are understood. The original source SHA check does not need to be repeated as a separate task; the native run performs it.

Native five-adapter acceptance remains PENDING. Restore operational gate remains CLOSED.


### Line-ending correction CI result

Exact code/test commit `fd84380c8ec32400d7f3b332d2a2c84a6eedcc21`, workflow run `49118557645`: all 4 jobs SUCCESS.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.
- Ubuntu complete regression: 3,764 passed, 1 skipped.
- Windows complete regression: 3,765 passed.

The source/test correction is CI-green. The documentation-only follow-up commits are `9ce178876dad2c6913568e8f096984be909bc4da` and `38987ef085be0d7b8f50843b876d607ccea5931f`. Current branch head at this handover update is checked separately. Do not run the next native diagnostic until the operator's local dirty worktree has been inspected and safely reconciled with the latest branch.


## 2026-12-13 — Third native attempt stopped at a second renderer instrumentation anchor

Operator's synchronized run:
`Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_161029_919`

Observed:
- `DIOMIL_GIT_SYNC=GREEN`
- `LEDGER_SOURCE_MATCH=YES`
- 820 expected/actual source lines.
- Expected and actual SHA256 both `a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7`.
- Harness stopped with `Synthetic renderer instrumentation anchor missing: '    lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row\n'`.
- Exit code 2; synthetic outputs preserved.

This is still a diagnostic-harness text-matching failure before the five Restore adapters run. The previous LF/CRLF normalization fixed the line-ending mismatch, but the next exact whole-line anchor was too strict about the exact whitespace/text returned by VBIDE CodeModule. It does not indicate a renderer or adapter failure. Do not delete or reuse the output folder.

Harness correction:
- Added `_replace_vba_instrumentation_anchor`: first attempts exact replacement, then falls back to a whitespace-tolerant token-based regex match.
- On a true mismatch, the raised error now includes nearby candidate lines to make the actual CodeModule text diagnosable.
- All instrumentation replacements use this helper, not just the ledger-extent statement.
- Added a regression test with tabs, trailing spaces, and CRLF to exercise the fallback.

Commits:
- Whitespace-tolerant matcher: `0a7dec03076faa7a6ed77cb9a635d363de2b0886`
- Correct regex escapes: `b21e8aea03a3c1a54df38b113be1262969ca092d`
- Matcher regression test: `494eb29799e8cccff1ed9edac9c145e8a46dd3a2`

Exact-head CI run `49120008633` is associated with HEAD `494eb29799e8cccff1ed9edac9c145e8a46dd3a2`; status must be checked before the next PC execution.

### Next PC execution rules

The operator's local HEAD was synchronized to `fb4f961351079e8ae9844443b53f3f94b0a979b9` before the third attempt. The known untracked historical logs, Forensic_Backups, Preview, and synthetic workbooks remain preserved. The next code/test commits only modify:
- `Python/tools/diagnose_daily_restore_production_adapters_native.py`
- `Tests/test_daily_restore_production_adapters_native_contract.py`

Once exact-head CI is GREEN, synchronize by fast-forward only after checking:
- branch is `work/afternoon-medical-scope-20261115`
- local HEAD is exactly `fb4f961351079e8ae9844443b53f3f94b0a979b9`
- no tracked modifications exist
- untracked files do not collide with the two incoming tracked paths.

Do not remove, add, or stash the untracked files. Use a new timestamped native output folder. Do not repeat the separate ledger marker/schema test; the native diagnostic runs its source check itself.

Native five-adapter acceptance remains PENDING. Production Restore gate remains CLOSED.


### Whitespace-tolerant instrumentation matcher CI result

Exact code/test HEAD `494eb29799e8cccff1ed9edac9c145e8a46dd3a2`, workflow run `49120008633`: all 4 jobs SUCCESS.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.
- Windows complete regression: 3,766 passed.
- Ubuntu complete regression: 3,765 passed, 1 skipped.

This confirms the matcher and regression test pass on both operating systems. The native Excel run remains required because CI does not execute the local Excel COM fixture.


## 2026-12-13 — Case-insensitive VBIDE matcher correction and verified CI

The whitespace-tolerant matcher from `494eb29799e8cccff1ed9edac9c145e8a46dd3a2` still assumed VBA keyword casing was stable. The native failure text showed the diagnostic's expected `Rows.Count` / `.Row` while VBIDE can return `Rows.count` / `.row`. Updated the regex fallback to use `re.IGNORECASE`; candidate-line reporting now also compares case-insensitively. The regression fixture explicitly tests lower-case `count` and `row` while retaining tabs, trailing spaces, and CRLF.

Commits:
- `10400c5cf4263eb98968ca983b8698fb3d412cc1` — case-insensitive matcher.
- `cd5cb7b69567374b08147abe980129ee5558a18a` — regression test.

Exact-head CI run `49122266727`: all 4 jobs SUCCESS.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.
- Windows complete regression: 3,766 passed, 30 warnings.
- Ubuntu complete regression: 3,765 passed, 1 skipped, 27 warnings.

## Next PC action — native Excel COM acceptance

Remote branch `work/afternoon-medical-scope-20261115` is 9 commits ahead of the last known local HEAD `fb4f961351079e8ae9844443b53f3f94b0a979b9`, with no divergence. The PC worktree's present state is unknown. First inspect:

```powershell
Set-Location "$HOME\\Documents\\GitHub\\EKA-REHAB-TIMETABLE"
git branch --show-current
git rev-parse HEAD
git status --short
git diff --stat
git diff --name-only
git ls-files --others --exclude-standard
```

Require the expected branch and exact last-known local HEAD. Preserve every local modification and untracked file. Do not reset, clean, stash, checkout, or bulk-add. Confirm there are no untracked collisions with:
- `Python/tools/diagnose_daily_restore_production_adapters_native.py`
- `Tests/test_daily_restore_production_adapters_native_contract.py`

Only if tracked worktree is clean and collision check is clear, fast-forward:

```powershell
git pull --ff-only origin work/afternoon-medical-scope-20261115
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git fast-forward failed" }
```

Then execute once in a NEW timestamped output folder:

```powershell
$source = "Python\\tools\\diagnose_daily_restore_production_adapters_native.py"
$output = Join-Path "$PWD\\Excel\\previews" ("DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_" + (Get-Date -Format "yyyyMMdd_HHmmss_fff"))
python $source --output-dir $output
$nativeExit = $LASTEXITCODE
"DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE_EXIT_CODE=$nativeExit"
"OUTPUT=$output"
if ($nativeExit -ne 0) { throw "SAFETY STOP: preserve all generated synthetic outputs and complete diagnostic output" }
```

Do not repeat the standalone ledger source/schema test. The native diagnostic performs its own source check. Do not reuse or delete any prior output folder. If it fails, send the complete output and preserve the new folder; the synthetic instrumentation should now report `DIOMIL_RENDER_STAGE` and `ORIGINAL_VBA_ERROR` for renderer failures.

Expected acceptance remains `DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE=GREEN`, `FAILURE_POINTS_TESTED=5`, full Save/Close/ReadOnly-Reopen rollback verification, no existing workbooks opened, no production Restore/Apply invoked, and VBA gate still closed.

**Native five-adapter acceptance remains PENDING. Production Restore gate remains CLOSED.** CI-GREEN does not constitute native Excel COM acceptance.


## 2026-12-13 — Fourth native attempt preparation corrected; exact-head CI GREEN

The prior native attempt stopped before any Restore adapter executed because synthetic instrumentation was being applied before the transaction's real adapter preflight. This was a diagnostic sequencing defect, not evidence of a production renderer failure.

Corrected the native diagnostic so its preflight/instrumentation wrapper now:
1. Confirms the exact five-adapter order and adapter identities.
2. Runs the real preflight() on all five adapters, including production source/preview verification.
3. Instruments only the disposable writable THERAPIST_DAILY target workbook. The read-only preview/source workbook is not modified.
4. Temporarily bypasses only duplicate preflight calls during transaction execution, then restores every original bound preflight method in finally.

The success path uses the in-session bridge with this wrapper; each of the five post-commit fault-injection paths uses the same completed-preflight/instrumentation ordering. Fault injection remains after the selected adapter's real commit_owned_state() completes. No production Restore/Apply path was added or invoked.

Commits:
- 7e61525b9e656029c38d1b99ff4a0fe87c52263f — move instrumentation after full five-adapter preflight; target-only instrumentation.
- 74a54e6910edd3b441ed34839010872f6c297da3 — strengthen regression contract for preflight ordering, target-only instrumentation, and restoration of original preflight methods.

Exact-head Actions run 49123967411 for code/test HEAD 74a54e6910edd3b441ed34839010872f6c297da3: 4/4 SUCCESS.
- Windows complete regression: 3,767 passed, 28 warnings.
- Ubuntu complete regression: 3,766 passed, 1 skipped, 28 warnings.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

This closes source/CI validation of the corrected harness only. It does NOT prove native Excel COM acceptance. Next step is one fresh PC-native execution after safe local synchronization and worktree inspection. Preserve all earlier failed output folders; create a new timestamped folder. Do not repeat the separate ledger source test or prior independent component diagnostics.

Current acceptance status:
- Source/CI: GREEN at 74a54e6910edd3b441ed34839010872f6c297da3.
- Native five-adapter Excel transaction: PENDING.
- VBA Restore operational gate: CLOSED.
- No production Restore/Apply, no existing workbook, and no real patient data used by this CI run.


## Safe PC synchronization and next native run — updated after CI closeout

The tested code/test head remains `74a54e6910edd3b441ed34839010872f6c297da3`; later commits update continuity documentation and the guarded runbook only. The PowerShell block below fetches the current remote branch head dynamically rather than relying on a stale hard-coded SHA.

Use the following as ONE pasted PowerShell script block. It reports the local state, fetches the remote branch, refuses tracked modifications or divergence, checks every incoming tracked path against existing untracked files, preserves all untracked artifacts, fast-forwards only when safe, and runs exactly one fresh native diagnostic. The outer script block catches failures and returns before later steps can execute.

```powershell
& {
    $ErrorActionPreference = 'Stop'
    try {
        Set-Location "$HOME\Documents\GitHub\EKA-REHAB-TIMETABLE"
        $expectedBranch = 'work/afternoon-medical-scope-20261115'
        $actualBranch = (git branch --show-current).Trim()
        $localHead = (git rev-parse HEAD).Trim()

        Write-Host "LOCAL_BRANCH=$actualBranch"
        Write-Host "LOCAL_HEAD=$localHead"
        Write-Host '=== TRACKED STATUS ==='
        git status --short --untracked-files=no
        Write-Host '=== TRACKED DIFF ==='
        git diff --stat
        Write-Host '=== UNTRACKED FILES (PRESERVE ALL) ==='
        $untracked = @(git ls-files --others --exclude-standard)
        $untracked | ForEach-Object { Write-Host $_ }

        if ($actualBranch -ne $expectedBranch) {
            throw "SAFETY STOP: expected branch $expectedBranch; found $actualBranch"
        }
        $trackedChanges = @(git status --porcelain --untracked-files=no)
        if ($trackedChanges.Count -gt 0) {
            throw 'SAFETY STOP: tracked modifications exist. Preserve and inspect them; nothing was pulled or run.'
        }

        git fetch origin $expectedBranch
        if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: git fetch failed.' }

        $remoteRef = "origin/$expectedBranch"
        git merge-base --is-ancestor HEAD $remoteRef
        if ($LASTEXITCODE -ne 0) {
            throw 'SAFETY STOP: local HEAD is not an ancestor of remote. No merge/reset/stash attempted.'
        }

        $incoming = @(git diff --name-only HEAD $remoteRef)
        $collisions = @($incoming | Where-Object { $untracked -contains $_ })
        if ($collisions.Count -gt 0) {
            $collisions | ForEach-Object { Write-Host "UNTRACKED_COLLISION=$_"}
            throw 'SAFETY STOP: an incoming tracked path collides with an untracked local file. All files preserved.'
        }

        git merge --ff-only $remoteRef
        if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: fast-forward failed.' }

        $syncedHead = (git rev-parse HEAD).Trim()
        $remoteHead = (git rev-parse $remoteRef).Trim()
        if ($syncedHead -ne $remoteHead) { throw 'SAFETY STOP: local HEAD does not equal fetched remote HEAD.' }
        Write-Host 'DIOMIL_GIT_SYNC=GREEN'
        Write-Host "SYNCED_HEAD=$syncedHead"

        $source = 'Python\tools\diagnose_daily_restore_production_adapters_native.py'
        $output = Join-Path "$PWD\Excel\previews" ("DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_" + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
        python $source --output-dir $output
        $nativeExit = $LASTEXITCODE
        Write-Host "DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE_EXIT_CODE=$nativeExit"
        Write-Host "OUTPUT=$output"
        if ($nativeExit -ne 0) {
            throw 'SAFETY STOP: native diagnostic failed. Preserve the entire new output folder and full console output; do not rerun.'
        }
    }
    catch {
        Write-Host $_.Exception.Message
        Write-Host 'STOPPED. No cleanup/reset/stash was performed. Preserve all local and generated files.'
        return
    }
}
```

This command does not delete, overwrite, stage, stash, or reset any untracked file. If it stops on a tracked change, branch mismatch, divergence, or collision, send the complete output before any further action. A native GREEN result is still limited to the five synthetic adapters and rollback scope; it does not open the production Restore gate.


## 2026-12-13 — THERAPIST_DAILY control preflight failure; diagnostic detail added

Latest PC native attempt: Git sync GREEN; ledger source exact match YES (820 lines; expected/actual SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7). Native diagnostic stopped during THERAPIST_DAILY adapter preflight with `RestoreAdapterPreflightError: THERAPIST_DAILY owned ledger controls do not match active ledger rows`. This occurs before instrumentation and before transaction commit/rollback. Do not classify as a production adapter defect yet.

Added fail-only forensic output in commit `ccde08c258f57e3420996ecf1bf6addf5e7b8f9a` and a contract test in `a5ab40c9a92431cd693908b05255e319db24b908`. On this exact preflight failure the native diagnostic now prints `THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC=` JSON with expected owned control names derived from ledger row/status/type, actual recognized owned names, all ledger row IDs/types/status/DisplayRows, and every shape's name/type/action/address/row/FormControlType/control value/text. This will distinguish missing renderer controls from a shape-recognition mismatch without weakening the production preflight.

No production adapter logic or VBA renderer was changed. No existing workbook or real patient data was used. Previous output folder `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_170038_882` is preserved.

Next PC step: safe dynamic fast-forward to current branch, run the focused contract test `Tests/test_daily_restore_production_adapters_native_contract.py`, then one new native diagnostic. Preserve the full output. If it fails at the same check, capture the new JSON forensic line; do not bypass or relax the control ownership assertion. Native acceptance remains PENDING; production Restore gate CLOSED.


## Next PC execution after THERAPIST_DAILY controls mismatch

The last native run is preserved. The next run must use the forensic diagnostic added in `a5ab40c9a92431cd693908b05255e319db24b908`. It must NOT relax or bypass the owned-control preflight.

Run this single PowerShell block. It dynamically fetches the current remote head, preserves all untracked files, refuses tracked modifications/divergence/collisions, runs the focused contract pytest first, and only then runs one fresh native diagnostic. The outer `& { try/catch }` ensures any failure returns before later commands execute.

```powershell
& {
    $ErrorActionPreference = 'Stop'
    try {
        Set-Location "$HOME\Documents\GitHub\EKA-REHAB-TIMETABLE"
        $branch = 'work/afternoon-medical-scope-20261115'
        if ((git branch --show-current).Trim() -ne $branch) {
            throw 'SAFETY STOP: unexpected branch.'
        }

        Write-Host "LOCAL_HEAD=$((git rev-parse HEAD).Trim())"
        git status --short --untracked-files=all
        if (@(git status --porcelain --untracked-files=no).Count -gt 0) {
            throw 'SAFETY STOP: tracked changes exist; preserve and inspect them.'
        }
        $untracked = @(git ls-files --others --exclude-standard)

        git fetch origin $branch
        if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: fetch failed.' }
        $remote = "origin/$branch"
        git merge-base --is-ancestor HEAD $remote
        if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: local branch diverged; no reset/stash attempted.' }

        $incoming = @(git diff --name-only HEAD $remote)
        $collisions = @($incoming | Where-Object { $untracked -contains $_ })
        if ($collisions.Count -gt 0) {
            $collisions | ForEach-Object { Write-Host "UNTRACKED_COLLISION=$_"}
            throw 'SAFETY STOP: incoming path collides with untracked file.'
        }

        git merge --ff-only $remote
        if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: fast-forward failed.' }
        if ((git rev-parse HEAD).Trim() -ne (git rev-parse $remote).Trim()) {
            throw 'SAFETY STOP: local HEAD differs from fetched remote.'
        }
        Write-Host 'DIOMIL_GIT_SYNC=GREEN'
        Write-Host "SYNCED_HEAD=$((git rev-parse HEAD).Trim())"

        $env:PYTHONPATH = "$PWD\Python"
        python -m pytest -q Tests/test_daily_restore_production_adapters_native_contract.py Tests/test_daily_restore_sheet_adapters.py
        $contractExit = $LASTEXITCODE
        Write-Host "NATIVE_DIAGNOSTIC_CONTRACT_TEST_EXIT_CODE=$contractExit"
        if ($contractExit -ne 0) { throw 'SAFETY STOP: contract tests failed; native diagnostic not run.' }

        $source = 'Python\tools\diagnose_daily_restore_production_adapters_native.py'
        $output = Join-Path "$PWD\Excel\previews" ("DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_" + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
        python $source --output-dir $output
        $nativeExit = $LASTEXITCODE
        Write-Host "DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE_EXIT_CODE=$nativeExit"
        Write-Host "OUTPUT=$output"
        if ($nativeExit -ne 0) {
            throw 'SAFETY STOP: preserve complete output. If THERAPIST_DAILY controls mismatch recurs, send THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC JSON line.'
        }
    }
    catch {
        Write-Host $_.Exception.Message -ForegroundColor Red
        Write-Host 'STOPPED. No reset, clean, stash, or deletion performed. Preserve all files.'
        return
    }
}
```

If the same preflight failure recurs, the required evidence is the complete `THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC=` JSON line. It reports the exact expected/actual owned control names, ledger row metadata, and all shape signatures. Do not rerun repeatedly and do not manually edit the synthetic workbook or relax the adapter check.


### Forensic diagnostic commit CI result (2026-12-13)

Exact test commit `a5ab40c9a92431cd693908b05255e319db24b908` completed Actions run `49125223724`, all four jobs SUCCESS:
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.
- Ubuntu complete regression: 3,767 passed, 1 skipped, 28 warnings.
- Windows complete regression: 3,768 passed, 30 warnings.

This validates the fail-only forensic output and contract test. The diagnostic has not yet been rerun on native Excel after this commit. Current remote branch head is `ca1784e3038123b29fa79702a27daa57e717395f` (subsequent commits are documentation/runbook only). The PC runbook now performs safe sync, focused contract test, and one fresh native run. If the THERAPIST_DAILY ownership preflight fails again, preserve and provide the entire `THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC=` JSON line. Do not bypass the preflight.


## 2026-12-13 — Excel-qualified OnAction normalization correction; CI GREEN

Source inspection identified a concrete candidate for the THERAPIST_DAILY owned-control mismatch: Excel may expose a Form Control's OnAction as a workbook-qualified string (for example `'Workbook.xlsm'!RestoreDailyChangeRow`), while `TherapistDailyRestoreAdapter._is_owned_shape()` and its follow-up action-contract checks compared the raw string to the unqualified procedure name. The native diagnostic already had a `_macro_action_name()` normalizer for this Excel behavior, but the production adapter's control ownership checks did not.

Corrected in commit `68cdb3a280b0ba3e3f38ae958a4bd22f141d3854`: normalize only the macro procedure portion after the final `!` for ownership recognition and expected row/bulk action comparisons. The raw OnAction value remains in the shape snapshot/signature, so foreign-shape preservation and before/after equality remain strict. Form-control type, shape type, control naming, row, and exact macro procedure are still required. Added unit coverage in `f43e73f12cdf0db68bf07bcc9f23332ceca9582e` for workbook-qualified row/bulk controls, checkboxes, and rejection of an unrelated macro.

Exact test-head Actions run `49125823268`: 4/4 SUCCESS.
- Ubuntu complete regression: 3,769 passed, 1 skipped, 28 warnings.
- Windows complete regression: 3,770 passed, 30 warnings.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.

This makes the suspected cause source-supported, but native Excel confirmation is still required. Current code/test head: `f43e73f12cdf0db68bf07bcc9f23332ceca9582e`. Next PC action: use the guarded dynamic sync + focused contract pytest + one native diagnostic procedure already in this file. Preserve all prior output folders. If the mismatch recurs, send the complete forensic JSON line; do not bypass preflight. Production Restore/Apply remains closed pending native acceptance.


## 2026-12-13 — Native COM failure after qualified-OnAction fix; stage instrumentation added

Latest PC run synced to `ab0dcea45317252708259ef28b7180c68a53bedc`; focused adapter/native-contract tests passed 30/30; ledger integrity still matched (820 lines; SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7). Native diagnostic then failed with a generic pywin32 `com_error` HRESULT `-2146827284` and no useful source description. Output folder preserved: `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_171117_900`.

Added explicit native stage markers and fail-only exception diagnostics in commit `a23a77762aa4db1cc0f84d42da2fe0299abe848e`: last `NATIVE_STAGE`, `NATIVE_FAILURE_STAGE`, exception repr/args, and COM `excepinfo`. Contract coverage added in `a5a8102b728a99697b76fce28fb3d376693a3595`. This is diagnostic-only; no production adapter/VBA logic changed. Next PC run: safe fast-forward to current remote head, focused tests (native diagnostic contract + sheet adapters), then one native diagnostic. The stage marker will identify whether COM failure occurs in fixture/template creation, opening workbooks, success transaction, rollback adapter preflight/commit, or read-only reopen. Preserve all prior output. No production Restore/Apply.


## 2026-12-13 — Native success-path NameError fixed

Latest PC run synced to `d64270eb3b9c0a12dd3c87ad14a0fd1da65e4926`; 31 focused tests passed; synthetic template and read-only preview template creation passed; success workbook pair opened; then the success transaction wrapper failed with `NameError: cannot access free variable 'failure_sheet' where it is not associated with a value in enclosing scope`.

Root cause was introduced by our recent stage-instrumentation edit: the success-path wrapper accidentally used a rollback-loop variable that is not defined until the later rollback loop. Corrected in `6347cd47bccfdbb9fc25bb11d8c643c282fc974c`: the success wrapper now declares `nonlocal native_stage` and emits the fixed stage `preflight_success_adapters`; the rollback-specific stage continues to use `failure_sheet` only inside the rollback loop. Added a contract test in `4dcc4a4b687f43fb7cb78b1abaf2d238373f6960` to prevent this scope leak.

This was a diagnostic instrumentation bug, not a production adapter or Excel COM failure. No production VBA, adapter transaction behavior, or Restore gate changed. Previous output preserved: `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_171319_272`.

Next PC action: safe dynamic fast-forward, focused contract + adapter tests, then one fresh native run. Expected next evidence is whether success preflight/transaction advances beyond the instrumentation wrapper. Preserve all prior output. Native acceptance remains pending; production Restore/Apply remains closed.


## 2026-12-13 — Corrected assertion; exact-head CI fully GREEN

The prior local run at `3b7c25e090801c96540970fa353087a7e288b261` stopped before native execution because a newly added test asserted for a rollback-stage string that no longer exists after the success-wrapper instrumentation fix. The test was corrected in commit `3cd088da2edc17dd160d1c789ef5c25796e16828`: it now checks that `failure_sheet` is absent from the success wrapper and that the actual rollback loop and rollback pair stage remain present.

Exact-head GitHub Actions run `49126750459` completed 4/4 SUCCESS:
- Windows complete regression: 3,772 passed.
- Ubuntu complete regression: 3,771 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

Remote branch HEAD independently verified as `3cd088da2edc17dd160d1c789ef5c25796e16828`. Next PC step: safe fast-forward, focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one fresh native five-adapter diagnostic. Preserve all earlier output folders. Native Excel acceptance remains pending; production Restore/Apply stays closed.


## 2026-12-13 — Native preflight COM failure narrowed to individual adapter

Latest PC native run: focused tests 32 passed; ledger source integrity exact (820 lines; SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7); synthetic template and read-only preview template creation passed; success workbook pair opened; execution entered `preflight_success_adapters` and then failed with generic Excel COM HRESULT `-2146827284`. Output preserved: `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_172836_329`.

Added per-adapter preflight stage and fail-only exception diagnostics in commit `c6e2af1b462b69d714c6262feda3733240ed0e0f`: it prints `NATIVE_PREFLIGHT_ADAPTER` before each of the five production preflights and, on failure, prints the exact adapter name, exception type/repr/args and COM excepinfo. Added contract coverage in `171b97a41f48864b2636c93642896d97d7940498`. This does not bypass or alter any production preflight. Actions for the latest diagnostic/test commits are running; verify completion before asking for the next PC run.

Next step after CI green: guarded dynamic fast-forward, focused tests, one native diagnostic. The first failing `NATIVE_PREFLIGHT_ADAPTER` will identify which sheet adapter needs deeper COM instrumentation. Keep all existing output folders and production Restore/Apply closed.


## 2026-12-13 — Per-adapter preflight instrumentation CI GREEN

Actions run `49128038702` completed 4/4 SUCCESS for the per-adapter native preflight diagnostic and its contract test. Windows complete regression: 3,773 passed, 30 warnings. Ubuntu complete regression: 3,772 passed, 1 skipped, 28 warnings. Windows synthetic safety: 233 passed. Ubuntu synthetic safety: 233 passed. The Windows job was the last to finish; it is now confirmed green.

This validates the diagnostic/test changes only. Native Excel confirmation is still pending. Next PC run: guarded fast-forward to current branch head, focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one native diagnostic. Capture the first `NATIVE_PREFLIGHT_ADAPTER` and the matching failure fields. Preserve previous output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_172836_329`. Production Restore/Apply remains closed.


## 2026-12-13 — Per-operation DAILY_STATISTICS tracing CI GREEN

Workflow run `49128679881` completed 4/4 SUCCESS for exact HEAD `b2bd4ae0b5ca7665ac0020561f229f3e3ba4369c`.
- Windows complete regression: 3,774 passed, 28 warnings.
- Ubuntu complete regression: 3,773 passed, 1 skipped, 30 warnings.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

This confirms the new DAILY_STATISTICS preflight operation-stage instrumentation and its tests only. Latest native result before this instrumentation identified `DAILY_STATISTICS` as the failing adapter after the first four adapters passed; native output preserved at `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_173330_254`. The next native run must use the exact green HEAD above, pass focused tests, then capture `NATIVE_PREFLIGHT_FAILURE_OPERATION` to identify the failing COM operation within DAILY_STATISTICS. Preserve all prior outputs. Do not change production behavior or bypass preflight; production Restore/Apply remains closed.


## 2026-12-13 — Backward-compatible title helper; exact-head CI GREEN

Exact HEAD `47d878a0950ec00b9a8f0880da78966abd71cb0e`, Actions run `49129671690`, completed 4/4 SUCCESS. Windows full regression: 3,775 passed, 30 warnings. Ubuntu full regression: 3,774 passed, 1 skipped, 28 warnings. Windows synthetic safety: 233 passed. Ubuntu synthetic safety: 233 passed.

This confirms the static `_merged_title_is_exact` API is preserved while optional callback tracing exposes the four individual COM operations during DAILY_STATISTICS title-merge validation. Next PC step: guarded fast-forward to this exact head, focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one native diagnostic. Capture `NATIVE_PREFLIGHT_FAILURE_OPERATION` if it stops. Preserve previous native output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_174129_313`. Native acceptance pending; production Restore/Apply remains closed.


## 2026-12-13 — DAILY_STATISTICS MergeArea fix CI GREEN; native rerun required

Latest native result at PC HEAD `caed36dcb91d233d58146043289ffa7227345b53`: 35 focused tests passed; exact ledger integrity (820 lines, SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7); first four adapters passed. DAILY_STATISTICS failed at `preview_title_resolve_merge_area` because code requested `MergeArea` from the multi-cell range `A1:C1`.

Corrected in commit `2baf64a10098572ae768a6f65659515eff5b11b2`: resolve `MergeArea` from single-cell `A1`, while still checking the returned address equals exactly `A1:C1`. Added regression contract in `9c5cfe64c1f27f4d647903ef11ac529016b6b4f3` asserting the single-cell access and forbidding the old multi-cell access. Exact-head Actions run `49130727512` is 4/4 SUCCESS: Windows full regression 3,775 passed; Ubuntu full regression 3,774 passed, 1 skipped; Windows synthetic safety 233 passed; Ubuntu synthetic safety 233 passed.

Next required PC action: guarded fast-forward to `9c5cfe64c1f27f4d647903ef11ac529016b6b4f3`, run focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one native diagnostic. This is the first native rerun after correcting the precise failing COM operation. Preserve all prior outputs, including `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_175403_632`. Production Restore/Apply remains closed.


## 2026-12-13 — Reopened immutable-facts mismatch diagnostics CI GREEN

Native run on PC at HEAD `e50d425fda1449965052161d23915d8ad857ce6`: 35 focused tests passed; exact ledger integrity (820 lines; SHA256 `a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7`); all five adapters passed preflight. Reopen verification then stopped on `DAILY_REPLACEMENT_FACTS immutable A:I fields mismatch`.

Added exact per-cell diagnostics (column/address, expected and actual repr/type, NumberFormat, Formula) and a regression contract test. Exact-head CI run `49131537907` for HEAD `f73f69942bea44a7ba5c28b3d4439bf1561fb433` completed 4/4 SUCCESS: Windows full regression 3,776 passed; Ubuntu full regression 3,775 passed, 1 skipped; Windows synthetic safety 233 passed; Ubuntu synthetic safety 233 passed.

Next PC test is now warranted: guarded fast-forward to `f73f69942bea44a7ba5c28b3d4439bf1561fb433`, run focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one native diagnostic. The expected new output identifies exact mismatching immutable facts cell(s). Preserve previous native output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_180120_609`. No production Restore/Apply.


## 2026-12-13 — Excel-native date/time fixture and format verification CI GREEN

The prior native run at PC HEAD `0acc2264f4f6c7eca7f4c4e839217075d6e500c3` passed all five adapter preflights and then failed the synthetic reopen comparison only at facts F2/G2: Excel returned numeric Value2 serials `46369.0` and `0.375`, while the fixture expected strings `2026-12-13` and `09:00`. This is the established Excel data model, not a new production defect: dates/times are numeric serials in Value2; NumberFormat controls display; `.Text` is presentation; IsDate is not a reliable test for numeric time serials.

Updated only the native synthetic fixture to use the Excel-native serials and Greek NumberFormats. Added post-reopen assertions for F2/G2 NumberFormat and included display text in any cell mismatch diagnostics. No production adapter behavior was changed. Exact HEAD `0115ddd240a6ea3690f55238d82aee8a7c73257d`, Actions run `49132616499`: 4/4 success. Windows full regression 3,778 passed; Ubuntu full regression 3,777 passed, 1 skipped; Windows synthetic safety 233 passed; Ubuntu synthetic safety 233 passed.

Next PC action: guarded fast-forward to this exact HEAD, focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one native diagnostic. Preserve previous native output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_180613_524`. Expected outcome: all five adapters pass preflight, commit, save, reopen, immutable A:I serial-value and NumberFormat verification, and restored/rollback checks. Production Restore/Apply remains closed.


## 2026-12-13 — Ledger reopen mismatch captured for precise diagnosis

PC rerun at HEAD `5119f3c2894978ce1adc99ac4151d8af48c674b5`: sync GREEN; focused tests 38 passed. Native run `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_181537_524` passed ledger source fingerprint (820 lines, SHA-256 exact), synthetic template/preview creation, five adapter preflights and transaction execution, then failed after read-only reopen at `Reopened DAILY_CHANGE_LEDGER immutable A:I fields mismatch`. Preserve this output unchanged. Do not infer the differing column and do not weaken the assertion.

Added exact per-cell diagnostics for A:I in `_assert_state`: address, header, expected/actual repr and types, NumberFormat, Text and Formula. Added contract test. Exact diagnostic-code HEAD `3e514aee437c3023869d50b21540790943de17a7`, Actions run `49133114483`: 4/4 success. Windows regression 3,779 passed; Ubuntu 3,778 passed, 1 skipped; synthetic safety 233 passed on each OS.

Next PC action: guarded fast-forward to `3e514aee437c3023869d50b21540790943de17a7`, focused tests, rerun native diagnostic to a NEW output directory. Capture the detailed A:I difference payload. Only then identify whether the renderer, adapter transaction, or Excel serialization is responsible. No production Restore/Apply; preserve all previous outputs.


## 2026-12-13 — Ledger Date fixture corrected to Excel serial; CI GREEN

PC native run at `e6072b8fa21d6906d908dc216e44b660ed9e4e52`: focused tests 39 passed; all five adapter preflights and transaction passed. Reopen mismatch precisely isolated to `DAILY_CHANGE_LEDGER!B2` (`Date`): expected text `2026-12-13`, actual Excel `Value2` serial `46369.0`, NumberFormat `η/μ/εεεε`, display text `########`. This was the same established Excel date serial rule already corrected for DAILY_REPLACEMENT_FACTS; the synthetic ledger fixture had not been updated, and its B column was too narrow.

Corrected synthetic fixture only: `LEDGER_ROW_IMMUTABLE` now expects `RESTORE_DATE_EXCEL_SERIAL`; B2 receives Greek date NumberFormat; ledger column B width is set to 14.0; post-reopen assertions check format and width. Added regression contract test. No production adapter behavior changed; no integrity assertion weakened. Exact HEAD `f7004024a6984ce179ac5939b98e4e5f5d4308da`, Actions run `49133722401`: 4/4 success. Windows full regression 3,780 passed; Ubuntu 3,779 passed, 1 skipped; Windows synthetic safety 233 passed; Ubuntu synthetic safety 233 passed.

Next PC action: guarded fast-forward to the latest branch HEAD (including this checkpoint documentation), run focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then one native diagnostic into a NEW output directory. Preserve prior native output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_182130_373`. Production Restore/Apply remains closed.


## 2026-12-13 — Renderer-owned DisplayRow correction: all CI GREEN

The PC native run at `2754b9a0dba37bd58777653b5799774d3bacf78b` passed 40 focused tests, all five adapter preflights, and the five-adapter transaction through read-only reopen. It then failed because the diagnostic expected `DAILY_CHANGE_LEDGER!L2` DisplayRow to remain literal 17. Source review of `RefreshDailyChangeLedgerView` confirms column L is renderer-owned derived state: VBA rewrites it to the actual rendered patient row. The assertion was corrected to require a positive numeric DisplayRow, verify that it points to the synthetic patient row, and validate the ledger panel at its dynamically derived rows. No production adapter changed and no immutable assertion was weakened.

Exact code HEAD `bf857e12e7924f2f5dd2ac0039ca50f398b7f9d2`, Actions run `49135288442`: all 4 jobs SUCCESS. Windows full regression: 3,781 passed, 30 warnings. Ubuntu full regression: 3,780 passed, 1 skipped, 27 warnings. Synthetic safety: 233 passed on Windows and 233 passed on Ubuntu.

Next PC action: guarded fast-forward to current branch HEAD, run focused tests (`Tests/test_daily_restore_production_adapters_native_contract.py` and `Tests/test_daily_restore_sheet_adapters.py`), then rerun the native diagnostic into a NEW output directory. Preserve previous output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_183512_853`. No production Restore/Apply; wait for native result.


## 2026-12-13 — Native reopen panel reason expectation corrected

PC run synchronized to `d1940906580aa58c4422b4c2635bebb8cc262739`; focused tests passed 41/41. Native run passed:
- synthetic template and read-only preview creation;
- opening the success workbook pair;
- all five production adapter preflights;
- the five-adapter success transaction;
- Save and read-only reopen.

It then stopped during the reopened THERAPIST_DAILY panel assertion. The actual displayed reason was `Απουσία θεραπευτή`, while the diagnostic expected `synthetic replacement reason`. Source review confirmed this is the correct production renderer behavior: `GreekLedgerReason` maps `temporary replacement` to `Απουσία θεραπευτή`. The synthetic fixture's immutable ledger reason is `temporary replacement`; therefore the diagnostic expectation was wrong. No production adapter or VBA behavior needs changing, and no assertion should be weakened.

Diagnostic-only correction: expected reopened panel reason is now `Απουσία θεραπευτή`. Added a regression contract test proving that the synthetic fixture retains `temporary replacement` and the reopen assertion expects the renderer's localized label.

Commits:
- Diagnostic correction: `846d31f6a30435ab3fadf34279e84096b992ee9c`.
- Regression contract: `0ff54c42cfd89a911887175e18e55c4407495318`.

The two updated files were read back from GitHub at exact HEAD `0ff54c42cfd89a911887175e18e55c4407495318`. CI status/workflow runs for this new HEAD have not yet been observed; do not describe the new change as CI-GREEN.

Next PC action: inspect and preserve the local worktree, then fast-forward only if branch is `work/afternoon-medical-scope-20261115`, tracked worktree is clean, local HEAD is an ancestor of the fetched remote, and no incoming tracked path collides with any untracked file. Preserve all untracked files and all previous synthetic outputs. Run the focused native-contract and adapter tests, then one native diagnostic in a NEW timestamped output folder. Do not rerun the standalone ledger test. Do not reset, clean, stash, bulk-add, open existing workbooks, or invoke production Restore/Apply.

Native five-adapter acceptance remains PENDING. Production Restore/Apply gate remains CLOSED.


Follow-up contract hardening: commit `312fbeaee8b2b10614d0bf625165a1a5125d40a0` extends the regression test to assert the effective in-session VBA source itself contains the `temporary replacement` → `Απουσία θεραπευτή` mapping. This prevents the diagnostic expectation and effective renderer contract from silently drifting apart. The follow-up test commit has not yet been independently observed in a completed Actions run.


## 2026-12-13 — DAILY_STATISTICS native reopen numeric comparison

The PC read-only inspection of all four generated XLSM files showed:
- Preview template: C4:C13 = numeric 2.
- Baseline target template: C4:C13 = numeric 1.
- SUCCESS_PREVIEW: C4:C13 = numeric 2.
- SUCCESS_TARGET after the successful transaction: C4:C13 = numeric 2.
Both openpyxl formula and data-only reads returned the same values. No formula/cache discrepancy was observed in the inspected range.

Source inspection found that the native reopen assertion converted Excel COM `Value2` values and expected integers to strings before comparison. Excel COM may represent an integer-valued cell as Python float `2.0`, for which `str(2.0) != str(2)` despite numeric equality. This is the identified diagnostic defect; the file inspection supports the expected saved values but does not independently expose the exact COM runtime type.

Correction:
- Added `_matches_excel_numeric_value`, accepting only non-boolean int/float values with numeric equality.
- Reopened statistics now compare C4:C13 numerically and report the exact mismatching cell, expected/actual repr and types, NumberFormat, display text, and formula.
- Added behavioral regression assertions for int/float equivalence and rejection of numeric strings, booleans, and unequal values.

Commits:
- Initial detailed numeric comparison: `cd94f4be7e20c1ead23501be8590ed270a7d4740`.
- Behavioral helper: `2247eca2f2dd25ae8983e52f7ca98e0bb5ef5b06`.
- Behavioral regression: `45441bea3a40b754bd3c81b96d40fb5fcd9ec907`.

CI for the final code/test commits must be observed before the next PC run. Native five-adapter acceptance remains pending; production Restore/Apply remains closed.


## 2026-12-13 — THERAPIST_DAILY bulk Restore control row

The next native run passed 43 focused tests, all five adapter preflights, the five-adapter success transaction, and read-only reopen through the DAILY_STATISTICS checks. It then stopped on a stale diagnostic expectation for the two bulk Restore controls.

Read-only inspection of the preserved `SUCCESS_TARGET.xlsm` confirmed:
- `ekaLedger_RestoreSelected`: `$A$25`, row 25, visible, action `RestoreSelectedDailyChanges`.
- `ekaLedger_RestoreAll`: `$D$25`, row 25, visible, action `RestoreAllDailyChanges`.
- The restored success state correctly has no active row-specific `ekaLedger_Restore_2` or `ekaLedger_Select_2`.
- Foreign controls remain present.

The production adapter contract derives the bulk row as `max(display_rows) + 2`. The native diagnostic had incorrectly hardcoded row 19, although its own reopened ledger DisplayRow is already read and validated dynamically. This was a stale diagnostic assertion, not a control-rendering defect. The separate native ledger-controls diagnostic also expects the bulk controls at row 25 after its populated refresh.

Correction:
- The native reopen assertion now derives the expected bulk-control row from the reopened renderer-owned DisplayRow (`display_row + 2`, one ledger row in this synthetic fixture).
- Mismatch diagnostics include expected/actual row, DisplayRow, and actual address.
- Added a regression contract test tying the native assertion to the production adapter's `bulk_row = max(display_rows) + 2` rule and rejecting the old hardcoded row 19.

Commits:
- Dynamic row correction: `0ffc152405cc5296dd751e8cd39c246a99525c1c`.
- Regression test: `9420e6513fc8cd408df621d403f5fb487d487874`.

CI must pass before the next PC native run. All prior synthetic output folders remain preserved. The next native run should use a new timestamped output folder. Production Restore/Apply remains closed.


### CI confirmation after bulk Restore row and test import corrections

The import-corrected test commit `fb264fdd2f3a60e0b5170041e45436165bc5225d` completed GitHub Actions run `49138799862` successfully on both operating systems:
- Ubuntu full regression: 3,783 passed, 1 skipped.
- Windows full regression: 3,784 passed.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.

All four jobs completed successfully. This confirms the test import correction and the dynamic bulk-control row contract pass CI. Native five-adapter acceptance is still pending the next PC run. Preserve all prior synthetic output folders; use a new timestamped folder. Production Restore/Apply remains closed.


## 2026-12-13 — Rollback preflight macro-security transition

Latest PC native run passed 44 focused tests, all five success-path adapter preflights, the five-adapter success transaction, and read-only success reopen. It then stopped at the first rollback pair (`DAILY_REPLACEMENT_FACTS`) because `DailyChangeLedgerSchemaVersion` was unreadable.

Root cause confirmed from native diagnostic control flow: success reopen correctly sets `excel.AutomationSecurity = 3` because that workbook is opened read-only for verification. The subsequent rollback-fixture loop opened fresh synthetic target/preview workbooks without restoring macro security to 1. The ledger adapter's preflight reads the embedded schema marker by calling the workbook VBA function, so the first rollback preflight could not execute it. This is diagnostic fixture setup, not a production adapter or schema-marker defect.

Correction: explicitly restore `excel.AutomationSecurity = 1` after the read-only success reopen and before entering the disposable synthetic rollback loop. The rollback workbooks are the only workbooks opened with macros enabled in this phase; later rollback reopen checks continue to set security to 3 and restore it to 1 after verification.

Added regression test asserting the security transition occurs after the read-only reopen security setting and before the rollback loop.

Commits:
- Diagnostic correction: `fe9dec211b129c5bb7d6cc235f45e6713c185b92`.
- Regression test: `cbe9c52d85dda910751241b7787d3844b776f062`.

CI must be GREEN on Windows and Ubuntu before the next PC native run. Keep every prior synthetic output. Native five-adapter acceptance remains pending; production Restore/Apply remains closed.


### Final CI confirmation — synthetic rollback macro-security correction

GitHub Actions run `49139429851` completed successfully on all four jobs:
- Windows full regression: 3,785 passed.
- Ubuntu full regression: 3,784 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

The AutomationSecurity transition correction and its ordering regression are therefore green on Windows and Ubuntu. Next PC action: fast-forward to the latest branch HEAD, rerun the focused native-contract/adapter tests, then run the native five-adapter diagnostic once in a new timestamped output folder. Preserve every previous synthetic output. Native rollback acceptance remains pending; production Restore/Apply remains closed.


## 2026-12-13 — First native rollback execution reached cross-adapter snapshot verification

Latest PC run:
- Focused tests: 45 passed.
- Five success-path adapter preflights passed.
- Five-adapter success transaction and read-only reopen passed.
- First injected failure after `DAILY_REPLACEMENT_FACTS` commit correctly triggered reverse rollback.
- Rollback was NOT accepted. Verification reported:
  - `THERAPIST_DAILY` patch rollback mismatch at B2.
  - `MASTER_SCHEDULE` rollback mismatch at row 1, column 1.
  - `DAILY_STATISTICS` rollback mismatch at row 1, column 1.
- Output preserved at `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_235113_762`.

The same shared `TherapistDailyRestoreAdapter._cell_matches` / `CellVisualSnapshot` comparison is used by these three checks. Inspection found that snapshots retain both resolved `Font.Color` and the secondary `Font.ColorIndex`, while restoration writes `Font.Color` when available. Excel can normalize the palette index while preserving the resolved rendered color. This is a plausible common cause, but the prior native output only reported the first mismatching cell, not differing fields, so it is not yet proven.

A narrowly scoped equivalence correction now treats resolved `Font.Color` as authoritative when equal and ignores the redundant palette index in that case; it still compares actual resolved color and preserves ColorIndex comparison when no resolved color is available. Added regression coverage for same RGB/different palette index, changed RGB, and palette-only snapshots.

Commits:
- Adapter comparison: `9fef86a0dcc819f4e665265741a37ac465ff7038`.
- Regression test: `411dd7796ceb7874c3df5b0d648e49787c34d68d`.
- Missing stdlib `dataclasses.replace` import correction: `0a15e9bfb0d6f0c0cdbee7f096cf67eed7ef8827`.

CI for the import-corrected HEAD is running. Do not start another native run until all four CI jobs pass. If the next native run still fails at a cell snapshot, add field-level mismatch diagnostics before changing further restore behavior. Preserve all prior outputs. Production Restore/Apply remains closed.


## Confirmed rollback mismatch — Excel Interior.Pattern

Read-only inspection of the preserved native output pair `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_235113_762` compared baseline and rolled-back cells directly in Excel.

For all three previously reported cells (THERAPIST_DAILY!B2, MASTER_SCHEDULE!A1, DAILY_STATISTICS!A1), values, formulas, number formats, alignment, protection, font attributes, font colors, and interior colors matched. The sole observed difference was `Interior.Pattern`:
- Baseline: `-4142` (`xlNone`, no fill).
- Rollback: `1` (`xlSolid`).

Confirmed cause in shared `TherapistDailyRestoreAdapter._restore_cell`: it set `Interior.Pattern` first, then assigned `Interior.Color` and `Interior.PatternColor`. Excel normalizes the no-fill pattern to solid after the subsequent color writes.

Correction committed: assign Interior.Color and Interior.PatternColor first, then set Interior.Pattern last. Added a regression test that asserts this exact COM property-write order and preserves `xlNone`.

Commits:
- `ebce57f129345b201bc0a8535a30e3019af6a735` — code.
- `4b54c41c0c45c00e5b3f61dbe54efa48bd38604f` — regression test.

The GitHub workflow-run lookup currently returns no run records for these commits, so CI status is not yet confirmed. Do not start another native run until CI is confirmed green. Next native action should be targeted: rerun the focused test set and a native diagnostic that reaches the first rollback case; inspect whether the three Interior.Pattern values now remain `-4142`. Do not repeat the entire broad test matrix unnecessarily. Preserve all prior outputs. Production Restore/Apply remains closed.


### CI confirmation — Interior.Pattern rollback correction

GitHub Actions run `49169462543` completed all four jobs successfully for the regression-test commit:
- Windows full regression: 3,787 passed.
- Ubuntu full regression: 3,786 passed, 1 skipped.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.

The current branch source was re-read and confirms the corrected order in `_restore_cell`: assign `Interior.Color`, then `Interior.PatternColor`, then `Interior.Pattern` last. The regression test for this exact COM write order is present.

Next PC step: fast-forward to the current branch HEAD, run the focused adapter tests, then run the native five-adapter diagnostic once in a new timestamped output folder. The immediate acceptance question is whether the rollback checks now preserve `Interior.Pattern=-4142` at the three previously mismatching cells. If the first rollback passes, allow the diagnostic to continue through the remaining rollback adapters. Preserve all prior outputs. Production Restore/Apply remains closed.


## Second confirmed rollback mismatch — Excel border LineStyle

Read-only Excel inspection of `DIOMIL_RESTORE_PATTERN_FIX_NATIVE_20261214_000608_266` compared the baseline `FICTIONAL_RESTORE_TEMPLATE.xlsm` with `ROLLBACK_DAILY_REPLACEMENT_FACTS_TARGET.xlsm`.

For the same three reported cells:
- `THERAPIST_DAILY!B2`: all four border edges 7/8/9/10 changed from `LineStyle=-4142` (xlLineStyleNone) to `LineStyle=1` (xlContinuous).
- `MASTER_SCHEDULE!A1`: same four-edge change.
- `DAILY_STATISTICS!A1`: edges 7/8/9 changed to 1; edge 10 remained -4142.
- Border Weight and Color remained equal (2 and 0); Interior.Pattern is now equal at -4142 in baseline and rollback.

This proves the remaining three adapter failures are caused by border restoration order, not Interior.Pattern. Shared `_restore_cell` previously assigned `Border.LineStyle` first and then Weight and Color. Excel turns a no-line border into a continuous line when those attributes are subsequently written.

Correction committed: set Weight, then Color, then LineStyle last for each edge. Added a regression test asserting this exact order on all four edges with `xlLineStyleNone`.

Commits:
- `45c171ea2c8f249e3ce78678464f23fee553722a` — code.
- `66852d558d47f0959e22ca2b6b7efa9cfcaa3098` — regression test.

The latest native run is preserved at `Excel/previews/DIOMIL_RESTORE_PATTERN_FIX_NATIVE_20261214_000608_266`. Do not rerun native acceptance until CI for the border-order fix is confirmed green. Then run focused tests and one native acceptance execution; expected next result is that the first rollback case clears the three prior snapshot mismatches, allowing the remaining four failure-injection cases to execute. Preserve all prior outputs. Production Restore/Apply remains closed.


## Third native rollback checkpoint — panel visual snapshot mismatch

Native run output preserved at `Excel/previews/DIOMIL_RESTORE_BORDER_FIX_NATIVE_20261214_002902_332`.

Observed:
- Synthetic template and ledger source integrity passed (820 lines; expected SHA-256 matched).
- Five-adapter success transaction, read-only reopen, and all five adapter preflights passed.
- First injected rollback case `ROLLBACK_DAILY_REPLACEMENT_FACTS` reached rollback verification.
- Prior cell-level mismatches for `Interior.Pattern` and border `LineStyle` no longer appeared.
- Rollback still correctly refused acceptance because `THERAPIST_DAILY panel cells rollback mismatch`.

The failing comparison is `current_panel.panel_cells != snapshot.panel.panel_cells`. Each panel cell snapshot includes values/formula, number format, alignment, protection, font properties, interior properties, all four border edges, and per-character font properties. The current exception does not identify the first differing cell or field. Do not guess or weaken the comparison.

Next step: use the preserved baseline `FICTIONAL_RESTORE_TEMPLATE.xlsm` and `ROLLBACK_DAILY_REPLACEMENT_FACTS_TARGET.xlsm` in this output folder, opened read-only with macros disabled, to compare the original panel A:G from its title row through max ledger DisplayRow + 2. Produce field-level differences for each cell snapshot, including per-character font properties and four border edges. Use that evidence to identify whether the renderer's rollback refresh normalizes a particular property or fails to restore a panel cell. Do not rerun native acceptance yet. Preserve all prior outputs. Production Restore/Apply remains closed.


## 2026-12-14 — THERAPIST_DAILY panel snapshot FontColorIndex mismatch (29 cells)

Read-only PC inspection compared the preserved native pair from `DIOMIL_RESTORE_BORDER_FIX_NATIVE_20261214_002902_332`. Panel bounds were identical (`PANEL_START=21`, `PANEL_END=25`) in baseline and rollback. Exactly 29 panel cell-property differences were reported, all `FontColorIndex`: baseline `1`, rollback `-4105`. No other field differed in the full panel inspection (including values/formulas, resolved font color, interior, borders and per-character font).

Code review identified a verification inconsistency: individual patch cells use `_cell_matches`, which tolerates Excel palette-index normalization only when resolved `Font.Color` matches; panel cells were compared as raw `CellVisualSnapshot` tuples, bypassing that existing rule.

Correction: extracted `_snapshots_match(current, expected)` for the same strict resolved-color comparison, delegated `_cell_matches` to it, and applied it individually to each panel snapshot cell in `verify_restored_snapshot`. Added explicit row/count/coordinate diagnostics. The comparison still refuses differences in actual font color, value, border, per-character font, or any other snapshot attribute. Added behavioral regression test for accepted palette normalization and rejected real visual/content changes.

Commits:
- `e1331370529d8dbe439d2031e6ad80067fc40516` — code.
- `cbac2ad6dbee38ab9df8b6c4af7927afe9accfd4` — regression.

CI for the new regression commit must be verified before another PC native run. The first injected rollback case remains unaccepted until native validation. Preserve all synthetic outputs; production Restore/Apply stays closed.


## 2026-12-14 — First rollback verified; reopened row-control diagnostic hardcoded line

Native run preserved at `Excel/previews/DIOMIL_RESTORE_PANEL_FIX_NATIVE_20261214_231759_723`.
Focused unit tests: 49 passed. Five-adapter success transaction and read-only success reopen passed. The first fault-injected rollback `ROLLBACK_DAILY_REPLACEMENT_FACTS` passed transaction rollback verification and advanced to `reopen_rollback_DAILY_REPLACEMENT_FACTS_readonly`. The read-only reopen failed only at `Reopened THERAPIST_DAILY row Restore control position mismatch`; the later rollback cases have not yet been executed.

Source audit revealed a deterministic stale diagnostic assumption, not proven production-renderer corruption: `_assert_state` already validates the row's ledger `DisplayRow`, the panel content, and the bulk controls relative to `DisplayRow`, but checked `ekaLedger_Restore_2` and `ekaLedger_Select_2` against a hardcoded row 17. This contradicts the dynamic panel anchor `DisplayRow` and previous observed panel positions. Corrected both row-control assertions to require `TopLeftCell.Row == display_row`, with expected/actual row and control address in mismatch diagnostics.

Commits:
- `2654afb90e3415202b30dae65f6818f12090a098` — diagnostic correction.
- `368423fb9057e54b8524ebdf1830171419a26de8` — targeted regression test.

Do not infer that all five rollbacks passed: only first transaction rollback verified; read-only reopen and remaining four cases are still pending. Confirm GitHub CI before next native test. Preserve all prior synthetic outputs; production Restore/Apply stays closed.


## 2026-12-14 — FIVE-ADAPTER SYNTHETIC NATIVE ACCEPTANCE GREEN (operator PC evidence)

The operator completed the exact guarded native diagnostic on Windows Excel with `NATIVE_EXIT_CODE=0` and `FIVE_ADAPTER_NATIVE_ACCEPTANCE=GREEN`.

Preserved evidence folder (operator PC, not in GitHub):
`Excel/previews/DIOMIL_RESTORE_ROW_CONTROL_NATIVE_20261214_232358_368`

Evidence markers from complete operator log:
- `GIT_SYNC=GREEN`, `LEDGER_SOURCE_MATCH=YES`, `LEDGER_EXPECTED_LINES=820`, `LEDGER_ACTUAL_LINES=820`, expected/actual SHA-256 `a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7`.
- `NATIVE_STAGE=execute_five_adapter_success_transaction` completed and the success workbook was reopened read-only.
- Each of five adapter preflights completed for each case.
- `ROLLBACK_DAILY_REPLACEMENT_FACTS=GREEN`.
- `ROLLBACK_DAILY_CHANGE_LEDGER=GREEN`.
- `ROLLBACK_THERAPIST_DAILY=GREEN`.
- `ROLLBACK_MASTER_SCHEDULE=GREEN`.
- `ROLLBACK_DAILY_STATISTICS=GREEN`.
- `DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE=GREEN`.
- `SUCCESS_CASE=YES`, `FAILURE_POINTS_TESTED=5`, `ALL_FIVE_PRODUCTION_ADAPTERS_ROLLBACK_AND_REOPEN_VERIFIED=YES`.
- `PREVIEW_WORKBOOKS_UNCHANGED=YES`, `EXISTING_WORKBOOKS_OPENED=NO`, `REAL_PATIENT_DATA_USED=NO`, `PRODUCTION_RESTORE_OR_APPLY_INVOKED=NO`, `VBA_RESTORE_GATE_REMAINS_CLOSED=YES`.

Scope: this **closes the synthetic five-adapter native transaction/rollback-and-reopen acceptance gate**. It does NOT approve clinical/real-data workflows, operator demo acceptance, production Restore/Apply or the VBA Restore gate. Keep all synthetic evidence and frozen/private XLSM unchanged. DO NOT rerun the accepted native diagnostic without a material code change/explicit new acceptance need. The next work should prioritize the incomplete operational demo and the separate documented gating issues, not more synthetic Restore repeats.
