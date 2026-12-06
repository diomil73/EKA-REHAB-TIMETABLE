# D01.1 — Ledger schema guard implementation checkpoint
Date: 2026-12-06
Branch: `work/afternoon-medical-scope-20261115`

## Changes committed
- `Python/tools/restore_daily_replacement_facts.py`: defines the exact legacy A:S header signature and a fail-closed validator. The output backend validates an existing `DAILY_CHANGE_LEDGER` immediately after opening the disposable output workbook and before the first business write (MASTER projection, patches, statistics, facts, or ledger).
- A missing optional ledger remains tolerated by this backend, preserving its previous optional-sheet behavior. An existing ledger must match all 19 expected headers exactly. The modern A:L signature and unknown/mixed headers are rejected before business mutation.
- `Tests/test_authoritative_bulk_daily_restore.py`: adds cases for exact legacy acceptance, modern A:L rejection, unknown/mixed header rejection, and source-order assertion that preflight precedes the first output write.

Commits:
- `b158fb93d4d296be2e3c1af740cee56fec349543` — schema guard
- `6d5ba25104fd987b3c1a72b869a61abb56b01d2f` — schema unit tests
- `fd2672532e2c6ef796f5d3e336e8b287e3d533fa` — preflight ordering regression test

## Verification status
- GitHub Actions push runs queried for the final commit: none returned.
- Tests have **not** been executed in a local checkout or CI in this session. No green test result is claimed.
- No Excel workbook was opened, no VBA executed, no Restore/Apply run, and no real or synthetic workbook was modified.

## Next verification
1. On the operator PC, sync this exact branch/commit.
2. Run only the focused file first: `Tests/test_authoritative_bulk_daily_restore.py`.
3. If green, run related restore source tests: `Tests/test_daily_restore_bridge_preview.py`, `Tests/test_daily_restore_bridge_contract.py`, and `Tests/test_authoritative_daily_restore.py`.
4. Inspect the diff and run the existing synthetic native diagnostic only if the Python contract tests pass. No real workbook; do not activate macros for source-level tests.
5. Keep D01.1 pending until the current final demo's installed ledger schema is identified from a fresh disposable build and the native Save/Close/Reopen verification is completed.

**D01.1 remains IN_PROGRESS / NOT PASSED.**

## Verification update — 2026-12-06 (after commits listed above)

The branch's subsequent exact code/test HEAD is `8be70481b177cb3dfef40e5d10e51e5941ca6eb1` (includes the schema-guard tests and the import correction). Exact Actions run [47676219465](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47676219465) completed **4/4 SUCCESS**:
- Windows complete regression: 3,482 passed / 32 warnings.
- Ubuntu complete regression: 3,481 passed / 1 skipped / 31 warnings.
- Synthetic safety: 233 passed on each OS.

Operator PC also supplied a separate native MASTER ownership result: `MASTER_SCHEMA_OWNERSHIP_NATIVE=GREEN`, 11-column and 13-column schemas GREEN, N:P sentinels preserved, no existing workbook opened, macros disabled, Restore/Apply not invoked. Output: `Excel/previews/DIOMIL_MASTER_SCHEMA_ACCEPTANCE_20261206_183308_536`.

These results supersede the earlier statement that the schema guard had no CI execution. They do **not** close D01.1: installed-ledger identity and five-sheet ownership/native bounds remain open. No native ledger preflight proof, Restore, Apply or operational acceptance is claimed.

## Native schema-preflight diagnostic added — 2026-12-06

Added `Python/tools/diagnose_daily_restore_ledger_schema_native.py` and `Tests/test_diagnose_daily_restore_ledger_schema_native.py` in commit `7d4eb42229761f0fd5ed6067d7eb16d0ff75a986`. Exact Actions run [47677314286](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47677314286): 4/4 SUCCESS; Windows 3,484 passed / 29 warnings; Ubuntu 3,483 passed / 1 skipped / 30 warnings; synthetic safety 233 passed per OS.

The native diagnostic is prepared but **not yet run in Excel**. It uses three newly generated fictional XLSX cases and calls the production COM schema preflight; it does not open existing workbooks or invoke macros/Restore/Apply. Next PC step: run it once with a unique, non-existing output directory and return the full output. D01.1 remains IN_PROGRESS / NOT PASSED.

## Operator-PC native result and diagnostic correction — 2026-12-06

Run `DIOMIL_DAILY_RESTORE_LEDGER_SCHEMA_NATIVE_20261206_191323_414` produced overall RED due solely to a wrong expected outcome for the modern A:L fixture. JSON details:
- legacy A:S: accepted; no business writes; Save/Close/ReadOnly-Reopen unchanged.
- modern A:L: rejected by production guard with expected schema mismatch; no business writes; Save/Close/ReadOnly-Reopen unchanged. The diagnostic had incorrectly set `should_reject=False`, so marked the correct behavior as failure.
- malformed A:S: rejected; no business writes; Save/Close/ReadOnly-Reopen unchanged.
Thus persisted state was unchanged in all three cases. This is native evidence of the guard's observed behavior, but the overall diagnostic needs rerun after fixing its expectation.

Correction commit `0545ec78242bae88667ecf08950f5743090ccb63` sets modern A:L to expected rejection and adds a focused regression assertion. Exact Actions [47677944599](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47677944599): 4/4 SUCCESS; Windows 3,485 passed / 32 warnings; Ubuntu 3,484 passed / 1 skipped / 30 warnings; synthetic safety 233 passed per OS.

**Next PC step:** sync to `0545ec78`, rerun the diagnostic once into a new unique output directory, and provide full console output and JSON. Do not repeat the prior output folder. D01.1 remains IN_PROGRESS / NOT PASSED; no Restore/Apply or operational acceptance.

## Corrected native Excel COM verification — 2026-12-06

Operator-PC run `DIOMIL_DAILY_RESTORE_LEDGER_SCHEMA_NATIVE_RETRY_20261206_192858_632` completed:
- `DAILY_RESTORE_LEDGER_SCHEMA_NATIVE=GREEN`
- `LEGACY_A_S_ACCEPTED=YES`
- `MODERN_A_L_REJECTED=YES`
- `MALFORMED_SCHEMA_REJECTED=YES`
- `SAVE_CLOSE_READONLY_REOPEN=YES`
- Existing workbooks opened NO; macros enabled NO; Restore/Apply invoked NO.
- Exit code 0.

This is actual native Excel COM evidence for the batch backend's DAILY_CHANGE_LEDGER schema preflight and persistence on fictional files. The earlier RED was solely the incorrect expected-result flag for modern A:L; the corrected diagnostic now passes.

**D01.1 remains IN_PROGRESS / NOT PASSED; accepted count remains 8/72.** Five-sheet ownership is not yet complete. Next focused native proof: DAILY_REPLACEMENT_FACTS exact schema and status-only update with negative duplicate/missing/malformed cases and Save/Close/Read-only-Reopen. No production workbook, Restore or Apply.

## Next native ownership scope prepared — DAILY_REPLACEMENT_FACTS (2026-12-06)

The prior native ledger schema probe is GREEN: `DIOMIL_DAILY_RESTORE_LEDGER_SCHEMA_NATIVE_RETRY_20261206_192858_632`, exit 0. Exact legacy A:S accepted; modern A:L and malformed rejected; Save/Close/Read-only-Reopen YES; no existing workbook, macros, Restore or Apply.

Added `Python/tools/diagnose_daily_replacement_facts_ownership_native.py` and focused tests in commit `bf49f2783cba6fcb27d0508209d218d60fe56ea6`. It calls only the isolated production worker `_mark_replacement_fact_rows` on four new fictional workbooks: valid selected ID (only J/Status changes), malformed schema, duplicate ID, missing ID. It checks all other row/cell values, K/L sentinels and persisted state after Save/Close/Read-only-Reopen. Exact CI run [47679845988](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47679845988) was pending when this note was written. Do not run native probe until CI completes GREEN. D01.1 remains IN_PROGRESS / NOT PASSED; total 8/72.

## DAILY_REPLACEMENT_FACTS diagnostic CI result — GREEN (2026-12-06)

Exact commit `bf49f2783cba6fcb27d0508209d218d60fe56ea6`, Actions [47679845988](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47679845988): 4/4 SUCCESS.
- Windows regression: 3,488 passed / 32 warnings.
- Ubuntu regression: 3,487 passed / 1 skipped / 30 warnings.
- Synthetic safety: 233 passed on each OS.

The native diagnostic and focused tests are CI-validated. Native Excel execution is pending. Next PC step: sync to `bf49f278`, run `diagnose_daily_replacement_facts_ownership_native.py` once with a unique output directory. It exercises only the isolated production worker using four fictional workbooks; no existing workbook, VBA, full Restore or Apply. D01.1 remains IN_PROGRESS / NOT PASSED; total 8/72.

## DAILY_REPLACEMENT_FACTS native ownership — GREEN (2026-12-06)

Exact commit `cd04740facb8ffd0adb23f7fa49430c060ca9eb0`, Actions [47684233856](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47684233856): 4/4 SUCCESS.

Operator-PC run `DIOMIL_REPLACEMENT_FACTS_FINAL_NATIVE_20261206_202049_034`, exit 0:
- exact A:J headers validated;
- only selected J/Status changed;
- VeryHidden verified after worker and after Save/Close/Read-only-Reopen;
- malformed schema, duplicate ID and missing ID rejected;
- Save/Close/Read-only-Reopen passed;
- no existing workbooks, macros disabled, no full Restore/Apply.

The previous COM exception was fixture-only: the synthetic workbook lacked a second visible worksheet, while the production worker correctly sets the facts sheet VeryHidden. A visible companion sheet was added to the fixture; production worker behavior was not changed.

This closes the native proof for the isolated replacement-facts status worker, not the five-sheet Restore transaction or D01.1. **D01.1 remains IN_PROGRESS / NOT PASSED; accepted count remains 8/72.**

Next: identify the actual final-demo installer/build path and embedded ledger header/module in a fresh disposable build, then finish the five-sheet write-boundary and copy/rollback matrix. Do not repeat the successful facts/ledger/MASTER/THERAPIST_DAILY/statistics native probes without a relevant code change.

## 2026-12-06 — Final private demo shell inheritance path clarified (source-only)

Read-only source trace:
- `Python/tools/prepare_real_data_practice_demo.py::run_private_trial` passes the explicit `--shell` input as `intake` to `seed_trial_demo_workbook`.
- `Python/rehab_excel/trial_demo_native_seed.py::seed_trial_demo_workbook` byte-copies that intake shell to a fresh private staging XLSM, seeds PATIENTS/planner data, refreshes the existing MASTER renderer/style/navigation/census, verifies, and publishes. It does **not** call either ledger installer, replace `modDailyChangeLedger`, or migrate DAILY_CHANGE_LEDGER.
- `assert_clean_native_demo_shell` checks that any existing DAILY_CHANGE_LEDGER has no old data rows, but it does not validate its header signature or embedded VBA module identity.
- Separately, `build_unified_preview.py` invokes `build_registration_menu_preview.py`, which installs the modern A:L ledger. `build_daily_restore_bridge_preview.py` is a separate legacy A:S bridge-preview tool; source review does not show it being invoked by the private trial-demo seed path.

**Consequence:** the actual private demo's ledger schema/module is inherited from the exact `--shell` file supplied to `prepare_real_data_practice_demo.py`. Source alone does not establish which shell the operator will supply. Do not infer modern A:L or legacy A:S from the module name or from either standalone builder.

**Next fail-closed action:** identify the approved empty intake shell and its provenance, then inspect a fresh disposable copy's DAILY_CHANGE_LEDGER header row and embedded `modDailyChangeLedger` source read-only (macros disabled). Before any build/Restore, add a schema/module identity gate to the shell preflight or reject an unrecognized signature. No production workbook, ledger migration, Restore or Apply. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.
