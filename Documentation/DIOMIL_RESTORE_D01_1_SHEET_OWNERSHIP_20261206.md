# DIOMIL — D01.1 Restore sheet ownership / ledger-schema reconciliation
Date: 2026-12-06
Branch: `work/afternoon-medical-scope-20261115`
Evidence: read-only inspection of tracked GitHub source at `75756e064cf17092404940bd7d96ca5f4dc7102a`.
Acceptance: D01.1 **IN_PROGRESS / NOT PASSED**. No workbook, VBA or patient-care transaction exercised.

## Scope of the five-sheet copy
`Python/rehab_excel/daily_restore_in_session_vba.py::RestoreSheetNames` lists exactly:
1. `DAILY_REPLACEMENT_FACTS`
2. `DAILY_CHANGE_LEDGER`
3. `THERAPIST_DAILY`
4. `MASTER_SCHEDULE`
5. `DAILY_STATISTICS`

`SyncRestoreSheetSet` uses each source sheet's A1-anchored `MeaningfulRestoreRange` determined by last nonempty/formula row and column, then `Range.Copy Destination`. It performs **no sheet-specific schema/ownership validation**, no target-side trailing-cell clearing, and no explicit protection transition. The same helper is used for preview import and rollback. `ValidateRestoreSheetSet` validates sheet *existence*, not headers/schema/protected layouts.

## Sheet-specific ownership evidence
| Sheet | Source-backed writer and permissible business target | Guardrails / unresolved |
|---|---|---|
| DAILY_REPLACEMENT_FACTS | `daily_replacement_facts.py::HEADERS` exactly A:J, row 1 is immutable headers, rows 2+ are fact records. Authoritative batch restore `restore_daily_replacement_facts.py::_mark_replacement_fact_rows` validates exact headers and replacement-ID uniqueness, then transitions **only J (Status)** on matched ACTIVE fact rows; history/other fields preserved. | Do not clear historic facts or headers; dynamically created veryHidden sheet; authorization/actual protected state still to verify. |
| DAILY_CHANGE_LEDGER | Two *incompatible* tracked schemas share sheet name and VBA component name `modDailyChangeLedger`. See detailed conflict below. | Do not change any ledger column until its **actual installed schema** is determined and validated; no migration is authorized. |
| THERAPIST_DAILY | Operational multiwriter projection with buttons and ledger panel. Modern `daily_change_ledger_in_place_vba.py` panel uses **A:G**, gated by its `Αλλαγές ημέρας` ownership header. Legacy `daily_change_ledger_vba.py` uses **A:H** based on R1 anchor, and clears a 101-row band. | A whole A1 rectangle is not a safe writable/clearable surface. Preserve schedule, toolbar, form controls and `OnAction`, with explicit panel ownership/extent checking. |
| MASTER_SCHEDULE | Derived dynamic projection. `restore_daily_replacement_facts.py::_apply_master_projection` derives a template-row/last-row extent and calls `A{template_row}:P{clear_last}.ClearContents()`, reconstructing formulas in the supported 11- or 13-column source schema and formatting. | Validate headers and row ownership; preserve header/toolbar/shape and formula/doctor/infectious display state. A:P is a **currently used writer scope**, not automatic license to clear arbitrary cells, including outside active schema. |
| DAILY_STATISTICS | Generated report A:C. Both `daily_statistics_writer.py::write_daily_statistics` and restore backend `_write_statistics` call `Cells.Clear()` on **this sheet** when existing, then merge A1:C1, title A1, headers A3:C3, data A4:C(3+row_count). | Standalone sheet regeneration design; test merged region, protection, shapes and owned dynamic bounds. Do not copy global `Cells.Clear` to other sheets; distinct from legacy `STATISTICS`. |

## Critical ledger schema conflict (confirmed from tracked code, not observed live-data corruption)
**Modern in-place ledger** `Python/rehab_excel/daily_change_ledger_in_place_vba.py::HEADERS` has 12 headers:
- `J/10 = Status`, `K/11 = RestoredAt`, `L/12 = DisplayRow`.
- Its `MarkLedgerChangeRestored` writes J/K.
- `ensure_daily_change_ledger_sheet` refuses an existing veryHidden ledger with mismatching A:L headers and does not clear an existing sheet; it is **not** a migration.

**Legacy preview ledger** `Python/rehab_excel/daily_change_ledger_vba.py::install_daily_change_ledger_preview` has 19 headers A:S:
- `L/12 = Status`, `Q/17 = RestoredAt`, `S/19 = DisplayRow`; R1 records the presentation-panel anchor.
- Its installer **clears an existing ledger** via `ledger.Cells.Clear()`, then writes legacy headers; do **not** run this installer on any existing ledger without an independently proven disposable/migration contract.
- Both installers replace the `modDailyChangeLedger` VBA module. One cannot infer which is installed from module name alone.

**Authoritative batch Restore backend** `Python/tools/restore_daily_replacement_facts.py::_mark_ledger_rows` writes **L/12 = RESTORED** and **Q/17 = datetime** after searching rows by ChangeID (A), but **does not first validate either 12- or 19-column ledger headers**. Under the modern schema it would overwrite L/DisplayRow; under the legacy schema it is consistent with the header positions. Absence of the ledger is silently tolerated by the backend, but the in-session five-sheet sync separately requires its existence.

This constitutes a concrete **source-level incompatible write contract**. It is not proof the conflicting backend has executed on a modern ledger, nor proof which module was installed in the current demo. Mark D01.1 PENDING until installed-schema identity and safe behavior are proven.

## Restore paths are distinct
- `daily_restore_in_session_vba.py::RunAuthoritativeRestore` calls backend preview and five-sheet range-copy; its preflight now verifies listed sheets exist before initial Save. Snapshot rollback remains unverified without persisted readback.
- `daily_change_ledger_in_place_vba.py::ApplyDailyChangeRestorePayload` has separate journal-gated payload processing, DAILY_INPUT A:E source-clears, validated PATCH writes, modern J/K ledger update, snapshot copy-back and Save. Its `RestoreOneSheetFromRollback` calls **whole-sheet `Cells.Clear`** on DAILY_INPUT, ledger, THERAPIST_DAILY and MASTER_SCHEDULE. That behavior **must not** be conflated with five-sheet range-copy nor adopted without ownership proof.

## Fail-closed next sequence
1. Inspect tracked *installer/build invocation paths*, plus actual embedded `modDailyChangeLedger` and sheet header row on a **fresh disposable workbook**. Do not use the historical frozen BF/H* artifacts for mutable diagnosis.
2. Add a read-only schema preflight to the batch Restore path, choosing behavior **by exact validated header signature** or safely rejecting unknown/mixed schemas; do not silently rewrite L/Q on modern A:L.
3. Derive and check each sheet's owned dynamic region, formulas and forbidden cells before any trailing clearing. Verify protections and merged/shape/button invariants on new fictional native workbook.
4. Add targeted synthetic negative cases for modern A:L ledger, legacy A:S ledger, mismatched header, duplicate ID and unrelated target cells, then native Save/Close/Reopen verification; do not repeat already GREEN fixed-bound Range.Copy/Protect primitive tests absent code change.
5. Keep Restore, Apply and grouped Save disabled until their separate acceptance gates. Preserve all frozen and forensic evidence. No real patient records in GitHub.

**Gate D01.1 result: NOT PASSED.** This document records source facts and blockers only; it is not operational acceptance or authorization to mutate clinical workbooks.

## Additional native evidence — THERAPIST_DAILY modern ledger renderer (2026-12-06)

Operator PC executed `Python/tools/diagnose_therapist_daily_ledger_controls_native.py`: `THERAPIST_DAILY_LEDGER_NATIVE=GREEN`, exit 0. The installed VBA source readback matched after VBA identifier-case normalization (546 lines; equal canonical SHA-256). Assertions: empty-ledger no-op; foreign controls preserved (including misleading `ekaLedger_` prefix, foreign `OnAction`, checkbox and non-Form-Control shape); old owned controls selectively refreshed/repositioned; program/schedule sentinels unchanged; panel and controls persisted after Save/Close/ReadOnly Reopen; VBA project persisted. Output: `Excel/previews/DIOMIL_THERAPIST_LEDGER_ACCEPTANCE_20261206_174437_538`.

**Scope boundary:** this is a fictional workbook native Excel test of the modern `daily_change_ledger_in_place_vba.py` renderer only. It does not identify the embedded ledger schema/module in the current demo, prove the legacy A:S bridge installer, test the five-sheet Restore copy/rollback, or invoke operational Restore/Apply. It is supporting evidence for THERAPIST_DAILY ownership, not D01.1 acceptance by itself. D01.1 remains **IN_PROGRESS / NOT PASSED** until all five sheet scopes, actual installed schema identity, and batch backend compatibility are reconciled.

## Native DAILY_REPLACEMENT_FACTS worker proof — 2026-12-06

Operator-PC native Excel COM run `DIOMIL_REPLACEMENT_FACTS_FINAL_NATIVE_20261206_202049_034`, exit 0. Exact A:J headers; only selected J/Status changed; production VeryHidden behavior verified after worker and after Save/Close/Read-only-Reopen; malformed schema, duplicate ID and missing ID rejected. No existing workbook opened, macros disabled, full Restore/Apply not invoked.

The earlier COM exception was caused by the synthetic fixture having only one visible worksheet. The production worker correctly sets the facts sheet VeryHidden; the fixture was corrected by adding a separate visible companion sheet. Production worker code was not changed. Exact CI: commit `cd04740facb8ffd0adb23f7fa49430c060ca9eb0`, Actions [47684233856](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47684233856), 4/4 SUCCESS.

**Scope limit:** this is native proof for the isolated replacement-facts status worker only. It does not resolve actual final-demo build/install path or embedded ledger identity, and does not prove five-sheet copy/rollback. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.

## 2026-12-06 — Private demo seed inherits the supplied intake shell ledger (source-only)

Read-only source trace confirms `prepare_real_data_practice_demo.py::run_private_trial` passes its explicit `--shell` as `intake` to `seed_trial_demo_workbook`. The seed copies that shell into a new private staging XLSM, writes the approved patient/planner projection, refreshes the existing MASTER display/style/navigation/census, verifies and publishes. It does **not** install either ledger variant, replace `modDailyChangeLedger`, or migrate DAILY_CHANGE_LEDGER.

`assert_clean_native_demo_shell` checks that existing DAILY_CHANGE_LEDGER rows are empty, but currently does not validate the ledger's exact header signature or embedded VBA source. Thus the final private demo inherits ledger schema/module identity from the exact supplied shell.

Separately, `build_unified_preview.py` invokes `build_registration_menu_preview.py`, which installs modern A:L; `build_daily_restore_bridge_preview.py` is a distinct legacy A:S bridge-preview path. Neither proves which shell is supplied to the private real-data seed.

**Next:** identify the approved empty intake shell and provenance, then read-only inspect a fresh disposable copy's DAILY_CHANGE_LEDGER headers and embedded `modDailyChangeLedger` source with macros disabled. Add a fail-closed schema/module identity preflight before any build/Restore or reject unknown signatures. No migration or operational Restore/Apply. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.
