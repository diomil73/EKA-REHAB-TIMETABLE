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


## 2026-12-13 addendum — exact dual-schema Restore dispatch (source + CI GREEN; native proof pending)

The earlier source-level conflict is now addressed without migration or header rewriting. `Python/tools/restore_daily_replacement_fact.py::classify_daily_change_ledger_headers` accepts only either exact signature and returns an explicit immutable column map:
- Modern A:L (`daily_change_ledger_in_place_vba.HEADERS`): Status J/10, RestoredAt K/11, DisplayRow L/12.
- Legacy A:S (`LEGACY_DAILY_CHANGE_LEDGER_HEADERS`): Status L/12, RestoredAt Q/17, DisplayRow S/19.
Trailing blank cells are ignored; missing, reordered, mixed or extra non-empty headers fail closed. The legacy-only compatibility validator remains available for code that explicitly requires A:S.

Both restore paths now use the same exact classifier. Single restore `_mark_ledger_restored` discovers the last nonempty header cell and writes only the selected Status/RestoredAt columns. Bulk `_RestoreOutputBackend._validate_ledger_schema` stores the schema map before `_apply_master_projection` or any business write; `_mark_ledger_rows` refuses to write unless that preflight ran, then writes only the mapped columns. This is a source-level compatibility fix, not a schema migration and not proof that the embedded VBA module matches the selected schema.

Updated synthetic tests cover both exact signatures, the correct column mappings, trailing blanks, malformed/mixed schemas, duplicate ChangeID rejection, preservation of DisplayRow, and the requirement for prior preflight. Upgraded `Python/tools/diagnose_daily_restore_ledger_schema_native.py` to create three fresh fictional XLSX workbooks (modern, legacy, malformed), run the production classifier and production row writer through Excel COM, verify only owned Status/RestoredAt cells change, then Save/Close/ReadOnly-Reopen. It sets AutomationSecurity=3, does not invoke macros, and never opens an existing workbook. It is the next PC-native proof and has NOT yet been run.

Code/test/native-diagnostic commits: `f4f02da75e3d7fb3691bd9986f3f88a9cdc8ee08`, `e2f27f57bd4c866ff5091e6da81430ca64b6ac07`, `8ed56b8acf8ffe99db156a09a921d6eb4bee29bc`, `60c1bfce802d343d813608ce48dbe01ce90ceecf`, `bbe164842ebaab16740f00b3f948664d4309b013`, `a2b03f98b2520eb3ce5fce4456184f076a291199`, `fb0e2d5795458e7c8a17b09265e764c487c78dad`, `ac346aba1c317fbc3634b6c841bd598754f9a388`, `b5dfc81712ca8d4c307fbc50a41575a4586e8e17`. Final CI run `49092534884` completed 4/4 SUCCESS: Windows full regression **3,674 passed / 29 warnings**; Ubuntu **3,673 passed / 1 skipped / 26 warnings**; both synthetic safety jobs SUCCESS. No workbook was opened, no macros executed, and no Save/Restore/Apply performed by this source/CI work.

**Next PC step:** fast-forward to the current branch tip, verify tracked worktree is clean while preserving untracked files, then run only `Python/tools/diagnose_daily_restore_ledger_schema_native.py --output-dir Excel/previews/DIOMIL_LEDGER_SCHEMA_DISPATCH_NATIVE_<timestamp>` with a new unused output directory. Expected aggregate outputs: `LEGACY_A_S_ACCEPTED_AND_MAPPED=YES`, `MODERN_A_L_ACCEPTED_AND_MAPPED=YES`, `MALFORMED_SCHEMA_REJECTED=YES`, `OWNED_COLUMNS_ONLY=YES`, `SAVE_CLOSE_READONLY_REOPEN=YES`. This is synthetic Excel COM only. Do not run any real workbook Restore/Apply or re-run the older legacy-only diagnostic. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance remains 8/72; privacy and operational acceptance NO.


## 2026-12-13 follow-on source review — five-sheet in-session ownership

Read-only review of `Python/rehab_excel/daily_restore_in_session_vba.py`, the five sheet writers and the authoritative backend identified the next concrete D01.1 blockers. No source was changed in this follow-on review.

1. `ValidateRestoreSheetSet` checks only that the five named worksheets exist. `SyncRestoreSheetSet` then copies one A1-anchored bounding rectangle per sheet, from A1 through the last cell containing a formula/value. It has no per-sheet schema/ownership validation, no target trailing-region reconciliation, and no verification of target protections or shapes/FormControls/OnAction. The rectangle can span both owned and unrelated cells on mixed-purpose sheets such as THERAPIST_DAILY and MASTER_SCHEDULE. The copy is not a sheet-specific write contract.
2. The five current names are DAILY_REPLACEMENT_FACTS, DAILY_CHANGE_LEDGER, THERAPIST_DAILY, MASTER_SCHEDULE, DAILY_STATISTICS. Source-backed boundaries: replacement facts exact A:J with immutable row-1 headers and only J/Status changed; ledger exact A:L or legacy A:S with the just-added explicit mapping; modern therapist panel A:G, legacy panel A:H anchored through legacy R1; MASTER_SCHEDULE has exact supported 11/13-column schemas; DAILY_STATISTICS is a generated A:C report and its clear helper verifies the report title before clearing A:C.
3. `_RestoreOutputBackend._apply_master_projection` currently catches and ignores exceptions from two `PasteSpecial(Paste=-4122)` template-formatting operations, then proceeds to clear/rewrite cells. A format-copy failure can therefore be silently downgraded to success; this needs a fail-closed decision and focused regression before any real use.
4. `_validate_ledger_schema` catches any exception resolving the optional ledger worksheet and treats it as absence; `_mark_ledger_rows` likewise silently returns if the sheet cannot be resolved. This is compatible with a standalone preview source that legitimately has no ledger, but the in-session commit requires the ledger among the five sheets. The CLI has both standalone and `--response` bridge use, so any tightening must distinguish these call modes rather than globally breaking the standalone contract.
5. The in-session transaction saves the live workbook before running the backend, then `SaveCopyAs` creates a rollback copy, copies preview ranges back, and saves. If the commit path errors, it copies the rollback ranges back and saves, but explicitly does not independently reopen/verify that rollback. It retains the rollback snapshot on failure. This is not yet a proven transaction/rollback acceptance.

Efficient next work (no repeated XML/GUID or broad test suites): first add small source-contract tests for the five sheet names, range-copy behavior and fail-closed MASTER formatting; then implement a declarative, sheet-specific preflight/owned-range plan only where writer evidence establishes exact boundaries. For THERAPIST_DAILY, the panel anchor/extent and shape controls must be established on a fresh fictional native workbook; this is a good place for operator visual confirmation if faster than building a detector. For MASTER_SCHEDULE, rely on existing exact 11/13-column schema and formula-template checks, then add a narrow native fixture proving toolbar/header/out-of-schema sentinels survive. Do not blanket-clear or copy entire worksheets. Keep real Restore/Apply disabled.

D01.1 remains IN_PROGRESS / NOT PASSED; acceptance remains 8/72; privacy and operational acceptance NO. The dual-schema CI result and pending native ledger dispatch proof remain as recorded above.


### Follow-on change — MASTER formatting fail-closed (2026-12-13)

During the same read-only D01.1 review, `_RestoreOutputBackend._apply_master_projection` was found to suppress exceptions from two `PasteSpecial(Paste=-4122)` template-formatting operations and continue clearing/rebuilding the MASTER projection. This could let a staged Restore continue after a required format-copy failure. Removed those two silent exception handlers so a formatting failure now aborts the staged write path; added a focused source-contract test. Commit `9f6751e821daa4c16f45a9f81cc3d013295855c1` (implementation) and `9292afb516a5069ba62d90556ca656a4f6c5bda7` (test). CI run `49093399752`: Ubuntu regression 3,674 passed / 1 skipped / 26 warnings; both synthetic safety jobs SUCCESS; Windows regression still running at checkpoint. This is a fail-closed source change only, not native Excel formatting acceptance. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.


### 2026-12-15 — Ownership inventory corrected to reflect completed 2026-12-14 synthetic native gate

The source-level `daily_restore_sheet_ownership.py` inventory still
claimed `BLOCKED_PENDING_NATIVE_FIVE_ADAPTER_ACCEPTANCE` after the
operator had already completed the synthetic five-adapter success and all
five injected-failure rollback/reopen cases GREEN on 2026-12-14.
Corrected **the stale status explanation only**: the inventory now
says `BLOCKED_PENDING_PRIVATE_INTEGRATION_AND_OPERATIONAL_ACCEPTANCE`.
Every one of the five sheet records explicitly notes the 2026-12-14
synthetic acceptance and that full private workbook/operational acceptance
is still pending. Added source-contract tests that require the date,
GREEN scoped evidence, and that `restore_sheet_write_authorized` stays
False for every sheet. Changes: `51c2c457`, `6c64ee0e`.

No adapter write methods, Restore VBA, coordinator, workbook, UserForms,
or production gate changed. Nothing was re-run in Excel. The isolated
five-adapter native test MUST NOT be repeated solely because the inventory
label changed; its synthetic acceptance remains valid. D01.1, the final
private demo and application journal are still NOT PASSED; acceptance 8/72,
privacy NO, operational NO. New CI result for the status/test edit is
separate and not yet established at this checkpoint.
