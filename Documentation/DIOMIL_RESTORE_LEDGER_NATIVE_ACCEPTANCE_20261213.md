# DIOMIL — Native Restore ledger dispatch acceptance
Date: 2026-12-13

## Verified operator result

The operator ran `Python/tools/diagnose_daily_restore_ledger_schema_native.py` in native Windows Excel COM against three fresh fictional XLSX fixtures.

Exact output:
```
DAILY_RESTORE_LEDGER_SCHEMA_NATIVE=GREEN
LEGACY_A_S_ACCEPTED_AND_MAPPED=YES
MODERN_A_L_ACCEPTED_AND_MAPPED=YES
MALFORMED_SCHEMA_REJECTED=YES
OWNED_COLUMNS_ONLY=YES
SAVE_CLOSE_READONLY_REOPEN=YES
EXISTING_WORKBOOKS_OPENED=NO
MACROS_ENABLED=NO
RESTORE_OR_APPLY_INVOKED=NO
NATIVE_EXIT_CODE=0
```

Output directory:
`Excel/previews/DIOMIL_LEDGER_SCHEMA_DISPATCH_NATIVE_20261213_115226`

This closes the native proof for the Python Restore backend's dual-schema ledger dispatch and mapped Status/RestoredAt row writer only. It does NOT prove the embedded VBA module's schema compatibility, whole-sheet ownership, five-sheet synchronization, rollback verification, or operational Restore acceptance.

## D01.1 status

- Acceptance remains 8/72.
- D01.1 remains IN_PROGRESS / NOT PASSED.
- Privacy acceptance: NO.
- Operational acceptance: NO.
- No existing workbook was opened; no macros, Restore, Apply, or clinical writes were invoked.
- Do not repeat the dual-schema native diagnostic, older legacy-only diagnostic, XML/UID/ECMA scans, four-group UID review, V5 navigation audit, or OLE no-edit control absent a new technical cause.

## Next engineering gate: replace the broad five-sheet rectangle copy with sheet-specific ownership

The current in-session VBA `SyncRestoreSheetSet` copies an A1-anchored bounding rectangle for each sheet. It has no sheet-specific schema/owned-range validation, no target trailing-region reconciliation, and no verification of target protection, shapes, FormControls, or OnAction. This is not an acceptable write contract.

Source-backed boundaries currently established:
1. `DAILY_REPLACEMENT_FACTS`: exact A:J headers; immutable row-1 schema; only J/Status is changed by Restore.
2. `DAILY_CHANGE_LEDGER`: exact modern A:L or legacy A:S dispatch. Modern Status/RestoredAt are J/K; legacy are L/Q; DisplayRow is L/S and must remain unchanged. The native pass above proves the Python backend mapping only, not VBA module parity.
3. `THERAPIST_DAILY`: patient-centric preview uses targeted cell patches, but the same sheet also contains a dynamically placed daily-change panel and FormControls/shapes. The exact native panel anchor/extent and control inventory still need a fresh fictional Excel fixture. Do not copy a rectangular whole-sheet bounding range.
4. `MASTER_SCHEDULE`: exact supported 11- and 13-column schemas, with formula-template ownership in the generated projection. A native fixture must prove toolbar/header/out-of-schema sentinels survive.
5. `DAILY_STATISTICS`: generated report owns A:C only and its clear helper verifies the report title before clearing.

Next work should be narrow and evidence-driven:
- Add source-contract tests that freeze the five named sheets and reject the current unqualified whole-sheet rectangle-copy contract.
- Build the next disposable native Excel COM fixture for sheet-specific ownership, prioritizing `MASTER_SCHEDULE` schema/formula/header sentinels and `THERAPIST_DAILY` panel/control boundaries.
- Keep real Restore/Apply disabled. Never blanket-clear or copy entire worksheets.
- Preserve the existing standalone-preview behavior while requiring the ledger for the in-session five-sheet commit path.
- Require independent Save/Close/ReadOnly-Reopen verification for any rollback acceptance; current in-session copy-back is not proof.

## Next PC execution

No immediate PC action is required from this checkpoint. The next PC action will be supplied only after the new focused native diagnostic and its synthetic tests are committed and CI-verified.