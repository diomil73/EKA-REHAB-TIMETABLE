# D01.1 — DAILY_CHANGE_LEDGER installed-path finding
Date: 2026-12-06
Branch: `work/afternoon-medical-scope-20261115`
Inspection is read-only source analysis. No workbook opened, no VBA executed, no patient data changed.

## Finding: the bridge-preview build path selects the 19-column legacy schema
Tracked source `Python/tools/build_daily_restore_bridge_preview.py`:
- Imports `LEDGER_SHEET`, `MODULE_NAME`, and `VBA_CODE` from `rehab_excel.daily_change_ledger_vba` (the legacy 19-column implementation).
- Calls `build_in_session_ledger_vba(VBA_CODE)`.
- Synchronizes authoritative facts with `_sync_ledger_from_authoritative_facts(workbook, fact_rows)`.
- Replaces `modDailyChangeLedger` with that transformed legacy VBA module, then saves and refreshes the ledger view.
- Its companion test `Tests/test_daily_restore_bridge_preview.py` explicitly asserts this import/flow and that authoritative fact fields are synchronized at column 12.

The legacy installer schema is A:S (19 columns): L/12 Status, Q/17 RestoredAt, S/19 DisplayRow. The authoritative batch Restore backend `Python/tools/restore_daily_replacement_facts.py::_mark_ledger_rows` writes L/12 and Q/17. Therefore those positions are internally aligned for this legacy bridge path.

## Important scope limit
This is proof of what the **bridge-preview builder** installs, not proof of what is embedded in any existing demo workbook or what all deployment paths use. The separate `daily_change_ledger_in_place_vba.py` defines a 12-column A:L schema (J/10 Status, K/11 RestoredAt, L/12 DisplayRow), and its installer rejects an existing sheet with incompatible headers. Its VBA writer also updates J/K. The two schemas remain incompatible and must not be mixed.

## Remaining blockers before D01.1 can pass
1. Establish whether the final demo workbook is produced through `build_daily_restore_bridge_preview.py` and capture the exact installed VBA module/header row from a fresh disposable build.
2. Enumerate and classify every installer/deployment entrypoint for both variants. The current evidence does not establish a single universal installer.
3. Add explicit schema preflight to the batch Restore backend before any L/Q writes. It must accept only the intended exact schema (or safely reject all others); it must not silently corrupt modern A:L by overwriting DisplayRow.
4. Add synthetic tests: legacy A:S accepted with L/Q updated; modern A:L rejected before mutation; unknown/mixed headers rejected; source and unrelated cells unchanged.
5. Native Excel disposable Save/Close/Reopen readback after synthetic tests. No real operational workbook or patient data.

## Status
D01.1 remains **IN_PROGRESS / NOT PASSED**. The bridge-preview path is now identified as legacy A:S, but deployed workbook identity, universal entrypoint inventory, and schema-safe rejection tests remain open. No source code was modified.
