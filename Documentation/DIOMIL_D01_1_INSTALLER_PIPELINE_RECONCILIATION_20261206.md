# D01.1 — Installer pipeline reconciliation
Date: 2026-12-06
Branch: `work/afternoon-medical-scope-20261115`
Read-only source review. No Excel opened, no VBA run, no workbook changed.

## Confirmed two distinct installation paths

### A. Canonical registration-menu preview path: modern 12-column schema
`Tests/test_daily_change_ledger_in_place_vba.py::test_canonical_build_installs_ledger_after_operator_patch` inspects `Python/tools/build_registration_menu_preview.py` and asserts it calls `install_daily_change_ledger(vbproject, workbook)` after the operator visibility patch.
That installer comes from `rehab_excel.daily_change_ledger_in_place_vba` and provisions exact A:L headers (J=Status, K=RestoredAt, L=DisplayRow). Existing incompatible headers fail closed; existing data is not cleared by the provisioning helper.

### B. Daily restore bridge preview path: legacy 19-column schema
`Python/tools/build_daily_restore_bridge_preview.py` imports `VBA_CODE` from `rehab_excel.daily_change_ledger_vba`, calls `build_in_session_ledger_vba(VBA_CODE)`, synchronizes facts into the 19-column ledger, and replaces `modDailyChangeLedger`. Its tests assert the path. This path uses L=Status, Q=RestoredAt, S=DisplayRow.

## Interpretation
The apparent conflict is explained by **two separate build/install pipelines**, not one installer that unpredictably chooses columns. The canonical registration-menu preview pipeline installs modern A:L; the dedicated restore-bridge preview pipeline installs legacy A:S. A patch/recovery utility (`patch_native_restore_recovery.py`) operates on the already embedded module named `modDailyChangeLedger`; module name alone does not establish schema.

The batch restore backend `restore_daily_replacement_facts.py::_mark_ledger_rows` writes L/Q, which aligns with legacy A:S but would collide with modern A:L (L is DisplayRow). Thus it is unsafe to call that backend against a modern ledger without schema preflight.

## Tests already present; do not duplicate
- Modern installer exact-header and fail-closed provisioning tests: `Tests/test_daily_change_ledger_in_place_vba.py`.
- Canonical registration-menu installer wiring test: same file.
- Legacy bridge installation/synchronization tests: `Tests/test_daily_restore_bridge_preview.py`.
- Existing restore-backend tests currently assert the L/Q writer, but do not assert schema rejection for modern A:L.

## Remaining D01.1 acceptance work
1. Establish which build pipeline produces the **current final demo workbook**; no evidence in this source review proves the actual embedded module/header row in that artifact.
2. Add schema-aware preflight to the batch restore backend. Require exact legacy A:S before L/Q writes, or implement an explicitly tested A:L mapping. Unknown/mixed headers must fail before any mutation.
3. Add focused regression cases for legacy accepted, modern rejected without mutation, malformed schema rejected, duplicate ChangeID rejected; assert unrelated DisplayRow and audit fields unchanged.
4. Verify a fresh disposable build in native Excel with macros disabled for inspection, then Save/Close/Reopen readback on a separate synthetic operational test. Do not use real patient workbooks.

**Status: D01.1 IN_PROGRESS / NOT PASSED.** Installer variants are now explained and existing tests mapped. Final demo identity and backend schema guard remain unresolved.

## Native DAILY_REPLACEMENT_FACTS worker proof — 2026-12-06

Operator-PC native Excel COM run `DIOMIL_REPLACEMENT_FACTS_FINAL_NATIVE_20261206_202049_034`, exit 0. Exact A:J headers; only selected J/Status changed; production VeryHidden behavior verified after worker and after Save/Close/Read-only-Reopen; malformed schema, duplicate ID and missing ID rejected. No existing workbook opened, macros disabled, full Restore/Apply not invoked.

The earlier COM exception was caused by the synthetic fixture having only one visible worksheet. The production worker correctly sets the facts sheet VeryHidden; the fixture was corrected by adding a separate visible companion sheet. Production worker code was not changed. Exact CI: commit `cd04740facb8ffd0adb23f7fa49430c060ca9eb0`, Actions [47684233856](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47684233856), 4/4 SUCCESS.

**Scope limit:** this is native proof for the isolated replacement-facts status worker only. It does not resolve actual final-demo build/install path or embedded ledger identity, and does not prove five-sheet copy/rollback. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.

## 2026-12-06 — Private demo seed inherits the supplied intake shell ledger (source-only)

Read-only source trace confirms `prepare_real_data_practice_demo.py::run_private_trial` passes its explicit `--shell` as `intake` to `seed_trial_demo_workbook`. The seed copies that shell into a new private staging XLSM, writes the approved patient/planner projection, refreshes the existing MASTER display/style/navigation/census, verifies and publishes. It does **not** install either ledger variant, replace `modDailyChangeLedger`, or migrate DAILY_CHANGE_LEDGER.

`assert_clean_native_demo_shell` checks that existing DAILY_CHANGE_LEDGER rows are empty, but currently does not validate the ledger's exact header signature or embedded VBA source. Thus the final private demo inherits ledger schema/module identity from the exact supplied shell.

Separately, `build_unified_preview.py` invokes `build_registration_menu_preview.py`, which installs modern A:L; `build_daily_restore_bridge_preview.py` is a distinct legacy A:S bridge-preview path. Neither proves which shell is supplied to the private real-data seed.

**Next:** identify the approved empty intake shell and provenance, then read-only inspect a fresh disposable copy's DAILY_CHANGE_LEDGER headers and embedded `modDailyChangeLedger` source with macros disabled. Add a fail-closed schema/module identity preflight before any build/Restore or reject unknown signatures. No migration or operational Restore/Apply. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.
