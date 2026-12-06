# DIOMIL — Role authorization write-entrypoint inventory
Date: 2026-12-03
Branch: `work/afternoon-medical-scope-20261115`
Status: source-derived inventory; authorization not yet connected to VBA/Excel

## 1. Purpose and safety rule

A role gate only on a visible button is insufficient. Every public VBA macro, UserForm save/click event, Python/COM writer, and rollback/restore entry point that can persist data must be checked at its authoritative boundary.

This inventory complements:
- `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md` — sheet-level writers and protection implications.
- `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md` — role read surfaces and report/navigation macros.
- `Python/rehab_core/application_access_policy.py` — pure role/write-scope policy.
- `Python/rehab_core/patient_program_write_scope_map.py` — canonical treatment/column-to-scope mapping.

Unknown or not-yet-classified write paths are Superuser-only by default. This is a design disposition, not active enforcement.

## 2. Treatment-schedule write paths

### Patient program form and grouped schedule transaction

Source:
- `Python/rehab_excel/patient_program_form_vba.py`
- `Python/rehab_excel/patient_program_transaction_vba.py`
- `Python/rehab_excel/patient_program_master_render_vba.py`
- `Python/tools/patient_program_bridge.py`

Observed flow:
- `OpenPatientScheduling` opens the patient-program form.
- `cmdSaveProgram_Click` is the form's Save event.
- The currently wired legacy `SavePatientProgramAtomic` writes planner cells and refreshes the Master projection.
- The grouped transaction worker `PersistGroupedPatientProgram` and its multi-row `PROGRAM_WEEKLY_SLOTS` handling exist separately, but the form explicitly reports that the new transaction is not yet enabled/wired to Save.
- `RefreshMasterPatientProgram` is a projection writer; it must only be invoked after an authorized and committed source update.

Canonical treatment tokens and write scopes:
| Token | Scope | Master column |
|---|---|---:|
| ΦΘ | PHYSIOTHERAPY | D / 4 |
| Ρομποτικό | ROBOTICS | E / 5 |
| Πισίνα | POOL | F / 6 |
| Ανακλινόμενο | RECLINING | G / 7 |
| Εργο | OCCUPATIONAL_THERAPY | H / 8 |
| Λογο | SPEECH_THERAPY | I / 9 |
| ΕΦΑ | SPECIAL_PE | J / 10 |
| Ψυχ | PSYCHOLOGY | K / 11 |
| Απογευματινό πρόγραμμα | AFTERNOON_PROGRAM | L / 12; separate data path, not one of the eight grouped treatment tokens |

Required future authorization:
1. Filter the form's treatment list and all current-group/clear controls according to the verified role.
2. Reject unauthorized treatments even if a crafted or stale payload includes them.
3. Validate each treatment independently at the authoritative transaction worker before touching PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS, or the Master projection.
4. Ensure rollback only restores cells/rows that belonged to the authorized transaction.
5. Apply the same rule to the afternoon programme through its separate writer path.
6. Superuser remains unrestricted.

Do not simply allow Physiotherapists into the current shared form as it can contain every specialty. Do not enable grouped Save until its existing native transaction and role-scope checks are integrated and verified.

## 3. Daily operations, close, amendment, restore and replacement

Source modules and entry points:
- `daily_input_action_vba.py`: `ApplyDailyInputPreview`, `ApplyValidatedDailyInputPayload`.
- `close_day_action_vba.py`: `CloseOperationalDay`.
- `day_amendment_action_vba.py`: `StartClosedDayAmendment`.
- `daily_change_ledger_in_place_vba.py` / `daily_change_ledger_vba.py`: `PersistDailyChangePayload`, `RestoreDailyChangeRow`, `RestoreSelectedDailyChanges`, `RestoreAllDailyChanges`, `RestoreDailyChangeLedgerFromRollback`.
- `global_replacement_action_vba.py`: `ResolveDailyReplacementsInPlace`.
- `replacement_operator_vba.py`: `ConfirmReplacementOperatorChoice`, `PostponeReplacementOperatorTarget`, `UndoPreviousReplacementOperatorDecision`, `AutoResolveReplacementRemainder`.
- `double_booking_review_vba.py`: `ApplySelectedDoubleBooking`.

These paths can alter finalized daily input, therapist/patient projections, history, replacement facts, or restore prior data. Their current transaction gates and rollback contracts must remain intact. Role assignment is not yet confirmed for these administrative/day-finalization operations; keep them Superuser-only until the operator explicitly defines any specialty workflow. The manual replacement path now checks the same closed `DailyInputJournalApplyEnabled()` gate as automatic replacement. The gate remains False; persistent replacement remains disabled.

## 4. Patient, therapist, student registry and outpatient schedule

Source modules and entry points:
- `patient_registration_bridge_vba.py`: `RegisterPatientInWorkbook`; patient-registration form Save event.
- `patient_edit_form_vba.py`: `frmEditPatient.cmdSave_Click` invokes `UpdatePatientInWorkbook`. Its tracked source is `patient_registration_vertical_slice.py::_vertical_module_code()`, which injects a `Public Sub UpdatePatientInWorkbook` into `modPatientRegistrationBridge` (`patient_registration_bridge_vba.py::BRIDGE_MODULE_NAME`). `patient_registration_scheduling_slice.py::create_patient_registration_bridge_preview` delegates to this vertical installer before installing the edit form. The backend directly edits `PATIENTS` (name, status, MRN, ward, infectious marker and doctor; may create missing headers), refreshes `PATIENT_PLANNER` and Master projections, and calls `ThisWorkbook.Save`. Thus the source-ownership gap is resolved for the tracked installer, while exact embedded-version/source equivalence in the current demo workbook still requires read-only native verification. Authorization for this public macro must be enforced independently of the form's Save button; the reviewed code has no role gate.
- `therapist_registration_form_vba.py`: therapist-registration form Save event and authoritative registration worker.
- `student_registration_form_vba.py`: student-registration form Save event and authoritative registration worker.
- `outpatient_schedule_form_vba.py`: outpatient form Save event and authoritative commit worker.
- `outpatient_schedule_edit_vba.py`: `EditOutpatientSchedule`, `EditOutpatientScheduleByRow`.
- `outpatient_in_session_vba.py`: `SaveOutpatientScheduleInWorkbook`.
- `outpatient_schedule_manager_vba.py`: `ShowOutpatientScheduleManager` (navigation to the management surface).

These are registry/administrative or separate outpatient write paths, not one of the confirmed specialty treatment-column scopes. Keep Superuser-only pending explicit operator allocation. The existence of a specialty PIN does not automatically grant patient/therapist/student registration or outpatient scheduling rights.

## 5. Technical journals, report sheets and projections

- `daily_input_journal_vba.py`: `PersistPreparedDailyInputJournal` and journal probes are technical transaction internals, not end-user write permissions.
- `operator_visibility_patch_vba.py`, `therapist_workload_strip_vba.py`, report renderers, Master projection and daily renderer are controlled projection writers. They must be invoked only by an authorized transaction or report flow and must not be exposed as arbitrary end-user edit rights.
- `PATIENT_HISTORY_REPORT`, `THERAPIST_HISTORY_REPORT`, and `MANAGEMENT_SUMMARY` are report surfaces. Their public macros are individually mapped in `workbook_access_surfaces.py`; non-Superusers are denied statistics/management report access.
- `PATIENT_PROGRESS` for Administrator Observer remains an abstract entitlement until the actual sheet(s) and report lineage are identified.

## 5A. Source-verified dynamic-sheet and restore dependencies (2026-12-06)

This is a narrowed, read-only source reconciliation, not a complete workbook-native VBA inventory or runtime transaction acceptance.

- `Python/rehab_excel/global_replacement_action_vba.py` has the public `ResolveDailyReplacementsInPlace` path. Its private fact writer creates `DAILY_REPLACEMENT_FACTS` with `ThisWorkbook.Worksheets.Add` when absent, writes headers, unprotects the sheet, persists facts, and later re-protects it. The direct create/unprotect and rollback paths must be authorization-gated at their authoritative caller/worker boundary. The existing journal gate remains closed; do not activate replacements.
- `Python/rehab_excel/daily_restore_in_session_vba.py` performs a workbook `SaveCopyAs` backup, opens a preview workbook, validates five required sheets, copies their meaningful ranges, saves, and attempts restoration from the backup if that operation fails. `RestoreSheetNames()` explicitly lists `DAILY_REPLACEMENT_FACTS`, `DAILY_CHANGE_LEDGER`, `THERAPIST_DAILY`, `MASTER_SCHEDULE`, and `DAILY_STATISTICS`. A missing listed sheet triggers an error in `ValidateRestoreSheetSet`. **Reconcile creation/absence of the dynamically created fact sheet with this required restore sheet set before enabling restore; this is a source-visible dependency, not a proven operational failure.**
- `Python/rehab_excel/patient_history_report_vba.py` adds `PATIENT_HISTORY_REPORT` when absent during Python/COM report preparation and applies report protection. `Python/rehab_excel/therapist_history_report_vba.py` adds `THERAPIST_HISTORY_REPORT` when absent during Python/COM preparation and can add `MANAGEMENT_SUMMARY` from VBA when absent. Rendering these sheets is not permission to read their statistics; gate the report entry macros as well as sheet visibility. Their creation must not be mistaken for an end-user clinical write permission.
- `Python/rehab_excel/replacement_operator_vba.py::PersistValidatedOperatorReplacement` is a **second** `DAILY_REPLACEMENT_FACTS` sheet creator, distinct from automatic replacement. It checks `DailyInputJournalApplyEnabled()` before writing, creates and headers the sheet when absent, and sets `xlSheetVeryHidden`, protects it and calls `ThisWorkbook.Save` after a successful fact write. Keep both creator/rollback routes in the same inventory and enforce future authorization at each authoritative entry point; this is static source evidence only.
- `Python/rehab_excel/daily_change_ledger_in_place_vba.py::ensure_daily_change_ledger_sheet` creates `DAILY_CHANGE_LEDGER` from the installer when absent. Existing veryHidden ledgers with compatible headers are deliberately left untouched; read-only workbooks and incompatible ledgers are rejected. The owning installer, not this helper, manages Save/rollback.
- `Python/rehab_excel/daily_statistics_writer.py::write_daily_statistics` opens a workbook writable through Excel COM, creates `DAILY_STATISTICS` if absent, or clears an existing sheet before rewriting the statistics. This is a separate Python/COM write boundary requiring a trusted caller and a disposable native acceptance gate.
- `Python/rehab_excel/daily_change_ledger_in_place_vba.py` separately exposes `RestoreDailyChangeRow`, `RestoreSelectedDailyChanges`, `RestoreAllDailyChanges`, and a private restore payload executor. Its UI and executor journal guards must remain in force; none of these entrypoints is approved for ordinary specialty use.

### Restore transaction scope and preflight finding (source review, 2026-12-06)

There are **two distinct in-session restore mechanisms** and their recovery evidence must not be conflated:

1. `daily_restore_in_session_vba.py::RunAuthoritativeRestore` invokes a separate Python restore-preview CLI, but calls `ThisWorkbook.Save` **before** building that preview. Later `ApplyAuthoritativeRestorePreview` creates a `SaveCopyAs` backup, opens a preview read-only, verifies the same five sheet names in both preview and target, copies only each source sheet's `MeaningfulRestoreRange`, and saves. On an exception it attempts to copy the saved backup's meaningful ranges back and save again. The error deliberately reports **unverified recovery**, and keeps the backup after failure. The early Save occurs *before* preview validation and is a persistence side effect that authorization must cover.
2. `daily_change_ledger_in_place_vba.py::ApplyDailyChangeRestorePayload` has its **own** journal-gated restore executor and separate `SaveCopyAs` rollback; it clears `DAILY_INPUT` source ranges, calls `ApplyValidatedDailyInputPayload` for patches, marks ledger rows restored and saves. It does not use `RestoreSheetNames()` and must not be described as having the same five-sheet copy-back semantics.

Concrete compatibility question: `DAILY_REPLACEMENT_FACTS` is created lazily by replacement writers, whereas `ValidateRestoreSheetSet` rejects a workbook lacking this sheet, even when other required sheets exist. Thus the five-sheet authoritative restore path may be unavailable on a workbook that has never created replacement facts. This is a **static precondition mismatch**, not a demonstrated production failure; inspect the actual disposable workbook sheet set and restore-preview contract before changing code.

Further durability questions: `SyncRestoreSheetSet` copies the source's nonempty/formula extent but does not explicitly clear extra populated cells outside that source extent in the destination; this may leave stale trailing cells in a target/rollback scenario. In-session copy and successful `Save` alone do not prove crash durability or byte-exact restoration. Review these cases with targeted synthetic source/native acceptance before enabling either restore path. Do not retry prior GREEN tests just to reproduce history.

Focused source characterization assertions for the current restore preflight, copy-back extent and pre-preview Save were added in `Tests/test_daily_restore_in_session_vba.py` at commit `8672f19b50311278cb33b44c70c01dab3406064c`. They preserve the known limitations as observable contracts, not remediation or positive native acceptance. Operator PC confirmed the targeted test file at synchronized code/test HEAD `9335b0ad90ed3a7582d032d14c288c82cc2b7891`: `12 passed in 3.58s`, `RESTORE_FOCUSED_EXIT_CODE=0` (2026-12-06). This is focused Python source-contract evidence only, not a native Excel restore or recovery acceptance. Exact-head full CI confirmation is not claimed; no workbook was opened or modified.

**Targeted fail-closed change, 2026-12-06:** `RunAuthoritativeRestore` now calls `ValidateRestoreSheetSet ThisWorkbook` before its initial `ThisWorkbook.Save` and before invoking the Python preview worker (code commit `1f2476cb68d4e35840128bb13d4e8cf888be8d54`; focused source test commit `66441bf769be35a817ce3cbbbdd2bf3ce840e120`). If the target workbook lacks any required restore sheet, the existing error path is taken before persistent side effects. This does **not** solve the lazily absent `DAILY_REPLACEMENT_FACTS` compatibility issue; it makes the failure earlier and safer. It also does not correct target trailing-cell clearing or prove crash-durable rollback. Operator PC focused verification on 2026-12-06: `13 passed in 3.18s`, `RESTORE_PREFLIGHT_TEST_EXIT_CODE=0` after synchronization to code/test branch containing commits `1f2476c` and `66441bf`. This validates the source-contract regression only. CI validation of the new code/test commits is not independently claimed here. Restore stays disabled.

### Missing replacement facts: backend contract reconciled (source review, 2026-12-06)

Cross-check of `Python/rehab_excel/daily_replacement_facts.py::read_daily_replacement_fact_rows` with `Python/tools/restore_daily_replacement_facts.py` narrows the earlier compatibility concern. The reader explicitly returns an empty tuple if `DAILY_REPLACEMENT_FACTS` does not exist (backward-compatible read). The authoritative restore request requires either an explicit replacement ID or at least one ACTIVE fact for `--all-active`; then `validate_batch_restore_request` checks IDs before the preview backend. The preview writer's `_mark_replacement_fact_rows` expects the existing facts worksheet, matching headers and ACTIVE selected rows. Therefore a missing facts sheet means **there are no persisted replacement facts in that workbook to restore** under this model. Automatically creating an empty facts sheet in the Restore path would not produce a valid restore target and should not be used as a workaround.

The in-session VBA `ValidateRestoreSheetSet` rejects the missing sheet before its initial Save after the recent preflight change. This is consistent with refusing an impossible facts restore, though user-facing error classification and whether a different worksheet set is ever appropriate need separate review. **Do not call the missing-facts precondition a confirmed defect, nor claim end-to-end native verification.** The other four restore sheets, including dynamically provisioned `DAILY_STATISTICS` and `DAILY_CHANGE_LEDGER`, retain their own provisioning and lifecycle review requirements.

### Trailing-cell rollback reconciliation and next acceptance gate (2026-12-06)

Current native VBA source: `daily_restore_in_session_vba.py::SyncRestoreSheetSet` copies only the rectangular range from A1 through the source workbook's last value/formula cell, for all five restore sheets; it does not clear a larger target extent. This helper is called on both successful preview apply and recovery copy-back, so a target with extra pre-existing populated cells can retain stale content outside the copied rectangle. This is a **source-level risk**, not a proven native failure or data corruption incident.

The *different* daily-change rollback helper, `daily_change_ledger_in_place_vba.py::RestoreOneSheetFromRollback`, clears the entire target sheet before copying the snapshot's `UsedRange`. These approaches are not equivalent, and copying that `Cells.Clear` pattern into the five-sheet path without checking protection, formulas, merged cells, shapes/buttons and sheet-specific display obligations could break the demo. In particular `SyncRestoreSheetSet` does not explicitly unprotect sheets, while technical/history/report protections vary.

**Next safe gate:** a newly created, disposable, fictional workbook-only Excel test of the five-sheet copy helper in both forward and rollback directions, with a deliberate extra target cell beyond the source meaningful extent; preserve before/after cell values, formulas, protected-state and shape/format metadata, including negative cases. Do not touch frozen workbooks, enable Restore, or modify the production helper based solely on static source inspection. If a fix is required, design bounded clearing with evidence that it preserves protected/report/toolbar surfaces and that rollback can still recover on a partially applied write.

**Disposable native copy probe prepared (2026-12-06):** `Python/tools/diagnose_restore_trailing_cell_copy_native.py` creates two **brand-new fictional XLSX** workbooks in a fresh output directory, populates the five named sheets and copies source A1:A2 over targets whose A20 contains a synthetic trailing sentinel. It uses actual Excel COM `Range.Copy` to reproduce the **copy primitive** only, without invoking any VBA or Restore. The result states `NATIVE_EXCEL_RANGE_COPY_ONLY_NO_VBA_RESTORE`, and the test module `Tests/test_diagnose_restore_trailing_cell_copy_native.py` asserts disposable path and no-existing-workbook safety. Code commit `c2b9faf94950ed5e51dc0864a334bbe8040cc356`; tests commit `546c26fdefacbeef0da81153534346de64816bf7`. Operator Windows Excel COM probe completed on 2026-12-06 using a newly created fictional-only directory `Excel/previews/DIOMIL_RESTORE_COPY_SYNTH_20261206_110842_719`: `NATIVE_RESTORE_TRAILING_CELL_RISK=REPRODUCED`, `NATIVE_COPY_EXIT_CODE=0`, `EXISTING_WORKBOOKS_OPENED=NO`, `RESTORE_OR_APPLY_INVOKED=NO`, `NATIVE_VBA_TRANSACTION_ACCEPTANCE=NO`. This is direct native Excel evidence of the trailing-cell copy primitive's limitation, **not** a full restore/rollback acceptance or production incident. The operator did not include the focused pytest output in this report; do not infer a test count. A reproduced trailing sentinel will validate native `Range.Copy` semantics, **not** the complete VBA helper, forms, protection, rollback or crash recovery.

**Bounded-clear candidate experiment prepared (2026-12-06):** `Python/tools/diagnose_restore_bounded_clear_native.py` creates two **new fictional** XLSX books in a fresh directory, puts synthetic trailing content/formatting and a fictional shape on each of the five sheets, runs a **candidate** bounded `Range.ClearContents` followed by source `Range.Copy`, and verifies the trailing value clears while the copied formula, number format, fill and shape remain. It does **not** invoke the tracked VBA `SyncRestoreSheetSet` or any Restore/Apply operation. The bounds A1:A20 are **fixed fictional test bounds**, not a production algorithm. Dedicated source safety checks: `Tests/test_diagnose_restore_bounded_clear_native.py`. Prepared in commits `e96aac5216d8033a859ad84e6565be9ff72083f7` and `2a8abffe5d6756dcb5d091e3bafcbe186a33560e`; execution on operator PC is pending. **A passing experiment would not justify immediate production ClearContents**, since dynamic bounds, sheet protection, merged cells, formulas outside the intended surface and failure/rollback scenarios remain unresolved.

**First bounded-clear operator result and probe correction (2026-12-06):** Windows Excel COM reported `BOUNDED_CLEAR_SYNTHETIC_RESULT=RED`, `BOUNDED_CLEAR_EXIT_CODE=2` on new fictional output `Excel/previews/DIOMIL_BOUNDED_CLEAR_SYNTH_20261206_111101_360`. The JSON confirmed **all five sheets** passed `trailing_empty`, `source_formula`, `source_title`, `color_retained`, `shape_retained`; only `format_retained` was false for all five. This is **not** evidence that formatting was erased: the original probe compared Excel's returned `NumberFormat` with the hard-coded string `"0.00"`. The isolated probe now snapshots the actual `NumberFormat` before `ClearContents` and compares it with the post-copy return, recording both in `format_details` (diagnostic commit `bd0ed8075929b34b09084b38183274ca317eced8`; source guard test commit `0c27bb0009f09041a03e76463b97b6ba96d50557`). A new fictional run of the corrected probe is pending; **no native success claim** and no production Restore change. Do not reopen or overwrite the previous fictional diagnostic output.

**Corrected bounded-clear native experiment GREEN (operator Windows, 2026-12-06):** the operator reported `BOUNDED_CLEAR_SYNTHETIC_RESULT=GREEN`, `BOUNDED_CLEAR_RECHECK_EXIT_CODE=0`, `EXISTING_WORKBOOKS_OPENED=NO`, `RESTORE_OR_APPLY_INVOKED=NO`, `VBA_RESTORE_ACCEPTANCE=NO`. In the synthetic JSON all five sheets passed `trailing_empty`, `source_formula`, `source_title`, `format_retained`, `color_retained`, `shape_retained`. The actual `NumberFormat` returned was `#.000` both before and after for all five. This explains why the earlier strict literal comparison to `"0.00"` returned false; the fixed baseline comparison passed. **Evidence scope:** native Excel COM candidate with fixed A1:A20 fictional bounds, not protected-sheet acceptance, dynamically computed production bounds, VBA transaction/rollback or crash durability. Do not alter Restore based on this result alone. The operator supplied native execution output, not pytest output for this run, so no focused test count is claimed.

**Protected-sheet fictional negative/positive probe prepared (2026-12-06):** `Python/tools/diagnose_restore_protected_copy_native.py` creates two **new** synthetic XLSX workbooks (five named sheets), protects target sheets with default locked cells, verifies `ClearContents` is refused and preserves the original sentinel, then explicitly unprotects **only the fictional sheets**, performs bounded `ClearContents` and source `Copy`, and re-protects. The JSON checks stale-value removal, formula, title, number format, color, shape and restored `ProtectContents`, plus negative-path denial. No existing workbook is opened, no VBA is imported or called, and it does not touch production code. Source-safety tests in `Tests/test_diagnose_restore_protected_copy_native.py`. Created in commits `d683a933c06424fb1f15e4745d4bf233ac0dd2f2` and `a2b485cc0c841b3fd117713fc225b4b8d57f7ffc`; **native execution is pending**. Any GREEN would show only primitive behavior with default fictional protection and fixed bounds, **not** justify unprotect/reprotect changes in actual protected sheets or authorize Restore. Existing permissions/role gates remain unimplemented; Restore stays disabled.

**Protected-sheet fictional Excel GREEN (operator Windows, 2026-12-06):** the operator reported `4 passed in 1.32s` for `Tests/test_diagnose_restore_protected_copy_native.py`, followed by `PROTECTED_COPY_SYNTHETIC_RESULT=GREEN`, `PROTECTED_COPY_EXIT_CODE=0`, `EXISTING_WORKBOOKS_OPENED=NO`, `RESTORE_OR_APPLY_INVOKED=NO`, `VBA_RESTORE_ACCEPTANCE=NO`. The output JSON showed all **five** fictional named sheets passed `protected_clear_rejected`, `unchanged_after_reject`, `trailing_empty`, `formula_preserved`, `title_copied`, `number_format_preserved`, `color_preserved`, `shape_preserved` and `protection_restored`. The experiment establishes the synthetic COM primitive under default sheet protection only. It does **not** establish authorization, production protection option equivalence, bounded dynamic ranges, merged-cell safety, shape event wiring, full VBA restore or durable rollback. No production VBA or workbook was modified. Do not rerun these GREEN tests unless the pertinent source changes.

**Dynamic range planning, code-only candidate (2026-12-06):** the source-derived `MeaningfulRestoreRange` uses each sheet's last row/column containing values or formulas (A1-anchored extent). To avoid a blind `Cells.Clear`, `Python/rehab_core/restore_trailing_range_geometry.py` now models a candidate **nonmutating** difference of source A1 extent from target A1 extent with at most two nonoverlapping rectangles (bottom band and right band). `Tests/test_restore_trailing_range_geometry.py` tests no-overlap, source-cell exclusion, invalid Excel bounds and rectangular coverage. Commits `e83c0fddefac47e15a8e9e5af9b1b99825f2fb8a` and `a77cf1e8eb0c0924502207e4b0209baf7fe48c77`. This helper is **not wired to Restore**, does not open a workbook and does not decide which target cells are authorized for clearing. It must not be used for production without worksheet-specific ownership boundaries and treatment of merged cells, protected formulas, preserved panels/controls, failure recovery, and a disposable native acceptance gate. Operator PC confirmed the targeted pure Python geometry tests: `13 passed in 1.48s`, `GEOMETRY_TEST_EXIT_CODE=0` (2026-12-06). This proves the candidate's pure rectangular arithmetic under its tests only; it does not certify worksheet ownership, protected Excel operations or actual Restore behavior.

Further work: reconcile the actual embedded workbook components, all other sheet creators, every Python/COM writer and direct macro callable route, plus the full recovery/transaction guarantees. No frozen XLSM was opened or modified for this source-only review.

## 6. Implementation order

1. Finish source inventory and map all public/default-public VBA procedures and workbook-only modules.
2. Add service-authenticated role/session context to the application entry point. Never trust a role string supplied by the UI.
3. Add a shared authorization helper to every persistence boundary, with fail-closed behavior if the service is absent, session expired, role unknown, or scope unrecognized.
4. Refactor patient-program form to edit only authorized treatment scopes; validate again in the grouped transaction worker and all legacy write paths.
5. Gate every public report macro, registry manager, daily operation, restore, replacement, outpatient, and registration macro directly, not just its buttons.
6. Reconcile all gates with the existing rollback, report rendering, dynamic-sheet creation and protection lifecycle.
7. Only then implement cell protection as defense in depth, based on the 2026-11-04 write-path map and the operator's original cell-lock instructions.
8. Test direct macro calls, UserForm events, crafted payloads, stale sessions, service unavailable, rollback, and unauthorized sheet activation on fresh disposable workbooks.

## 7. Non-claims

- This inventory does not implement authentication or active role enforcement.
- It does not activate Grouped Save, daily Apply, day close, amendment, restore, replacement, outpatient, or registration workflows.
- It does not alter workbook files, VBA inside Excel, patient data or production schedules.
- It does not replace the historical 23-sheet audit or the need to inspect workbook-embedded VBA modules.
