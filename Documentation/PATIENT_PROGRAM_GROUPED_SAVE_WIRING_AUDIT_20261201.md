# DIOMIL — Grouped Patient Program Save wiring audit
Date: 2026-12-01
Repository: `diomil73/EKA-REHAB-TIMETABLE`
Branch: `work/afternoon-medical-scope-20261115`
Reviewed documentation HEAD: `c595b15a1643bb9996b937c34fadbe04e8431f45`
Executable code/test HEAD: `482f50c3a0036d79b2df600d4371b7ae56e2792b`
Exact executable CI: [46701601448](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/46701601448), 4/4 SUCCESS
Review type: read-only source audit. No VBA, Python source, tests, workbook, patient data or save wiring changed.

## Finding: Grouped Save is intentionally not connected

The current source has two separate paths:

1. **UserForm validation path**
   - `ExpandPatientProgramGroups` calls the Python bridge with `expand-editor-vba`.
   - `cmdValidateGroups_Click` builds the SLOT/CLEAR request, calls that bridge, counts the response rows and displays: validation completed, **no Excel save occurred**.
   - This is a read-only expansion/validation path. It does not persist weekly rows.

2. **Current Save button path**
   - `UpdateDraftStatus` enables `cmdSaveProgram` only when `DraftIsComplete()` is true **and** `HasMultipleCurrentGroups()` is false.
   - `cmdSaveProgram_Click` calls `SavePatientProgramAtomic`.
   - `SavePatientProgramAtomic` explicitly rejects `HasMultipleCurrentGroups()` with the message that the old one-time/day save must not collapse multiple weekly entries and that the new transaction is not yet activated.
   - The old atomic save writes the included one-row values to `PATIENT_PLANNER` and saves once. It does not replace the grouped partitions in `PROGRAM_WEEKLY_SLOTS`.

3. **Native grouped transaction path**
   - `PatientProgramTransaction` exposes `Public Sub PersistGroupedPatientProgram(patientId, response)`.
   - It parses SLOT/CLEAR, validates headers and source cells, validates existing weekly rows, validates the candidate patient's final schedule against unaffected weekly and legacy PATIENT_PLANNER treatments, snapshots PATIENT_PLANNER / PROGRAM_WEEKLY_SLOTS / MASTER_SCHEDULE, writes the replacement, refreshes MASTER, verifies readbacks and calls `ThisWorkbook.Save` once.
   - The current UserForm source does **not** call `PersistGroupedPatientProgram`. The existing test `test_new_transaction_is_not_wired_and_grouped_save_remains_fail_closed` explicitly asserts that this is still the state.

Therefore: **Grouped Save is not merely untested; it is deliberately not wired and the UI disables multi-group Save.** Do not remove the guard or enable the button by changing only `UpdateDraftStatus`.

## What the existing native tests actually prove

The eight-output synthetic native transaction harness is a separate direct caller of `PersistGroupedPatientProgram`; it does not go through the UserForm. Its cases cover:
- one-group and multi-group transaction results;
- EFA repeated weekday at distinct times;
- mixed SLOT+CLEAR;
- rejection of CLEAR then SLOT for one treatment;
- candidate overlap against unaffected weekly partitions;
- candidate overlap against legacy-only PATIENT_PLANNER partitions;
- forced pre-Save failure, in-memory restoration of the three projections and unchanged disk readback after closing without saving.

The newly added evidence manifest records the eight resulting XLSM files, sizes, SHA-256 values, ZIP integrity and VBA project presence. It is generated only after the eight native cases succeed.

The existing native UserForm diagnostic is **not a real UserForm operation test**. Its own source contract says it installs the form/runtime on a disposable XLSM, saves/closes/reopens and reads back the VBA source and designer controls. It explicitly does not invoke the form or write patient data. Thus actual UserForm interaction remains a separate acceptance gate.

## What is not proved yet

- No actual UserForm button interaction, editing sequence or Save click has been accepted in native Excel.
- The native transaction's interval checks are intra-patient checks. `TxValidateSlotIntervals` compares entries only when PatientID and weekday match. It does not prevent two different patients from reserving the same therapist at overlapping times.
- The isolated Python interval helper is not connected to the bridge, UserForm or native transaction. Its caller must construct the effective all-patient schedule and apply the approved resource-role map.
- Robot's persisted provider field is required by weekly storage, but the automatic solver deliberately leaves Robot provider blank. Whether a manually persisted Robot provider reserves physiotherapist capacity remains unresolved.
- Optional Εργο / Λογο / Ψυχ names are not exclusive physiotherapist reservations.
- Historical approved shared-slot aggregates do not authorize a new recurring shared slot. A future recurring shared-slot exception needs exact source-bound authorization.
- CLEAR-only / all-program-empty is rejected. The business distinction between an active patient with no treatment, programme deactivation and patient deletion/archive remains unresolved.
- A failed `ThisWorkbook.Save` or process crash is not covered by the current in-memory rollback. The current native rollback case injects failure before Save. Do not describe this as crash-durable rollback.

## Safe sequence toward the demo

1. On PC, fast-forward only through the tracked-cleanliness and untracked-path-collision guarded procedure in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`. Preserve all local forensic files.
2. With Excel closed, run the eight-output synthetic native transaction harness once, using a fresh **non-existing** output directory. Review all eight XLSM files and the generated `DIOMIL_SYNTH_GROUPED_EVIDENCE.json`. Do not repeat the two already-GREEN native module install/readback gates or the completed Python regression.
3. Separately perform a disposable-workbook native UserForm interaction test. The installer/readback diagnostic is not a substitute.
4. Before connecting Grouped Save, settle the Robot resource-reservation rule, exact recurring shared-slot authorization and all-program-empty policy. Then build the effective all-patient schedule from `read_base_schedule()`, apply treatment/provider-role filtering, and add positive/negative cross-patient tests.
5. Specify and implement durable preimage/recovery and Save-failure fault injection before making a crash-durability claim.
6. Only after these gates, connect the Save button to the grouped bridge + `PersistGroupedPatientProgram` path and verify the full UserForm-to-disk round trip on disposable synthetic data.

## Exact safety boundary

Until the above sequence is completed:
- keep `cmdSaveProgram` disabled for multi-group drafts;
- do not call `PersistGroupedPatientProgram` from the production UserForm;
- do not use patient-care data for the eight-output harness;
- do not claim operational acceptance or durable rollback;
- no Gate 2, Apply/Restore or production transaction is authorized.


## 4.298 — Existing shared-slot approval precedents and scope boundary

A read-only review of the original requirements found two existing exact-membership approval patterns. `trial_admission_gate.py` uses optional local-only `ΕΓΚΡΙΣΕΙΣ_ΚΟΙΝΩΝ_SLOTS` with `Therapist | Weekday | StartTime | PatientIDs | Decision`, requiring `APPROVED_SHARED` and an exact current patient-ID member set; stale, partial, duplicate or malformed approval blocks trial admission. `afternoon_shared_slot_gate.py` independently implements exact-member approval for afternoon ΦΘ only and rejects staggered overlapping intervals. Both are useful design precedents, but neither is connected to Patient Program Grouped Save.

Do not copy the trial-admission gate unchanged: its current shared-group builder groups every nonblank `therapist_name` and its approval key has no provider-role/treatment-class dimension. Patient Program's optional Εργο/Λογο/Ψυχ names are display metadata, not exclusive physiotherapist reservations. The afternoon gate is expressly afternoon-only. Neither approval artifact automatically authorizes a new morning recurring shared appointment.

The operational requirements distinguish **capacity** from **conflict**: a legitimately approved shared clock slot counts once toward distinct-timeslot capacity, but same-provider/day/time across patients remains a conflict unless exact current membership is explicitly approved. H10 historical aggregate exception counts are not permission for a future recurring slot. A Patient Program approval design must therefore bind provider/resource identity and role, weekday, exact start time, exact current PatientID member set, treatment/resource class and applicable duration, decision and provenance. The effective all-patient schedule must be assembled with weekly-over-legacy overlay before applying it. Robot's persisted provider meaning remains unresolved. Full source reconciliation: `Documentation/SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

No code/tests/VBA/workbook/patient data changed. Grouped Save remains disabled; no existing local-only approval sheet is assumed present or populated.
