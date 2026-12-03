# DIOMIL — Role access to workbook surface map
Date: 2026-12-03
Branch: `work/afternoon-medical-scope-20261115`
Status: source-derived mapping in progress; no Excel workbook or production UI changed

## 1. Purpose

Connect the operator-approved logical role policy to the actual workbook navigation, sheets, forms, VBA entry points and persistence paths. This is not yet a complete sheet/cell authorization map. The prior worksheet-protection source map remains authoritative for known write paths and unresolved workbook-only modules:
- `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`
- `Documentation/BACKLOG_FINAL_WORKSHEET_PROTECTION_2026-11-03.md`

The frozen BF audit described there covered 23 sheets: 18 unprotected and 5 protected. It does not authorize applying blanket protection to the current workbook or identify all intended human-edit zones.

## 2. Confirmed logical role policy

See `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`.

- All seven startup categories can view/print the common Master.
- Superuser can view and edit everything, including therapist and patient statistics.
- Physiotherapists additionally need the therapy-replacement mechanism and Daily Therapist.
- Administrator Observer, authenticated through the special PIN in the Observer field, can view patient-progress sheets. It is read-only.
- Ordinary Observer enters without PIN and cannot edit.
- Write scopes remain: Physio = Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό; OT = Εργοθεραπεία; Speech = Λογοθεραπεία; Psychology = Ψυχολογία; Special PE = ΕΦΑ; Observer/Admin Observer = none.
- Read visibility for OT, Speech, Psychology and Special PE beyond Master remains unresolved and must not be inferred from write scopes.
- Everyone prints the common Master. This does not grant access to other sheets.

## 3. Source-confirmed navigation and surfaces

| Logical surface | Source-backed workbook/UI reference | Notes |
|---|---|---|
| Common Master | `MASTER_SCHEDULE`; landing screen; `GoToMaster` | Master toolbar's current buttons are Absences/Cancellations, Daily Therapist, Registry and Save & Exit. |
| Daily Therapist | `THERAPIST_DAILY`; `ToolbarTherapistDaily` | Explicitly requested additional read surface for Physiotherapists. It is an operational projection, not a free-form grid. |
| Daily absence/cancellation input | `DAILY_INPUT`; `ToolbarAbsences`; Apply & Continue | Current Apply macro checks `DailyInputJournalApplyEnabled()` before Save or payload preparation. The journal switch is explicitly False, so Apply remains locked. |
| Replacement decision UI | `ResolveReplacementWorkflow`, `RunManualReplacementWorkflow`, `frmReplacementDecision` | Manual choices include replacement, postpone today, defer/next, previous/undo and auto-resolve remainder. The UI can be shown/read, but persistent actions must remain gated until the transaction lifecycle is enabled. |
| Automatic replacement | `ResolveDailyReplacementsInPlace` in `modGlobalReplacementAction` | Existing gate checks `DailyInputJournalApplyEnabled()` before save or preparation. The internal payload executor also checks the gate. |
| Replacement facts | `DAILY_REPLACEMENT_FACTS` | Technical persistence sheet created dynamically, written by VBA, then set veryHidden/protected. Not a user-facing sheet. |
| Patient report / patient statistics | `PATIENT_HISTORY_REPORT`; `OpenPatientHistoryReport`; daily/weekly/monthly/overall modes and selected-patient chart | This is a concrete patient-history/statistics surface. Whether this is exactly the operator's "patient progress sheets" for Administrator Observer must be confirmed before granting access. |
| Therapist report / therapist statistics | `THERAPIST_HISTORY_REPORT`; `OpenTherapistHistoryReport`; daily/weekly/monthly/yearly/overall modes | Superuser-only visibility is required by the operator's rule. This report has management summary/export actions and must not become available to Physiotherapists merely because they can see THERAPIST_DAILY. |
| Legacy statistics sheet | `STATISTICS` | Present in the historical 23-sheet BF inventory; exact current role and report ownership still needs workbook/source reconciliation. |

Evidence reviewed:
- `Python/rehab_excel/master_toolbar_vba.py`: Master landing/navigation, `DAILY_INPUT`, `THERAPIST_DAILY`, and `USER_FACING_SHEETS = (DAILY_INPUT, THERAPIST_DAILY, REPLACEMENTS)`.
- `Python/rehab_excel/replacement_operator_vba.py`: manual decision form, replacement fact writes, postpone writes to DAILY_INPUT, undo and projection refresh.
- `Python/rehab_excel/global_replacement_action_vba.py`: automatic replacement transaction gate.
- `Python/rehab_excel/daily_input_action_vba.py`: Apply transaction gate.
- `Python/rehab_excel/patient_history_report_vba.py`: `PATIENT_HISTORY_REPORT` report modes and selected-patient chart; its navigation button is installed on `THERAPIST_DAILY`.
- `Python/rehab_excel/therapist_history_report_vba.py`: `THERAPIST_HISTORY_REPORT`, therapist statistics, management summary and management-only export; navigation buttons are installed on `THERAPIST_DAILY`.
- `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`: historical source-derived write map and known gaps.

## 4. Manual replacement write-path safety finding

Source inspection found that the automatic replacement route was already guarded by `DailyInputJournalApplyEnabled()`, but the manual replacement route's public persistent actions did not visibly enforce the same gate before their writes:
- `ConfirmReplacementOperatorChoice` -> validates and writes a row to `DAILY_REPLACEMENT_FACTS`, then refreshes projections and saves.
- `PostponeReplacementOperatorTarget` -> writes an absence/suspension row to `DAILY_INPUT`, saves and refreshes.
- `UndoPreviousReplacementOperatorDecision` -> clears/deletes a replacement fact or DAILY_INPUT row, saves and refreshes.

A fail-closed guard has now been added to these public mutation entry points and their private persistence/projection helpers. This intentionally keeps manual replacement writes blocked while the central journal gate remains False. The read/decision UI is not itself a commit. Focused regression tests were added in `Tests/test_replacement_operator_recovery.py` to require the guard before external calls, unprotect, writes, save and projection application.

**Verification status:** the guard patch is committed but the exact-head CI run is pending at the time this document is written. Do not claim the new guard green until that run completes successfully. No manual replacement operation was enabled; no workbook was edited.

## 5. What remains before role enforcement

1. Confirm whether `PATIENT_HISTORY_REPORT` is the patient-progress surface intended for Administrator Observer, or whether separate progress sheets exist.
2. Confirm whether Administrator Observer may print the patient-progress sheet, or only view it; universal Master printing is already confirmed.
3. Ensure therapist statistics and management summary/export are Superuser-only even though their navigation buttons currently sit on `THERAPIST_DAILY`, which Physiotherapists must be able to see.
4. Confirm the role-specific visibility of the remaining report/legacy surfaces.
5. Complete source-level inventory of all public macros, form callbacks and direct Python/COM writers that can mutate role-owned data.
6. Map each logical write scope to the exact UI command and authoritative persistence path; do not equate visible Master columns with direct cell editing.
7. Map all role-specific read surfaces. Keep unspecified read permissions denied by default until operator confirms or source requirements establish them.
8. Reconcile this map with the historic cell-locking plan and full VBA write inventory. Preserve macro writes, report buttons, dynamic sheet creation, history veryHidden state, rollback and Save/Close/Reopen behavior.
9. Only then implement service-side authorization at every mutation boundary, followed by Excel UI/worksheet protection as defense in depth.
10. Test direct macro invocation, form callbacks, direct range edits, Python/COM writers, stale sessions, service unavailable and unauthorized sheet activation.

## 6. Non-goals / safety boundaries

- No changes to workbook files, VBA project in a workbook, patient data or production schedules.
- No blanket worksheet protection.
- No activation of Apply, automatic replacement, manual replacement, Grouped Save or shared-slot approvals.
- No assumption that the SQLite approval adapter is production-ready.
- No claim that the pure role policy contract is an authentication or enforcement mechanism.


## 7. Manual replacement gate hardening — exact-head CI GREEN

Code/test commit: `1b550d5b2610511310b911e51dbe8ee427781182`. Exact-head GitHub Actions run `47203024835`: **4/4 jobs SUCCESS**. Windows full regression: **3,417 passed, 29 warnings**. Ubuntu full regression: **3,416 passed, 1 skipped, 31 warnings**. Synthetic safety: **233 passed** on Windows and Ubuntu.

The tests require the closed journal gate before manual confirmation, postpone, undo, replacement-fact persistence, and projection refresh. This is a source-contract/regression proof; it does not prove a native Excel positive replacement transaction. The gate remains hard-coded False, so all persistent manual/automatic replacement actions remain disabled. No workbook was modified.


## 8. Report and direct-macro authorization registry added

Added source-side registry `Python/rehab_core/workbook_access_surfaces.py` and tests `Tests/test_workbook_access_surfaces.py`. The registry maps exact known sheet names and public report/navigation macros to logical read resources. It is still a static policy map, not an active Excel gate or PIN/session authentication.

### Sheet map encoded

- `MASTER_SCHEDULE` -> Master; all authenticated roles.
- `THERAPIST_DAILY` -> Daily Therapist; Superuser + Physiotherapists.
- `REPLACEMENTS` -> replacement surface; Superuser + Physiotherapists.
- `PATIENT_HISTORY_REPORT` -> patient statistics; Superuser only until the operator confirms whether it is also the Administrator Observer's patient-progress view.
- `THERAPIST_HISTORY_REPORT` and `MANAGEMENT_SUMMARY` -> Superuser only.
- `DAILY_INPUT` and Registry Management -> Superuser only until non-Superuser visibility is explicitly confirmed.
- The Administrator Observer's `PATIENT_PROGRESS` entitlement remains abstract and is not mapped to `PATIENT_HISTORY_REPORT` by assumption.

### Direct public macro inventory encoded

Patient report macros: `OpenPatientHistoryReport`, `ShowPatientHistoryDaily`, `ShowPatientHistoryWeekly`, `ShowPatientHistoryMonthly`, `ShowPatientHistoryOverall`, `ShowSelectedPatientChart`.

Therapist/report-management macros: `OpenTherapistHistoryReport`, `ShowTherapistHistoryToday`, `ShowTherapistHistoryYesterday`, `ShowTherapistHistoryCurrentWeek`, `ShowTherapistHistoryCurrentMonth`, `ShowTherapistHistoryCurrentYear`, `ShowTherapistHistoryDaily`, `ShowTherapistHistoryWeekly`, `ShowTherapistHistoryMonthly`, `ShowTherapistHistoryOverall`, `OpenManagementSummary`, `ShowManagementSummaryDaily`, `ShowManagementSummaryWeekly`, `ShowManagementSummaryMonthly`, `ShowManagementSummaryOverall`, `ExportManagementOnlyWorkbook`.

The report installer puts the patient-statistics and therapist-statistics navigation buttons together on `THERAPIST_DAILY`. Therefore the future enforcement must protect both the visible buttons and every public macro from direct invocation. Merely hiding a button or relying on sheet visibility is insufficient. Physiotherapists may retain access to `THERAPIST_DAILY` without receiving patient/therapist statistics access.

**Current status:** registry and tests committed; exact-head CI is running. No report macro has been wired to this registry yet. Do not call this active enforcement until the trusted service/session composition and VBA/Python boundaries are implemented.


## 9. Patient-program treatment-to-write-scope mapping added

Added `Python/rehab_core/patient_program_write_scope_map.py` and `Tests/test_patient_program_write_scope_map.py`. Source mapping from `PatientProgramTransaction.TxMasterColumn` is:

| Canonical treatment token | Master column | Logical write scope |
|---|---:|---|
| ΦΘ | D (4) | Physiotherapy |
| Ρομποτικό | E (5) | Robotics |
| Πισίνα | F (6) | Pool |
| Ανακλινόμενο | G (7) | Reclining |
| Εργο | H (8) | Occupational therapy |
| Λογο | I (9) | Speech therapy |
| ΕΦΑ | J (10) | Special PE |
| Ψυχ | K (11) | Psychology |
| Απογευματινό πρόγραμμα | L (12) | Afternoon program (separate scope; not one of the eight grouped treatment tokens) |

This confirms the eight grouped patient-program treatment identifiers and the separate Master afternoon-program scope. The helper is a policy/mapping contract only. The current patient-program form still presents treatment drafts through a shared editor and the grouped native transaction is not yet connected to the Save button. Before any non-Superuser use, the UI and transaction must be changed to authorize each included treatment independently, reject unauthorized treatment additions/clears, and verify the same scopes at the authoritative write boundary for both `PATIENT_PLANNER`, `PROGRAM_WEEKLY_SLOTS` and Master projection. The afternoon-program column has a separate data path and must not be assumed covered by the grouped morning transaction.


### Exact-head registry CI result — GREEN

The report/sheet access registry, its direct-public-macro completeness test, and the patient-program treatment/write-scope map are verified at source commit `420cc4e7ef81713b1a466ee9a91c4f305f344b6e`, GitHub Actions run `47205944207`: **4/4 jobs SUCCESS**. Windows full regression: **3,438 passed, 29 warnings**. Ubuntu full regression: **3,437 passed, 1 skipped, 31 warnings**. Synthetic safety: **233 passed** on Windows and Ubuntu.

The initial registry test correctly found two public therapist report macros missing from the first inventory (`ShowSelectedTherapistChart` and `HighlightSelectedTherapistRow`). Both were added to the registry; the full exact-head run above passed without deleting or weakening the completeness test. Later documentation-only commits do not change this verified code content.
