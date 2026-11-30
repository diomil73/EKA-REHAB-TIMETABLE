

## 4.275 — Explicit removal of all groups for a treatment is now represented losslessly — 30/11/2026

### Gap identified from the latest handover/source review
The in-memory Python coordinator already supported an explicitly authorized empty treatment partition via `clear_treatments`, but the native VBA grouped transaction accepted only SLOT records and rejected an empty grouped response. The form's group-expansion builder explicitly stopped when the last existing group was removed. Thus there was no end-to-end native protocol for intentionally removing every weekly appointment of one treatment.

### Implemented source changes
- Added bridge CLI argument `--clear-treatment "Treatment|SourceCell"` for explicit clear partitions.
- The grouped bridge emits `CLEAR\tPatientID\tTreatment\tSourceCell` records alongside normal SLOT records. A CLEAR-only response is valid; a response with neither SLOT nor CLEAR is still rejected.
- The bridge rejects unsupported treatment names, blank/record-separator source cells, duplicate clear requests, and a treatment requested both as populated SLOTs and as CLEAR.
- The UserForm now tracks which treatments had CURRENT rows when loaded (`mHadCurrentGroups`). If the user enters group-edit mode and deliberately removes every group from a treatment that previously had CURRENT rows, the form emits an explicit `--clear-treatment` request. An empty new treatment with no prior CURRENT rows is still rejected and requires at least one group. No implicit empty-to-delete behavior is introduced.
- Read-only validation now counts CLEAR records separately from SLOT records and reports both; it still does not save the workbook.
- The native VBA transaction parser accepts strict CLEAR records, verifies PatientID, supported treatment and nonblank SourceCell, rejects SLOT/CLEAR overlap or duplicates, and requires at least one SLOT or explicit CLEAR partition. It checks CLEAR SourceCell against the exact PATIENT_PLANNER treatment time cell before mutation.
- CLEAR treatment keys enter the same existing snapshot/row-reuse/append/rollback flow. The previous rows for that patient+treatment are cleared, the corresponding legacy planner time/day/provider cells are cleared, weekly readback must confirm no remaining rows for that partition, and MASTER readback must equal the empty expected display. Other treatments and other patients remain outside the selected treatment partition.

### Focused tests and exact-HEAD CI
Added bridge tests for CLEAR-only and mixed SLOT+CLEAR responses, command-line parsing, duplicate/overlap/unsupported/blank/separator rejection; native transaction source-contract tests for strict CLEAR parsing, clear-only authorization, exact SourceCell check and partition removal; and UserForm tests for distinguishing an intentionally cleared pre-existing treatment from a new empty draft.

An intermediate CI attempt exposed stale test expectations and escaped-tab literals in the new tests; those test issues were corrected. No production guard was weakened.

GitHub Actions run `46419692577` matches exact executable/test HEAD `fcac94ce2fb4b7b00a54d649b2c6886d8fe9c6a9`, conclusion SUCCESS, 4/4 jobs:
- Windows complete regression: **3,155 passed, 31 warnings**.
- Ubuntu complete regression: **3,155 passed, 31 warnings**.
- Windows synthetic safety: **233 passed**.
- Ubuntu synthetic safety: **233 passed**.

### Acceptance boundary / next steps
This is source-level and CI evidence only. The native transaction module has not been installed/compiled/invoked in Excel. The previous native MASTER renderer diagnostic still needs rerun with the component-name delta. The transaction diagnostic still proves only isolated module install/save/close/read-only-reopen source readback. A separate synthetic native workbook must exercise populated replacement, explicit clear-only, mixed SLOT+CLEAR, row reuse/append, MASTER rendering, forced failure restoring all three projections, and Save/Close/Reopen before wiring the form Save button. Grouped Save remains disabled. Cross-patient therapist capacity/overlap and explicit all-program-empty policy remain separate unresolved design/acceptance items; do not infer them solved by this CLEAR protocol.
