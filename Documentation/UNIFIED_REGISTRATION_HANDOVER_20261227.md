# DIOMIL — Unified registration/scheduling handover (27/12/2026)

## Current Git state

- Repository: `diomil73/EKA-REHAB-TIMETABLE`
- Working branch: `integration/unified-registration-scheduling-20261227`
- Commit at initial implementation: `a1654625bb9093ae4d79a39fcbaf6a7d9fe2c25e`
- PR: [#17 — Integrate existing registration menu and patient scheduling engines](https://github.com/diomil73/EKA-REHAB-TIMETABLE/pull/17)
- Target base: `work/afternoon-medical-scope-20261115`
- PR status at checkpoint: open, draft, not merged; branch ahead by one implementation commit before documentation follow-ups.
- CI: no workflow run was returned for the implementation commit at the time of this checkpoint. Treat CI as pending, not passed.
- Native Excel: not run. New focused tests: not yet run.

## Why this integration exists

Two existing installers already contained the required pieces but were previously run separately:
1. `rehab_excel.registration_menu_vba.create_registration_menu_preview()`
2. `rehab_excel.patient_registration_scheduling_slice.create_patient_registration_bridge_preview()`

The second installer replaces the patient placeholder form with the in-session wired registration form and installs the patient scheduling/edit runtime, MASTER renderer and recurring daily visual refresh. Therefore the required order is menu installer first, patient scheduling slice second, application shell refresh last.

## Files added

- `Python/tools/build_unified_registration_application.py` — guarded composition entry point.
- `Tests/test_unified_registration_application.py` — focused orchestration/path/source-preservation tests.
- `Documentation/UNIFIED_REGISTRATION_SCHEDULING_INTEGRATION_20261227.md` — design, invocation and safety boundary.
- `Documentation/UNIFIED_REGISTRATION_HANDOVER_20261227.md` — this handover.
- `Documentation/UNIFIED_REGISTRATION_ACCEPTANCE_20261227.md` — test and acceptance ledger.

## Required next actions

1. Fetch the latest branch and inspect PR #17; do not assume the initial commit SHA remains the current head after documentation commits.
2. Run focused Python tests from repository root in PowerShell:

```powershell
$env:PYTHONPATH = "$PWD\Python"
python -m pytest -q Tests/test_unified_registration_application.py Tests/test_registration_menu_vba.py Tests/test_patient_registration_scheduling_slice.py Tests/test_patient_registration_bridge_vba.py Tests/test_application_shell_vba.py
```

3. Record exact pass/fail/skip counts and any test failures. Do not mark the suite green before an actual run.
4. Only after tests pass, prepare a NEW disposable XLSM outside the repository. Do not use populated/manual patient workbooks.
5. The V5 candidate is not cleared merely because the builder has a privacy confirmation flag. The independent read-only ledger-module identity diagnostic and privacy review must pass, and the operator/privacy owner must explicitly clear the source.
6. On Windows Excel, run the builder only against that cleared disposable source. Verify the generated preview, then click through patient/therapist/student registration and patient scheduling, save, close, reopen and read back. Verify source SHA-256 is unchanged.
7. Update this handover and the acceptance ledger with actual evidence. Keep PR #17 draft until tests and review are complete.

## Builder invocation (only after the source is cleared)

```powershell
$source = "$env:USERPROFILE\Documents\DIOMIL_PRIVATE\APPROVED_EMPTY_DISPOSABLE.xlsm"
$output = "$env:USERPROFILE\Documents\DIOMIL_PRIVATE\DIOMIL_UNIFIED_REGISTRATION_PREVIEW_20261227.xlsm"

python Python/tools/build_unified_registration_application.py `
  --source $source `
  --output $output `
  --confirm-disposable-only `
  --confirm-source-privacy-reviewed
```

The example paths are placeholders, not evidence that a source workbook exists or is approved.

## Do not repeat

- Do not rerun R08, R05D or earlier accepted fictional pilots unless changed code directly affects their tested behavior.
- Do not repeat previously accepted native transaction/attestation checks recorded in the existing handover.
- Do not run against the populated manual workbook or unresolved V5 candidate.
- Do not enable macros, Grouped Save, production Apply/Restore or positive clinical acceptance as part of this code-only checkpoint.

## Explicitly still blocked / not part of this PR

- Grouped multi-group patient programme Save: remains fail-closed and not wired to production UserForm.
- PIN authentication and role-specific access.
- Patient progress tracking and discharge.
- Production Apply/Restore and day finalization.
- Clinical/operational acceptance.

This PR integrates a guarded build path. It does not claim that the final XLSM has been built, that native Excel has been tested, or that the system is ready for staff/clinical use.
