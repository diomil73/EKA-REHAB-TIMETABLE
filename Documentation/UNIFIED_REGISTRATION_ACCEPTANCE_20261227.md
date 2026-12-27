# DIOMIL — Unified registration/scheduling acceptance ledger (27/12/2026)

## Status summary

| Gate | Status | Evidence / next action |
|---|---|---|
| Existing engine review | Reviewed | Registration menu and patient scheduling slice inspected on the working branch |
| Composition code | Committed to feature branch | PR #17; check latest branch head |
| Unit/orchestration tests | Pending | Run the exact command below; record actual counts |
| CI | Pending | No workflow run returned for the initial implementation commit |
| Windows Excel installer | Pending | Requires approved disposable source |
| Native form click-through | Pending | Patient, therapist, student, patient scheduling |
| Save / Close / Reopen | Pending | Native Excel verification |
| Source unchanged | Not yet demonstrated for composed build | Compare source SHA-256 before/after native run |
| Clinical/operational acceptance | Not granted | Separate release decision required |

## Focused test command

```powershell
$env:PYTHONPATH = "$PWD\Python"
python -m pytest -q Tests/test_unified_registration_application.py Tests/test_registration_menu_vba.py Tests/test_patient_registration_scheduling_slice.py Tests/test_patient_registration_bridge_vba.py Tests/test_application_shell_vba.py
```

Do not replace a pending status with PASS until the command has actually completed. Record the full summary, skipped tests and failures in this file.

## Composition order

1. Existing registration menu installer.
2. Existing patient registration + scheduling slice installer.
3. Existing application-shell refresh.
4. Verify source SHA-256, XLSM ZIP integrity and `xl/vbaProject.bin`.

## Safety and scope

- New output file only; no source overwrite.
- Source and output must be outside the Git checkout.
- Symlink paths and existing outputs are refused.
- Both explicit builder confirmations are required; these flags do not replace independent privacy/ledger clearance.
- Only a fresh, empty, approved disposable workbook may be used.
- Grouped multi-group Save remains fail-closed.
- No role authentication, patient progress, discharge, production Apply/Restore or day finalization is enabled.
- Preview creation is not operational or clinical acceptance.

## Operator evidence fields (fill only after actual execution)

- Branch/head SHA:
- Test command:
- Test result (passed / failed / skipped):
- Windows version / Excel version:
- Disposable source filename (no patient data):
- Source SHA-256 before:
- Output SHA-256 after:
- Menu opens:
- Patient registration bridge:
- Therapist form:
- Student form:
- Patient scheduling form:
- MASTER read-back:
- THERAPIST_DAILY read-back:
- Save / Close / Reopen:
- Source SHA-256 after:
- Failures / deviations:
- Reviewer and decision:

Leave any unperformed item as PENDING. Never insert patient names, IDs, clinical details or private workbook paths into this public repository.
