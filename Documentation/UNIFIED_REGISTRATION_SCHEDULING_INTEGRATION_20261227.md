# Unified registration + patient-scheduling composition (2026-12-27)

## Why this change exists

The repository already contains two separate, tested installers:
- `create_registration_menu_preview()` installs the central registration menu, therapist and student forms, application shell, MASTER navigation and DAILY_INPUT actions.
- `create_patient_registration_bridge_preview()` installs the in-session patient registration bridge, patient scheduling/edit forms, MASTER patient-program renderer and recurring THERAPIST_DAILY visual refresh.

The second installer replaces the patient form with the wired patient version. Running the two existing installers separately left the user to compose the stages manually. This tool composes them in the required order without reimplementing either engine.

## New entry point

`Python/tools/build_unified_registration_application.py`

It:
1. Requires an explicit new output path and two confirmations: disposable-only source and completed local privacy review.
2. Refuses source/output paths inside the public repository, symlinks, same-path use and an existing output.
3. Creates a temporary registration-menu stage.
4. Applies the existing patient registration + scheduling slice to that stage.
5. Refreshes the existing application shell on the final copy.
6. Verifies source SHA-256 stability and XLSM ZIP/VBA presence.
7. Deletes the temporary stage automatically. It never overwrites the source or an existing output.

## What this integrates

- Central registration menu.
- Existing therapist registration form.
- Existing student registration form.
- Existing patient form with the in-session registration bridge and responsible-doctor field.
- Patient scheduling and patient-edit forms.
- Existing MASTER patient-program renderer.
- Existing recurring THERAPIST_DAILY visual refresh.
- Existing application shell and MASTER navigation.

## Explicitly not enabled

- Grouped multi-partition programme Save remains fail-closed. The native transaction is not wired to the production UserForm until the existing cross-patient/resource and durability gates are closed.
- PIN authentication and role-specific access are not installed by this preview builder. The MASTER menu/toolbar is for a Superuser-only disposable preview, not staff deployment.
- Patient progress tracking, discharge, production Apply/Restore and day finalization are not enabled by this change.
- Creating this preview does not grant operational or clinical acceptance.

## Operator boundary

Run only on a fresh disposable copy whose local privacy review has been completed. Do not use the populated manual working copy. Do not use the V5 candidate while its privacy/ledger gates remain unresolved. Keep all source and output workbooks outside the Git checkout.

Windows PowerShell, from the repository root:

```powershell
$source = "$env:USERPROFILE\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm"
$output = "$env:USERPROFILE\Documents\DIOMIL_PRIVATE\DIOMIL_UNIFIED_REGISTRATION_PREVIEW_20261227.xlsm"

python Python/tools/build_unified_registration_application.py `
  --source $source `
  --output $output `
  --confirm-disposable-only `
  --confirm-source-privacy-reviewed
```

The example command is **not authorized until** the V5 read-only ledger-module identity diagnostic and independent privacy review have passed and the operator/privacy owner has cleared the source. If either review is unresolved, stop and do not run the builder.

## Acceptance boundary

The automated tests for this tool verify orchestration, path restrictions, source preservation, no-overwrite behaviour and output VBA-package presence. They do not simulate Windows Excel, click UserForm buttons, prove a native Save/Close/Reopen cycle, or authorize clinical data. Those remain separate native acceptance steps.


## Durable project continuity records

- [Next-session handover](UNIFIED_REGISTRATION_HANDOVER_20261227.md) — exact branch/PR state, ordered next actions, commands and do-not-repeat guidance.
- [Acceptance ledger](UNIFIED_REGISTRATION_ACCEPTANCE_20261227.md) — explicit PASS/PENDING matrix and fields for real test evidence.
- [Project next-session handover](DIOMIL_NEXT_SESSION_HANDOVER.md) — this checkpoint is also pinned at the top of the canonical handover.
- [Session start guide](DIOMIL_SESSION_START_HERE.md) — points the next session to the handover and acceptance ledger.

At this checkpoint the PR is still a draft, not merged; no CI run or native Windows Excel validation has been recorded. The Python test suite has not yet been executed. Keep all those gates marked PENDING until evidence is produced.
