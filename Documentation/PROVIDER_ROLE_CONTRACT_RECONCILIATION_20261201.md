# DIOMIL — Patient Program provider ownership reconciliation
Date: 2026-12-01
Repository: `diomil73/EKA-REHAB-TIMETABLE`
Branch: `work/afternoon-medical-scope-20261115`
Live HEAD reviewed: `5776c3b75a26602379e8f23840135dafc33a4e64`
Executable code/test HEAD: `6b6f6953c29fbb0fb3d764633f145f128a62cc27`
Exact code/test CI: [46692391925](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/46692391925), 4/4 jobs SUCCESS
Exact live documentation HEAD CI: [46692575785](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/46692575785), 4/4 jobs SUCCESS

## Purpose
Read-only source reconciliation before connecting interval-aware therapist-conflict detection to Grouped Patient Program. This note records implementation facts, not a new business decision.

## Confirmed contracts

| Area | Source-backed behaviour |
|---|---|
| Automatic solver | Only ΦΘ is provider-owned. Robot is a generic day/time assignment with blank provider. |
| Draft UI metadata | ΦΘ and Robot map to physiotherapist category; ΦΘ requires provider, Robot provider is optional. |
| Persisted weekly storage | Both ΦΘ and Robot require a named provider. |
| Native transaction parser | Both ΦΘ and Robot require provider in incoming SLOT records. |
| Other provider labels | Εργο, Λογο, Ψυχ are optional display metadata, not exclusive physiotherapist reservations. |
| Recurring reader | `read_base_schedule()` returns all patients and applies weekly-over-legacy overlay by patient+treatment. |
| Interval helper | Compares every supplied nonblank provider label; caller must build/filter the effective provider-owned schedule. |
| Ανακλινόμενο | 30-minute duration exists in patient interval logic, but no grouped provider header assigns it a named therapist. Duration alone does not prove resource ownership. |

## Direct source references

- `Python/rehab_excel/patient_program_draft.py`: `_PROVIDER_BY_TREATMENT`, `_REQUIRED_PROVIDER_TREATMENTS`, and the documented optional Robot provider.
- `Python/rehab_excel/automatic_patient_schedule.py`: `physio_supported = {ΦΘ}`, generic Robot branch, and solver docstring.
- `Tests/test_automatic_patient_schedule.py`: `test_robotic_does_not_require_provider`.
- `Python/rehab_excel/weekly_slots_source.py`: `REQUIRES_PROVIDER = {ΦΘ, Ρομποτικό}`.
- `Python/rehab_core/programme_mapping.py`: `make_weekly_entries()` requires a therapist for both persisted treatments.
- `Python/tools/patient_program_bridge.py`: persisted provider completeness is intentionally distinct from automatic solver ownership.
- `Python/rehab_excel/patient_program_transaction_vba.py`: `TxRequiredProvider` requires both.
- `Python/rehab_excel/reader.py`: `read_base_schedule()` applies the granular weekly overlay.
- `Python/rehab_core/recurring_conflicts.py`: interval helper does not apply provider-role filtering.

## Required unresolved business contract

The project must explicitly decide whether a named Robot provider in persisted weekly data reserves physiotherapist capacity for cross-patient recurring conflicts, despite Robot being providerless in the automatic solver. This must not be inferred from its UI category or storage validation. The exact authorization semantics for any shared recurring therapist slot must also be specified; historical aggregate exceptions do not authorize a new recurring shared slot.

Until resolved:
- Do not pass all nonblank provider labels to the interval helper.
- Do not include Εργο/Λογο/Ψυχ display names as physiotherapist reservations.
- Do not infer therapist ownership for Ανακλινόμενο from its 30-minute duration.
- Do not wire cross-patient validation into Grouped Save.
- Keep Grouped Save disabled.

## Next actions

**Mobile/cloud:** source contract is now mapped; no safe operational integration is possible until the Robot resource rule and shared-slot authorization are decided. Keep any further work design-only and avoid changing solver or persistence semantics.

**PC/native:** preserve local untracked artifacts; use the complete tracked-cleanliness + untracked-path collision fast-forward block in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`. After a successful sync and with Excel closed, run only `Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`. Retain all eight synthetic XLSM outputs and full log. This harness does not prove cross-patient overlap or crash-durable rollback.

## Evidence boundary
No code, tests, VBA, workbook, patient data, real-data import, Grouped Save wiring, Gate 2 or Apply/Restore changed in this review. The previous 3,216-test count belongs to the pre-correction code and is not claimed for the corrected SHA. The latest exact-HEAD evidence is the 4/4 workflow result above; the precise passed-test count was not extracted from the run metadata.


## 2026-12-02 — Operator decision: Robot reserves physiotherapist capacity

The operator explicitly selected **A**: when a provider is recorded for Ρομποτικό in persisted weekly data, that named provider is a real physiotherapy resource reservation for cross-patient recurring conflict validation. It is not informational-only metadata.

Implementation consequence: include Ρομποτικό in the physiotherapist resource-owning treatment set for the Patient Program cross-patient validator, using the provider identity and the applicable Robot treatment interval. Do not treat optional Εργο/Λογο/Ψυχ display labels as physiotherapist reservations. Do not infer duration from the provider rule; use the authoritative treatment-duration contract already defined for the relevant schedule path and test boundary/overlap cases against it.

This resolves the Robot ownership ambiguity only. It does **not** approve shared appointments or same-provider overlaps. Same provider + overlapping weekday interval across patients remains a conflict unless a separate exact-member, role/resource-bound approval policy is explicitly satisfied. That approval policy, all-program-empty semantics, crash-durable Save recovery, and native UserForm acceptance remain open. Grouped Save stays disabled until those gates pass.


## 2026-12-02 — Isolated regression coverage for Robot capacity ownership

The recurring interval conflict primitive now explicitly filters resource-owning treatments to `ΦΘ` and `Ρομποτικό`. Two focused tests were added:
- A persisted Robot row with a named provider blocks another patient's overlapping interval with that provider.
- Optional Εργοθεραπεία, Λογοθεραπεία and Ψυχολογία display-provider labels do not reserve physiotherapist capacity in this validator.

Test commit: `c40c88d5b66c3a114ce8214e240a2dc3ada81b4d`. These tests have been added but **have not yet been run on the operator's PC or confirmed by CI**. No shared-slot approval bypass has been implemented. The exact-member shared-slot gate remains a separate next task; the existing afternoon gate is precedent only and remains afternoon-scoped. No UserForm, grouped transaction, production workbook or patient data was changed.
