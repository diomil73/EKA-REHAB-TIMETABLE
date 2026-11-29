# DIOMIL — Clarified non-physiotherapy provider scope
Date: 2026-11-29
Branch baseline: `work/afternoon-medical-scope-20261115`
Verified baseline HEAD: `f96c95369ae04802696d1d0ee784e02b34255721`

## Operator clarification (authoritative)

The operator clarified that therapist/psychologist names are not scheduling inputs for Ψυχ, Εργο and Λογο. The operational requirement is the patient's occupied treatment time slot. The operator enters any display name manually where useful. There is no replacement workflow for these specialties; the only replacement workflow in scope is physiotherapy (ΦΘ).

Consequences:

1. **Ψυχ must remain a selectable treatment**, so it must be present in the treatment catalogue exposed by the patient-program UI (currently read from SETTINGS). This is about the treatment itself, not a psychologist directory.
2. A psychologist-name directory is **not required**.
3. Dedicated provider-name columns for Εργο and Λογο are **not required** for scheduling correctness. Their time/day fields are the relevant schedule data. Missing optional name columns must not block saving a valid time/day assignment.
4. Optional manually entered names may remain as display metadata where already supported, but they must not become required fields, solver constraints, replacement eligibility, or a prerequisite for saving.
5. The same rule applies to conflict detection: all occupied weekday/time slots for every specialty must be considered when searching for a ΦΘ replacement, irrespective of whether the other specialty has a provider name.
6. Do not expand replacement automation to Ψυχ, Εργο, Λογο or other specialties.

## Existing implementation evidence at baseline

- `patient_program_draft.py` maps Ψυχ, Εργο and Λογο to optional provider/name metadata; only ΦΘ is in `_REQUIRED_PROVIDER_TREATMENTS`.
- `patient_program_form_vba.py` allows optional free-text names, and its atomic save tolerates a missing provider column when no provider name is supplied. Time and day headers remain mandatory.
- `programme_mapping.py` can parse positional slash-separated clock/day groups and preserve weekday slots.
- `weekly_slots_source.py` defines the granular `PROGRAM_WEEKLY_SLOTS` contract, but the existence of this reader alone does not prove that the patient form writes to it or that every conflict-search read path overlays it.
- The current form still exposes one day-pattern control and one time control per treatment. Multi-group authoring and persistence through the live UI are not yet proven.

## Required engineering behavior

- Keep the treatment catalogue and provider/name catalogue conceptually separate.
- Permit Ψυχ as a treatment even when the psychologist-name list is empty.
- Permit valid Ψυχ / Εργο / Λογο time/day assignments with blank provider/name values and without provider columns.
- Preserve existing ΦΘ provider requirements and replacement behavior.
- Do not make therapist names a condition for counting a non-ΦΘ time slot as occupied.
- Multi-group schedules must be stored losslessly as one row per patient/treatment/weekday/time in `PROGRAM_WEEKLY_SLOTS`; never compress multiple times into a legacy single-clock PATIENT_PLANNER cell.
- Before enabling writes, prove that all readers used by patient conflict checks and ΦΘ replacement search consume the granular rows without double-counting legacy planner rows.

## Next work, in order

1. Trace every reader used by patient schedule loading, conflict checks and ΦΘ replacement candidate generation. Identify where `PROGRAM_WEEKLY_SLOTS` is already overlaid and where it is not.
2. Define a backward-compatible form input for multiple clock/day groups. Validate equal slash-group counts and positional pairing using the existing shared parser.
3. Add a transaction-safe writer for granular rows, with snapshots/rollback and independent readback. Keep the legacy planner representation only where it can faithfully represent the schedule; do not write lossy slash strings into it.
4. Add focused tests for Ψυχ / Εργο / Λογο with no provider names or provider columns, and for ΦΘ replacement conflicts caused by another specialty's occupied slot with no provider name.
5. Only after source tests and CI pass, prepare a new distinct disposable XLSM output. Never mutate the inspected input, frozen workbooks, quarantined outputs or production workbook.

## Explicit non-goals

- No psychologist directory.
- No mandatory therapist columns for Εργο or Λογο.
- No replacement automation outside ΦΘ.
- No afternoon UI work in this phase.
- No patient-data migration, admission, day finalization, Apply/Restore or Gate 2 changes.
