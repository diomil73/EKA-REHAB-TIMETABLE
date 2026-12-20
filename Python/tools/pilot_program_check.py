"""Read-only admission of one R02 recurring slot from a fresh Excel SaveCopyAs."""
from datetime import date
from pathlib import Path
import re
import sys
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from rehab_core.day_patterns import patterns_overlap
from rehab_core.recurring_conflicts import find_recurring_therapist_interval_conflicts
from rehab_excel.automatic_patient_schedule import AutomaticTreatmentRequest, propose_automatic_patient_schedule
from rehab_excel.patient_program_draft import build_patient_program_draft, TreatmentDraftConstraint
from rehab_excel.patient_registry_source import read_patient_registry
from rehab_excel.reader import read_settings, read_base_schedule
from rehab_excel.stable_recurring_ids import bind_stable_assignment_ids, REGISTRY_SHEET
from rehab_excel.outpatient_schedule_source import read_outpatient_schedule
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from tools.start_fictional_functional_pilot import require, validate_package, id_text

KINDS = ("ΦΘ", "Εργο")
DAYS = ("Δε-Τρ", "Δε-Τε-Πα", "Τρ-Πε", "Καθ/να")
ROOMS = ("A01", "A02", "A03", "B01", "B02")
# The canonical fictional week begins on this Monday. No dated changes involved.
ANCHOR = date(2026, 11, 23)


class Conflict(ValueError):
    pass


def admit(path, row, kind, day, slot, provider):
    """Select by zero-based form indices, never interpolate text from a cell into a command."""
    require(row >= 2 and min(kind, day, slot, provider) >= 0, "Invalid form selection")
    settings = read_settings(path)
    treatment = KINDS[kind]
    pattern = settings.day_patterns[day]
    clock = settings.standard_timeslots[slot]
    roster = settings.therapist_names if kind == 0 else settings.occupational_therapist_names
    label = roster[provider]
    require(pattern in DAYS and label and treatment in settings.therapies, "Unknown choice")
    patients = read_patient_registry(path)
    require(not read_outpatient_schedule(path, patients=patients), "Outpatient capacity not supported by R02")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        planner = wb["PATIENT_PLANNER"]
        pid = id_text(wb["PATIENTS"].cell(row, 1).value)
        people = [p for p in patients if p.patient_id == pid]
        require(len(people) == 1 and not people[0].is_outpatient
                and people[0].status == "παρών", "Expected one present inpatient")
        rows = [r for r in planner.iter_rows(min_row=2, values_only=True) if id_text(r[0]) == pid]
        require(len(rows) == 1 and rows[0][2] == people[0].display_name
                and rows[0][1] == people[0].room, "Stale patient projection")
        header = tuple(cell.value for cell in planner[1])
        fields = [treatment + "_" + suffix for suffix in ("Ώρα", "Ημέρες", "Θεραπευτής")]
        require(all(header.count(key) == 1 for key in fields), "Ambiguous treatment columns")
        current = [rows[0][header.index(key)] for key in fields]
        require(all(x in (None, "") for x in current) or all(x not in (None, "") for x in current),
                "Partial existing treatment")
        for sheet in ("PROGRAM_WEEKLY_SLOTS", "DAILY_CHANGE_LEDGER"):
            require(not any(any(x not in (None, "") for x in r)
                            for r in wb[sheet].iter_rows(min_row=2, values_only=True)),
                    "Grouped or daily changes are outside this pilot")
        registry = [(str(i), id_text(p), k) for i, p, k in
                    wb[REGISTRY_SHEET].iter_rows(min_row=2, max_col=3, values_only=True)
                    if any(v is not None for v in (i, p, k))]
    finally:
        wb.close()
    entries = bind_stable_assignment_ids(path, tuple(read_base_schedule(path)))
    require(len(entries) == len(registry), "Orphan recurring identity")
    old = [e for e in entries if (e.patient_id, e.treatment) == (pid, treatment)]
    require(len(old) == int(current[0] not in (None, "")), "Ambiguous prior treatment")
    build_patient_program_draft(path, patient_id=pid, constraints=(
        TreatmentDraftConstraint(treatment, pattern, clock, label),))
    if kind == 0:
        if find_recurring_therapist_interval_conflicts(
                patient_id=pid, therapist_id=label, start_time=clock, duration_minutes=45,
                day_pattern=pattern, existing_entries=entries, patients=patients,
                ignore_base_entry_id=old[0].base_entry_id if old else None):
            raise Conflict("PT")
    else:
        # OT names are metadata in the automatic solver. Do not book the
        # same named therapist twice on the pilot's aligned 45-minute grid.
        if any(e.patient_id != pid and e.treatment == treatment
               and e.therapist_id == label and e.start_time == clock
               and patterns_overlap(pattern, e.day_pattern) for e in entries):
            raise Conflict("OT")
    proposal = propose_automatic_patient_schedule(
        path, patient_id=pid, anchor_date=ANCHOR,
        requests=(AutomaticTreatmentRequest(treatment, pattern, label if kind == 0 else None, clock),))
    if not proposal.complete or len(proposal.assignments) != 1:
        raise Conflict("Patient or provider unavailable")
    a = proposal.assignments[0]
    require((a.treatment, a.day_pattern, a.start_time) == (treatment, pattern, clock)
            and (kind == 1 or a.therapist_id == label), "Solver changed manual choice")
    return old[0].base_entry_id if old else "assignment:" + uuid4().hex


def main(args):
    path = Path(args[0]).resolve(strict=True)
    require(path.parent.parent == (ROOT / "Excel" / "previews").resolve()
            and re.fullmatch(r"R02_[A-Za-z0-9._-]+", path.parent.name)
            and path.name == "before.xlsm", "Unexpected validation path")
    def record(status):
        with path.with_name("check-status.txt").open("x", encoding="ascii") as output:
            output.write(status)

    step = "SNAPSHOT"
    try:
        data = path.read_bytes()
        validate_package(data)
        require(not _read_journal(path), "Unexpected journal")
        step = "ADMISSION"
        key = admit(path, *map(int, args[1:]))
        step = "ISSUE_ID"
        require(path.read_bytes() == data, "Validation input changed")
        with path.with_name("assignment.txt").open("x", encoding="ascii") as output:
            output.write(key)
    except Conflict:
        record("CONFLICT")
        return 12
    except Exception as exc:
        # Keep patient values and traceback text out of the report.
        trace = exc.__traceback__
        while trace.tb_next is not None:
            trace = trace.tb_next
        record(f"{step} ERROR={type(exc).__name__} FUNCTION={trace.tb_frame.f_code.co_name} LINE={trace.tb_lineno}")
        raise
    record("ADMITTED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
