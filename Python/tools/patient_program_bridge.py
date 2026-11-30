from __future__ import annotations

import argparse
from datetime import date, datetime, time
from pathlib import Path
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

PYTHON_ROOT = Path(__file__).resolve().parents[1]
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_core.day_patterns import parse_day_pattern
from rehab_excel.automatic_patient_schedule import (
    AutomaticTreatmentRequest,
    propose_automatic_patient_schedule,
)
from rehab_excel.patient_program_draft import build_patient_program_draft
from rehab_excel.patient_program_groups import (
    GroupedTreatmentProgram,
    expand_grouped_program,
    serialize_editor_groups,
)
from rehab_excel.reader import read_base_schedule, read_settings
from rehab_excel.weekly_slots_source import REQUIRES_PROVIDER
from rehab_excel.afternoon_patient_form_state import (
    read_afternoon_patient_form_state,
    afternoon_form_rows,
    afternoon_form_status,
)


STANDARD_TREATMENT_DURATION_MINUTES = 45
RECLINED_TREATMENT_DURATION_MINUTES = 30
_WEEKDAY_NAMES = {
    0: "Δευτέρα",
    1: "Τρίτη",
    2: "Τετάρτη",
    3: "Πέμπτη",
    4: "Παρασκευή",
}


def _safe(value: object) -> str:
    return str(value).replace("\t", " ").replace("\r", " ").replace("\n", " ")


def _patient_id_text(value: object) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip() if value is not None else ""


def _read_patient_program_source_cells(
    workbook_path: Path,
    *,
    patient_id: str,
    treatments: tuple[str, ...] | list[str],
) -> dict[str, str]:
    """Resolve exact legacy time-cell addresses from PATIENT_PLANNER headers.

    PATIENT_PLANNER row identity is matched by PatientID, and time columns by
    the exact treatment header. This is read-only and deliberately fails closed
    on missing/duplicate headers or patient rows.
    """
    workbook = load_workbook(
        filename=workbook_path,
        read_only=True,
        data_only=True,
        keep_vba=False,
    )
    try:
        if "PATIENT_PLANNER" not in workbook.sheetnames:
            raise ValueError("Workbook does not contain PATIENT_PLANNER")
        worksheet = workbook["PATIENT_PLANNER"]
        header_values = next(
            worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
            (),
        )
        headers: dict[str, int] = {}
        for column, value in enumerate(header_values, start=1):
            name = str(value).strip() if value is not None else ""
            if not name:
                continue
            if name in headers:
                raise ValueError(f"PATIENT_PLANNER contains duplicate header: {name}")
            headers[name] = column
        if "PatientID" not in headers:
            raise ValueError("PATIENT_PLANNER is missing PatientID header")

        time_columns: dict[str, int] = {}
        for treatment in treatments:
            header = f"{treatment}_Ώρα"
            if header not in headers:
                raise ValueError(f"PATIENT_PLANNER is missing time header: {header}")
            time_columns[treatment] = headers[header]

        patient_column = headers["PatientID"]
        matching_rows = [
            row_number
            for row_number, row in enumerate(
                worksheet.iter_rows(min_row=2, values_only=True),
                start=2,
            )
            if _patient_id_text(row[patient_column - 1]).casefold()
            == patient_id.strip().casefold()
        ]
        if len(matching_rows) != 1:
            raise ValueError(
                f"Expected exactly one PATIENT_PLANNER row for PatientID {patient_id}; "
                f"found {len(matching_rows)}"
            )
        planner_row = matching_rows[0]
        return {
            treatment: f"{get_column_letter(column)}{planner_row}"
            for treatment, column in time_columns.items()
        }
    finally:
        workbook.close()


def _emit_config(workbook: Path, patient_id: str) -> None:
    draft = build_patient_program_draft(workbook, patient_id=patient_id)
    settings = read_settings(workbook)
    source_cells = _read_patient_program_source_cells(
        workbook,
        patient_id=patient_id,
        treatments=tuple(spec.treatment for spec in draft.treatments),
    )

    print("\t".join(("OK", _safe(draft.patient_id))))
    for index, spec in enumerate(draft.treatments, start=1):
        # The editor's completeness flag follows the persisted weekly-slot contract,
        # not the automatic solver's narrower provider-ownership policy.
        requires_persisted_provider = spec.treatment in REQUIRES_PROVIDER
        print(
            "\t".join(
                (
                    "TREATMENT",
                    str(index),
                    _safe(spec.treatment),
                    _safe(spec.provider_kind),
                    "1" if requires_persisted_provider else "0",
                )
            )
        )
        for provider in spec.provider_choices:
            print("\t".join(("PROVIDER", _safe(spec.treatment), _safe(provider))))
        print(
            "\t".join(
                ("SOURCE_CELL", _safe(spec.treatment), _safe(source_cells[spec.treatment]))
            )
        )

    patient_key = patient_id.strip().casefold()
    authoritative = {item.treatment.strip().casefold() for item in draft.treatments}
    for entry in read_base_schedule(workbook):
        if entry.patient_id.strip().casefold() != patient_key:
            continue
        if entry.treatment.strip().casefold() not in authoritative:
            continue
        print(
            "\t".join(
                (
                    "CURRENT",
                    _safe(entry.treatment),
                    _safe(entry.day_pattern),
                    entry.start_time.strftime("%H:%M"),
                    _safe(entry.therapist_id or ""),
                )
            )
        )

    for pattern in settings.day_patterns:
        print("\t".join(("DAY_PATTERN", _safe(pattern))))
    for slot in settings.standard_timeslots:
        print("\t".join(("STANDARD_SLOT", slot.strftime("%H:%M"))))
    for slot in settings.reclined_timeslots:
        print("\t".join(("RECLINED_SLOT", slot.strftime("%H:%M"))))


def _parse_grouped_request(
    raw: str, *, patient_id: str
) -> tuple[GroupedTreatmentProgram, str]:
    fields = raw.split("|", 4)
    while len(fields) < 5:
        fields.append("")
    treatment, clocks, weekdays, therapists, source_cell = (
        item.strip() for item in fields
    )
    if not treatment or not clocks or not weekdays or not source_cell:
        raise ValueError(
            "Grouped request requires treatment, clock groups, weekday groups and source cell"
        )
    return GroupedTreatmentProgram(
        patient_id=patient_id,
        treatment=treatment,
        clock_groups=clocks,
        weekday_groups=weekdays,
        therapist_groups=therapists,
    ), source_cell


def _emit_grouped_slots(patient_id: str, raw_requests: list[str]) -> None:
    if not raw_requests:
        raise ValueError("At least one grouped treatment is required")
    programs = []
    source_cells = {}
    for raw in raw_requests:
        program, source_cell = _parse_grouped_request(raw, patient_id=patient_id)
        programs.append(program)
        source_cells[program.treatment] = source_cell
    records = expand_grouped_program(programs, source_cells=source_cells)
    _validate_grouped_slot_time_overlaps(records)
    print("\t".join(("OK", _safe(patient_id))))
    for record in records:
        print(
            "\t".join(
                (
                    "SLOT",
                    _safe(record.patient_id),
                    _safe(record.treatment),
                    _safe(record.weekday),
                    record.start_time.strftime("%H:%M"),
                    _safe(record.therapist_name or ""),
                    _safe(record.source_cell),
                )
            )
        )


def _parse_editor_group_request(raw: str) -> tuple[str, tuple[str, str, str], str]:
    fields = raw.split("|", 4)
    while len(fields) < 5:
        fields.append("")
    treatment, day_pattern, clock, provider, source_cell = (
        item.strip() for item in fields
    )
    if not treatment or not day_pattern or not clock or not source_cell:
        raise ValueError(
            "Editor group requires treatment, weekday pattern, time and source cell"
        )
    return treatment, (day_pattern, clock, provider), source_cell


def _validate_grouped_slot_time_overlaps(records) -> None:
    """Reject overlapping appointments within the patient's complete grouped draft."""
    weekday_patterns = {
        "ΔΕ": "Δε", "ΤΡ": "Τρ", "ΤΕ": "Τε", "ΠΕ": "Πε", "ΠΑ": "Πα",
    }
    requests = [
        AutomaticTreatmentRequest(
            treatment=record.treatment,
            day_pattern=weekday_patterns[record.weekday],
            provider_id=record.therapist_name,
            start_time=record.start_time,
        )
        for record in records
    ]
    conflicts = _program_conflicts(requests)
    if conflicts:
        details = []
        for weekday_name, left, right in conflicts:
            assert left.start_time is not None and right.start_time is not None
            left_range = (
                f"{left.start_time.strftime('%H:%M')}-"
                f"{_end_time_text(left.start_time, left.treatment)}"
            )
            right_range = (
                f"{right.start_time.strftime('%H:%M')}-"
                f"{_end_time_text(right.start_time, right.treatment)}"
            )
            details.append(
                f"{weekday_name}: {left.treatment} {left_range} / "
                f"{right.treatment} {right_range}"
            )
        raise ValueError(
            "Grouped patient programme contains overlapping appointments: "
            + "; ".join(details)
        )


def _parse_clear_treatment_request(raw: str) -> tuple[str, str]:
    fields = raw.split("|", 1)
    if len(fields) != 2:
        raise ValueError("Clear-treatment request requires treatment and source cell")
    treatment, source_cell = (item.strip() for item in fields)
    supported = {"ΦΘ", "Ρομποτικό", "Ανακλινόμενο", "Πισίνα", "Εργο", "Λογο", "ΕΦΑ", "Ψυχ"}
    if treatment not in supported or not source_cell:
        raise ValueError("Clear-treatment request has unsupported treatment or blank source cell")
    if any(separator in treatment + source_cell for separator in ("\t", "\r", "\n")):
        raise ValueError("Clear-treatment request contains a reserved record separator")
    return treatment, source_cell


def _emit_editor_grouped_slots(
    patient_id: str,
    raw_requests: list[str],
    raw_clear_treatments: list[str] | None = None,
) -> None:
    clear_requests = raw_clear_treatments or []
    if not raw_requests and not clear_requests:
        raise ValueError("At least one editor group or explicit treatment clear is required")
    grouped: dict[str, list[tuple[str, str, str]]] = {}
    source_cells: dict[str, str] = {}
    for raw in raw_requests:
        treatment, group, source_cell = _parse_editor_group_request(raw)
        if treatment in source_cells and source_cells[treatment] != source_cell:
            raise ValueError(
                f"Editor groups for {treatment} contain inconsistent source-cell mappings"
            )
        source_cells[treatment] = source_cell
        grouped.setdefault(treatment, []).append(group)

    clear_partitions: list[tuple[str, str]] = []
    clear_seen: set[str] = set()
    for raw in clear_requests:
        treatment, source_cell = _parse_clear_treatment_request(raw)
        if treatment in grouped or treatment in clear_seen:
            raise ValueError(
                f"{treatment} cannot be both populated and explicitly cleared"
            )
        clear_seen.add(treatment)
        clear_partitions.append((treatment, source_cell))

    programs = [
        serialize_editor_groups(
            patient_id=patient_id,
            treatment=treatment,
            groups=groups,
        )
        for treatment, groups in grouped.items()
    ]
    if not programs:
        raise ValueError(
            "CLEAR-only grouped programme is blocked until all-program-empty policy is approved"
        )
    records = expand_grouped_program(programs, source_cells=source_cells)
    _validate_grouped_slot_time_overlaps(records)
    print("\t".join(("OK", _safe(patient_id))))
    for record in records:
        print(
            "\t".join(
                (
                    "SLOT",
                    _safe(record.patient_id),
                    _safe(record.treatment),
                    _safe(record.weekday),
                    record.start_time.strftime("%H:%M"),
                    _safe(record.therapist_name or ""),
                    _safe(record.source_cell),
                )
            )
        )
    for treatment, source_cell in clear_partitions:
        print("\t".join(("CLEAR", _safe(patient_id), _safe(treatment), _safe(source_cell))))

def _parse_request(raw: str) -> AutomaticTreatmentRequest:
    fields = raw.split("|", 3)
    while len(fields) < 4:
        fields.append("")
    treatment, day_pattern, raw_time, provider = (item.strip() for item in fields)
    if not treatment:
        raise ValueError("Automatic completion request is missing treatment")
    start_time = None
    if raw_time:
        start_time = datetime.strptime(raw_time, "%H:%M").time()
    return AutomaticTreatmentRequest(
        treatment=treatment,
        day_pattern=day_pattern or None,
        provider_id=provider or None,
        start_time=start_time,
    )


def _duration_minutes(treatment: str) -> int:
    if treatment.strip().casefold() == "Ανακλινόμενο".casefold():
        return RECLINED_TREATMENT_DURATION_MINUTES
    return STANDARD_TREATMENT_DURATION_MINUTES


def _time_minutes(value: time) -> int:
    return value.hour * 60 + value.minute


def _end_time_text(start_time: time, treatment: str) -> str:
    total = _time_minutes(start_time) + _duration_minutes(treatment)
    return f"{(total // 60) % 24:02d}:{total % 60:02d}"


def _overlap(left: AutomaticTreatmentRequest, right: AutomaticTreatmentRequest) -> bool:
    if left.start_time is None or right.start_time is None:
        return False
    left_start = _time_minutes(left.start_time)
    right_start = _time_minutes(right.start_time)
    left_end = left_start + _duration_minutes(left.treatment)
    right_end = right_start + _duration_minutes(right.treatment)
    return left_start < right_end and right_start < left_end


def _request_weekdays(request: AutomaticTreatmentRequest) -> frozenset[int]:
    if not request.day_pattern:
        return frozenset()
    return frozenset(int(day) for day in parse_day_pattern(request.day_pattern))


def _program_conflicts(
    requests: list[AutomaticTreatmentRequest],
) -> list[tuple[str, AutomaticTreatmentRequest, AutomaticTreatmentRequest]]:
    conflicts: list[tuple[str, AutomaticTreatmentRequest, AutomaticTreatmentRequest]] = []
    for left_index, left in enumerate(requests):
        if left.start_time is None or not left.day_pattern:
            continue
        left_days = _request_weekdays(left)
        for right in requests[left_index + 1 :]:
            if right.start_time is None or not right.day_pattern:
                continue
            shared_days = sorted(left_days.intersection(_request_weekdays(right)))
            if not shared_days or not _overlap(left, right):
                continue
            for weekday in shared_days:
                conflicts.append((_WEEKDAY_NAMES.get(weekday, str(weekday)), left, right))
    return conflicts


def _emit_validation(patient_id: str, raw_requests: list[str]) -> None:
    if not raw_requests:
        raise ValueError("At least one selected treatment is required")
    requests = [_parse_request(raw) for raw in raw_requests]
    print("\t".join(("OK", _safe(patient_id))))
    for weekday_name, left, right in _program_conflicts(requests):
        assert left.start_time is not None
        assert right.start_time is not None
        left_range = f"{left.start_time.strftime('%H:%M')}-{_end_time_text(left.start_time, left.treatment)}"
        right_range = f"{right.start_time.strftime('%H:%M')}-{_end_time_text(right.start_time, right.treatment)}"
        message = (
            f"{weekday_name}: {left.treatment} {left_range} συγκρούεται με "
            f"{right.treatment} {right_range}."
        )
        print(
            "\t".join(
                (
                    "CONFLICT",
                    _safe(weekday_name),
                    _safe(left.treatment),
                    left.start_time.strftime("%H:%M"),
                    _safe(right.treatment),
                    right.start_time.strftime("%H:%M"),
                    _safe(message),
                )
            )
        )


def _emit_completion(workbook: Path, patient_id: str, raw_requests: list[str]) -> None:
    if not raw_requests:
        raise ValueError("At least one selected treatment is required")

    requests = [_parse_request(raw) for raw in raw_requests]
    proposal = propose_automatic_patient_schedule(
        workbook,
        patient_id=patient_id,
        requests=requests,
        anchor_date=date.today(),
    )

    print("\t".join(("OK", _safe(patient_id))))
    for item in proposal.assignments:
        print(
            "\t".join(
                (
                    "ASSIGNMENT",
                    _safe(item.treatment),
                    _safe(item.day_pattern),
                    item.start_time.strftime("%H:%M"),
                    _safe(item.therapist_id),
                    _safe(item.therapist_name),
                    str(item.workload_count),
                )
            )
        )
    for item in proposal.unresolved:
        print(
            "\t".join(
                (
                    "UNRESOLVED",
                    _safe(item.treatment),
                    _safe(item.day_pattern),
                    _safe(item.reason),
                )
            )
        )


def _emit_afternoon_state(workbook: Path, patient_id: str) -> None:
    """Separate read-only afternoon protocol, never part of morning config/save.

    Fixed PM_STATUS and PM_ROW records are not existing TREATMENT/CURRENT
    records, so the morning form cannot mistake them for morning ΦΘ entries.
    """
    state = read_afternoon_patient_form_state(workbook, patient_id=patient_id)
    print("\t".join(("PM_STATUS", "1" if state.enabled else "0",
                    _safe(afternoon_form_status(state)))))
    for weekday, clock, therapist in afternoon_form_rows(state):
        print("\t".join(("PM_ROW", _safe(weekday), _safe(clock), _safe(therapist))))


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Patient program editor runtime bridge")
    parser.add_argument("command", choices=("config-vba", "complete-vba", "validate-vba", "afternoon-state-vba", "expand-vba", "expand-editor-vba"))
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--patient-id", required=True)
    parser.add_argument("--request", action="append", default=[])
    parser.add_argument("--clear-treatment", action="append", default=[])
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        if args.command == "config-vba":
            _emit_config(args.workbook, args.patient_id)
        elif args.command == "complete-vba":
            _emit_completion(args.workbook, args.patient_id, args.request)
        elif args.command == "validate-vba":
            _emit_validation(args.patient_id, args.request)
        elif args.command == "afternoon-state-vba":
            _emit_afternoon_state(args.workbook, args.patient_id)
        elif args.command == "expand-vba":
            _emit_grouped_slots(args.patient_id, args.request)
        elif args.command == "expand-editor-vba":
            _emit_editor_grouped_slots(
                args.patient_id, args.request, args.clear_treatment
            )
        return 0
    except Exception as exc:
        print("ERROR\t" + _safe(exc))
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
