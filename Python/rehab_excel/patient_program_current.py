"""Lossless parsing of repeated CURRENT rows from the patient-program bridge.

The legacy form used one dictionary value per treatment and silently overwrote
repeated CURRENT records. This module retains every record in arrival order.
It performs no workbook I/O.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import time, datetime


@dataclass(frozen=True)
class CurrentTreatmentRow:
    treatment: str
    day_pattern: str
    start_time: time
    therapist_name: str = ""


def parse_current_records(lines: list[str] | tuple[str, ...]) -> tuple[CurrentTreatmentRow, ...]:
    """Parse all CURRENT tab-separated records without collapsing duplicates.

    Expected bridge record:
        CURRENT<TAB>treatment<TAB>day-pattern<TAB>HH:MM<TAB>optional-name

    Repeated treatment names are expected and deliberately retained.
    """
    records: list[CurrentTreatmentRow] = []
    for line_number, raw in enumerate(lines, start=1):
        if not raw:
            continue
        fields = raw.rstrip("\r\n").split("\t")
        if not fields or fields[0] != "CURRENT":
            continue
        if len(fields) < 4:
            raise ValueError(f"CURRENT record at line {line_number} is incomplete")
        treatment, day_pattern, raw_time = (item.strip() for item in fields[1:4])
        therapist_name = fields[4].strip() if len(fields) > 4 else ""
        if not treatment or not day_pattern or not raw_time:
            raise ValueError(f"CURRENT record at line {line_number} has blank required fields")
        try:
            start_time = datetime.strptime(raw_time, "%H:%M").time()
        except ValueError as exc:
            raise ValueError(f"CURRENT record at line {line_number} has invalid time") from exc
        records.append(
            CurrentTreatmentRow(
                treatment=treatment,
                day_pattern=day_pattern,
                start_time=start_time,
                therapist_name=therapist_name,
            )
        )
    return tuple(records)
