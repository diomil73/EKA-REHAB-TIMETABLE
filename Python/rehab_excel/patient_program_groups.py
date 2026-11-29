"""Validated grouped patient-program representation for lossless weekly storage.

This module is deliberately workbook-independent. It defines the bridge contract
between the patient-program editor and PROGRAM_WEEKLY_SLOTS. It performs no I/O.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import time
from collections.abc import Iterable

from rehab_core.programme_mapping import (
    ProgrammeMappingError,
    SourceWeeklyEntry,
    make_weekly_entries,
)


@dataclass(frozen=True)
class GroupedTreatmentProgram:
    patient_id: str
    treatment: str
    clock_groups: str
    weekday_groups: str
    therapist_groups: str = ""

    def to_weekly_entries(self, *, source_cell: str) -> tuple[SourceWeeklyEntry, ...]:
        """Expand aligned slash groups to one row per weekday/time commitment."""
        try:
            entries = make_weekly_entries(
                patient_id=self.patient_id,
                treatment=self.treatment,
                source_cell=source_cell,
                clock=self.clock_groups,
                weekdays=self.weekday_groups,
                therapist=self.therapist_groups or None,
            )
            return tuple(
                SourceWeeklyEntry(
                    item.patient_id,
                    item.treatment,
                    item.weekday,
                    item.start_time,
                    item.therapist_name or None,
                    item.source_cell,
                )
                for item in entries
            )
        except ProgrammeMappingError:
            raise
        except (TypeError, ValueError) as exc:
            raise ProgrammeMappingError("Invalid grouped treatment programme") from exc


def serialize_editor_groups(
    *,
    patient_id: str,
    treatment: str,
    groups: Iterable[tuple[str, str, str]],
) -> GroupedTreatmentProgram:
    """Serialize ordered UserForm draft groups to the existing slash-group bridge.

    Each tuple is (day_pattern, HH:MM, provider/name). Group order is retained
    exactly. Empty optional provider values retain their positional slash slot
    when another group has a name. Source-cell mapping remains a separate,
    authoritative workbook-derived input to expand_grouped_program.
    """
    normalized_patient = str(patient_id).strip()
    normalized_treatment = str(treatment).strip()
    rows = tuple(
        (
            str(days).strip(),
            str(clock).strip(),
            str(provider).strip(),
        )
        for days, clock, provider in groups
    )
    if not normalized_patient or not normalized_treatment:
        raise ProgrammeMappingError("PatientID and treatment are required")
    if not rows:
        raise ProgrammeMappingError("At least one editor group is required")
    if any(not days or not clock for days, clock, _ in rows):
        raise ProgrammeMappingError("Every editor group requires days and time")
    if any(
        any(separator in value for separator in ("/", "|", chr(9), chr(10), chr(13)))
        for days, clock, provider in rows
        for value in (days, clock, provider)
    ):
        raise ProgrammeMappingError("Editor group contains a reserved bridge separator")
    provider_values = tuple(provider for _, _, provider in rows)
    therapist_groups = (
        "/".join(provider_values) if any(provider_values) else ""
    )
    return GroupedTreatmentProgram(
        patient_id=normalized_patient,
        treatment=normalized_treatment,
        clock_groups="/".join(clock for _, clock, _ in rows),
        weekday_groups="/".join(days for days, _, _ in rows),
        therapist_groups=therapist_groups,
    )


@dataclass(frozen=True)
class WeeklySlotRecord:
    patient_id: str
    treatment: str
    weekday: str
    start_time: time
    therapist_name: str | None
    source_cell: str

    @classmethod
    def from_source(cls, item: SourceWeeklyEntry) -> "WeeklySlotRecord":
        return cls(
            patient_id=item.patient_id,
            treatment=item.treatment,
            weekday=item.weekday,
            start_time=item.start_time,
            therapist_name=item.therapist_name,
            source_cell=item.source_cell,
        )

    def as_sheet_row(self) -> tuple[object, ...]:
        """Return fields in the authoritative PROGRAM_WEEKLY_SLOTS header order."""
        return (
            self.patient_id,
            self.treatment,
            self.weekday,
            self.start_time,
            self.therapist_name,
            self.source_cell,
        )


def expand_grouped_program(
    programs: tuple[GroupedTreatmentProgram, ...] | list[GroupedTreatmentProgram],
    *,
    source_cells: dict[str, str],
) -> tuple[WeeklySlotRecord, ...]:
    """Validate and expand a patient's complete grouped draft deterministically.

    source_cells maps normalized treatment names to their PATIENT_PLANNER source
    cell address. Every treatment must be mapped; duplicate weekday/time rows
    and cross-treatment collisions fail closed through the shared parser.
    """
    records: list[WeeklySlotRecord] = []
    seen_treatments: set[tuple[str, str]] = set()
    for program in programs:
        key = (program.patient_id.strip().casefold(), program.treatment.strip().casefold())
        if key in seen_treatments:
            raise ProgrammeMappingError("Duplicate treatment in grouped programme")
        seen_treatments.add(key)
        source_cell = source_cells.get(program.treatment)
        if not source_cell:
            raise ProgrammeMappingError(
                f"Missing legacy source-cell mapping for {program.treatment}"
            )
        records.extend(
            WeeklySlotRecord.from_source(item)
            for item in program.to_weekly_entries(source_cell=source_cell)
        )

    # Reuse the authoritative consistency validator on the full expanded set.
    from rehab_core.programme_mapping import validate_weekly_entry_consistency

    validate_weekly_entry_consistency(
        tuple(
            SourceWeeklyEntry(
                item.patient_id, item.treatment, item.weekday, item.start_time,
                item.therapist_name, item.source_cell,
            )
            for item in records
        )
    )
    return tuple(records)
