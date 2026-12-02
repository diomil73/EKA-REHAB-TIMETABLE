from __future__ import annotations

from dataclasses import dataclass
from datetime import time
from typing import Iterable

from .day_patterns import patterns_overlap
from .models import BaseScheduleEntry, Patient


# Only these treatments reserve physiotherapist capacity in the recurring
# schedule. Optional OT/ST/psychologist labels are display metadata here.
PHYSIOTHERAPIST_RESOURCE_TREATMENTS = frozenset({"ΦΘ", "Ρομποτικό"})


@dataclass(frozen=True)
class RecurringTherapistConflict:
    therapist_id: str
    start_time: time
    existing_patient_id: str
    existing_patient_name: str
    new_patient_id: str
    new_patient_name: str
    existing_day_pattern: str
    new_day_pattern: str
    existing_base_entry_id: str


def _provider_key(value: str | None) -> str:
    text = (value or "").strip().casefold()
    replacements = {
        "ά": "α",
        "έ": "ε",
        "ή": "η",
        "ί": "ι",
        "ϊ": "ι",
        "ΐ": "ι",
        "ό": "ο",
        "ύ": "υ",
        "ϋ": "υ",
        "ΰ": "υ",
        "ώ": "ω",
        "ς": "σ",
        ".": "",
        " ": "",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    return text


def find_recurring_therapist_conflicts(
    *,
    patient_id: str,
    therapist_id: str | None,
    start_time: time,
    day_pattern: str,
    existing_entries: Iterable[BaseScheduleEntry],
    patients: Iterable[Patient] = (),
    ignore_base_entry_id: str | None = None,
) -> tuple[RecurringTherapistConflict, ...]:
    """Find recurring double bookings for one therapist/time/day-pattern request.

    Workbook therapist labels are normalized with the same accent/spacing rules
    used by the native THERAPIST_DAILY mapping. This prevents a visible slot from
    being treated as a different provider merely because one source contains an
    accent, period or spacing variation.
    """

    provider = (therapist_id or "").strip()
    provider_key = _provider_key(provider)
    if not provider_key:
        return ()

    patient_key = patient_id.strip()
    patient_names = {
        patient.patient_id: patient.display_name
        for patient in patients
    }
    new_patient_name = patient_names.get(patient_key, patient_key)

    conflicts: list[RecurringTherapistConflict] = []
    for entry in existing_entries:
        if ignore_base_entry_id and entry.base_entry_id == ignore_base_entry_id:
            continue
        if entry.treatment not in PHYSIOTHERAPIST_RESOURCE_TREATMENTS:
            continue
        if not entry.therapist_id:
            continue
        if _provider_key(entry.therapist_id) != provider_key:
            continue
        if entry.start_time != start_time:
            continue
        if not patterns_overlap(day_pattern, entry.day_pattern):
            continue

        conflicts.append(
            RecurringTherapistConflict(
                therapist_id=provider,
                start_time=start_time,
                existing_patient_id=entry.patient_id,
                existing_patient_name=patient_names.get(entry.patient_id, entry.patient_id),
                new_patient_id=patient_key,
                new_patient_name=new_patient_name,
                existing_day_pattern=entry.day_pattern,
                new_day_pattern=day_pattern,
                existing_base_entry_id=entry.base_entry_id,
            )
        )

    return tuple(
        sorted(
            conflicts,
            key=lambda item: (
                item.start_time,
                item.existing_patient_name.casefold(),
                item.existing_patient_id,
                item.existing_base_entry_id,
            ),
        )
    )


def _treatment_duration_minutes(treatment: str) -> int:
    """Return the established recurring appointment duration for a treatment."""
    if treatment.strip().casefold() == "Ανακλινόμενο".casefold():
        return 30
    return 45


def _intervals_overlap(
    first_start: time,
    first_duration_minutes: int,
    second_start: time,
    second_duration_minutes: int,
) -> bool:
    first_start_minutes = first_start.hour * 60 + first_start.minute
    second_start_minutes = second_start.hour * 60 + second_start.minute
    first_end_minutes = first_start_minutes + first_duration_minutes
    second_end_minutes = second_start_minutes + second_duration_minutes
    return (
        first_start_minutes < second_end_minutes
        and second_start_minutes < first_end_minutes
    )


def find_recurring_therapist_interval_conflicts(
    *,
    patient_id: str,
    therapist_id: str | None,
    start_time: time,
    duration_minutes: int,
    day_pattern: str,
    existing_entries: Iterable[BaseScheduleEntry],
    patients: Iterable[Patient] = (),
    ignore_base_entry_id: str | None = None,
) -> tuple[RecurringTherapistConflict, ...]:
    """Find cross-patient recurring therapist conflicts using appointment intervals.

    Unlike the legacy exact-start-time helper, this function detects partial
    interval overlaps (for example 09:00-09:45 against 09:30-10:15).
    Only ΦΘ and Ρομποτικό entries reserve physiotherapist capacity; optional
    occupational, speech and psychology labels are not treated as this resource.
    It is an isolated validation primitive; callers must supply the effective
    all-patient schedule and an approved shared-slot policy before integration.
    """
    provider = (therapist_id or "").strip()
    provider_key = _provider_key(provider)
    if not provider_key:
        return ()
    if duration_minutes <= 0:
        raise ValueError("Appointment duration must be positive")

    patient_key = patient_id.strip()
    patient_names = {
        patient.patient_id: patient.display_name
        for patient in patients
    }
    new_patient_name = patient_names.get(patient_key, patient_key)
    conflicts: list[RecurringTherapistConflict] = []

    for entry in existing_entries:
        if ignore_base_entry_id and entry.base_entry_id == ignore_base_entry_id:
            continue
        if entry.patient_id.strip() == patient_key:
            continue
        if entry.treatment not in PHYSIOTHERAPIST_RESOURCE_TREATMENTS:
            continue
        if not entry.therapist_id:
            continue
        if _provider_key(entry.therapist_id) != provider_key:
            continue
        if not patterns_overlap(day_pattern, entry.day_pattern):
            continue

        existing_duration = _treatment_duration_minutes(entry.treatment)
        if not _intervals_overlap(
            start_time,
            duration_minutes,
            entry.start_time,
            existing_duration,
        ):
            continue

        conflicts.append(
            RecurringTherapistConflict(
                therapist_id=provider,
                start_time=entry.start_time,
                existing_patient_id=entry.patient_id,
                existing_patient_name=patient_names.get(
                    entry.patient_id, entry.patient_id
                ),
                new_patient_id=patient_key,
                new_patient_name=new_patient_name,
                existing_day_pattern=entry.day_pattern,
                new_day_pattern=day_pattern,
                existing_base_entry_id=entry.base_entry_id,
            )
        )

    return tuple(
        sorted(
            conflicts,
            key=lambda item: (
                item.start_time,
                item.existing_patient_name.casefold(),
                item.existing_patient_id,
                item.existing_base_entry_id,
            ),
        )
    )
