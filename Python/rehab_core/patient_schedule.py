from __future__ import annotations

from dataclasses import replace
from datetime import date, time
from typing import Iterable

from .base_schedule import pattern_applies_on_date
from .day_patterns import RehabWeekday, parse_day_pattern
from .models import BaseScheduleEntry, Session
from .replacement_options import ReplacementProviderOption, order_timeslots_by_preference


# Only these specialties have provider-owned operational Session records.
# Optional display names on every other specialty must not erase patient occupancy.
_PROVIDER_OWNED_TREATMENTS = frozenset({"φθ", "ρομποτικό"})
_RECLINED_TREATMENTS = frozenset({"ανακλινόμενο"})
_STANDARD_DURATION_MINUTES = 45
_RECLINED_DURATION_MINUTES = 30


def _is_provider_owned_treatment(treatment: str) -> bool:
    return treatment.strip().casefold() in _PROVIDER_OWNED_TREATMENTS


def _duration_minutes(treatment: str | None) -> int:
    """Return the established duration for a patient appointment."""
    if treatment and treatment.strip().casefold() in _RECLINED_TREATMENTS:
        return _RECLINED_DURATION_MINUTES
    return _STANDARD_DURATION_MINUTES


def _intervals_overlap(
    left_start: time,
    left_duration: int,
    right_start: time,
    right_duration: int,
) -> bool:
    """Compare same-day appointment intervals; touching endpoints are allowed."""
    left_minute = left_start.hour * 60 + left_start.minute
    right_minute = right_start.hour * 60 + right_start.minute
    return (
        left_minute < right_minute + right_duration
        and right_minute < left_minute + left_duration
    )


def recurring_patient_conflict_ids(
    *,
    entries: Iterable[BaseScheduleEntry],
    patient_id: str,
    proposed_day_pattern: str,
    proposed_time: time,
    source_entry_id: str | None = None,
) -> dict[RehabWeekday, tuple[str, ...]]:
    """Return recurring patient conflicts across every proposed weekday.

    This is intentionally specialty-agnostic. Any other treatment for the same
    patient at the same weekday/time is a collision, regardless of whether the
    other treatment has a named provider in PATIENT_PLANNER.
    """

    proposed_days = parse_day_pattern(proposed_day_pattern)
    conflicts: dict[RehabWeekday, list[str]] = {
        weekday: [] for weekday in proposed_days
    }
    for entry in entries:
        if entry.base_entry_id == source_entry_id:
            continue
        if entry.patient_id != patient_id or entry.start_time != proposed_time:
            continue
        active_days = parse_day_pattern(entry.day_pattern)
        for weekday in proposed_days & active_days:
            conflicts[weekday].append(entry.base_entry_id)
    return {
        weekday: tuple(sorted(ids))
        for weekday, ids in conflicts.items()
    }


def nonprovider_patient_conflicts_on_date(
    *,
    entries: Iterable[BaseScheduleEntry],
    patient_id: str,
    target_date: date,
    target_time: time,
    target_treatment: str = "ΦΘ",
) -> tuple[BaseScheduleEntry, ...]:
    """Return non-provider specialty commitments blocking one patient slot.

    Provider-owned sessions (ΦΘ/Ρομποτικό) are represented by the operational
    Session list and handled by the existing availability engine. Every other
    specialty is a patient-time commitment, whether its optional display-name
    field is blank or populated. Provider-name presence must never decide whether
    Εργο, Λογο, Ψυχ, ΕΦΑ, Πισίνα or Ανακλινόμενο occupies the patient's time.
    """

    return tuple(
        entry
        for entry in entries
        if not _is_provider_owned_treatment(entry.treatment)
        and entry.patient_id == patient_id
        and _intervals_overlap(
            target_time, _duration_minutes(target_treatment),
            entry.start_time, _duration_minutes(entry.treatment),
        )
        and pattern_applies_on_date(entry.day_pattern, target_date)
    )


def filter_replacement_options_for_patient_schedule(
    options: Iterable[ReplacementProviderOption],
    *,
    target_session: Session,
    base_entries: Iterable[BaseScheduleEntry],
) -> list[ReplacementProviderOption]:
    """Remove times blocked by another specialty for the same patient."""

    entries = tuple(base_entries)
    if not entries:
        return list(options)

    filtered: list[ReplacementProviderOption] = []
    for option in options:
        allowed = tuple(
            slot
            for slot in option.available_timeslots
            if not nonprovider_patient_conflicts_on_date(
                entries=entries,
                patient_id=target_session.patient_id,
                target_date=target_session.session_date,
                target_time=slot,
                target_treatment=target_session.treatment or "ΦΘ",
            )
        )
        if not allowed:
            continue
        ordered = order_timeslots_by_preference(allowed, option.requested_time)
        filtered.append(
            replace(
                option,
                recommended_time=ordered[0],
                exact_time_available=option.requested_time in ordered,
                available_timeslots=ordered,
            )
        )
    return filtered


def validate_patient_cross_specialty_time(
    *,
    patient_id: str,
    target_date: date,
    target_time: time,
    base_entries: Iterable[BaseScheduleEntry],
    target_treatment: str = "ΦΘ",
) -> None:
    """Hard safety gate before accepting a replacement at one time."""

    conflicts = nonprovider_patient_conflicts_on_date(
        entries=base_entries,
        patient_id=patient_id,
        target_date=target_date,
        target_time=target_time,
        target_treatment=target_treatment,
    )
    if conflicts:
        treatments = ", ".join(sorted({entry.treatment for entry in conflicts}))
        raise ValueError(
            "Patient has another specialty at selected time: " + treatments
        )


def daily_recurring_patient_conflicts(
    *,
    entries: Iterable[BaseScheduleEntry],
    patient_id: str,
    target_date: date,
    target_time: time,
    target_base_entry_id: str | None = None,
    target_treatment: str = "ΦΘ",
) -> tuple[BaseScheduleEntry, ...]:
    """Check actual weekday-specific patient slots before a daily replacement.

    Unlike the legacy nonprovider-only filter, this catches all specialties;
    the appointment being replaced is excluded by its *exact base entry ID*.
    The caller must pass the full effective weekly schedule (including granular
    PROGRAM_WEEKLY_SLOTS and outpatient recurrent commitments), not the single
    old PATIENT_PLANNER clock. This pure check does not alter historical sessions.
    """
    if not patient_id:
        raise ValueError("PatientID is required")
    return tuple(
        entry for entry in entries
        if entry.patient_id == patient_id
        and entry.base_entry_id != target_base_entry_id
        and _intervals_overlap(
            target_time, _duration_minutes(target_treatment),
            entry.start_time, _duration_minutes(entry.treatment),
        )
        and pattern_applies_on_date(entry.day_pattern, target_date)
    )


def validate_daily_replacement_patient_slot(
    *,
    entries: Iterable[BaseScheduleEntry],
    target_session: Session,
    replacement_time: time,
) -> None:
    """Fail closed if the exact day's alternative slot belongs to another treatment."""
    base_id = target_session.session_id.rsplit("@", 1)[0]
    conflicts = daily_recurring_patient_conflicts(
        entries=entries,
        patient_id=target_session.patient_id,
        target_date=target_session.session_date,
        target_time=replacement_time,
        target_base_entry_id=base_id,
        target_treatment=target_session.treatment or "ΦΘ",
    )
    if conflicts:
        raise ValueError(
            "Patient slot blocked on replacement date by another treatment"
        )
