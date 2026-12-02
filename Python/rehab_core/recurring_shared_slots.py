"""Isolated exact-member approval review for morning recurring physiotherapy slots.

Pure validation only: no Excel I/O, persistence, or Grouped Save integration.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, time
from typing import Iterable, Mapping

from .day_patterns import RehabWeekday, parse_day_pattern
from .models import BaseScheduleEntry
from .recurring_conflicts import (
    PHYSIOTHERAPIST_RESOURCE_TREATMENTS,
    _intervals_overlap,
    _provider_key,
    _treatment_duration_minutes,
)


class RecurringSharedSlotError(ValueError):
    """A recurring shared slot is missing exact, current approval."""


@dataclass(frozen=True)
class RecurringSharedSlotApproval:
    therapist_id: str
    weekday: RehabWeekday
    start_time: time
    duration_minutes: int
    patient_ids: frozenset[str] = field(repr=False)
    treatment_classes: frozenset[str] = field(default_factory=lambda: frozenset({"ΦΘ"}))
    decision: str = "APPROVED_SHARED"
    provenance: str = ""
    resource_role: str = "PHYSIOTHERAPIST"

    def __post_init__(self) -> None:
        if (
            not isinstance(self.therapist_id, str)
            or not self.therapist_id.strip()
            or not isinstance(self.weekday, RehabWeekday)
            or not isinstance(self.start_time, time)
            or type(self.duration_minutes) is not int
            or self.duration_minutes <= 0
            or not isinstance(self.patient_ids, frozenset)
            or len(self.patient_ids) < 2
            or any(
                not isinstance(pid, str) or not pid.strip() or pid != pid.strip()
                for pid in self.patient_ids
            )
            or len({pid.casefold() for pid in self.patient_ids}) != len(self.patient_ids)
            or not isinstance(self.treatment_classes, frozenset)
            or not self.treatment_classes
            or any(
                not isinstance(treatment, str)
                or treatment not in PHYSIOTHERAPIST_RESOURCE_TREATMENTS
                or treatment != treatment.strip()
                for treatment in self.treatment_classes
            )
            or self.decision != "APPROVED_SHARED"
            or not isinstance(self.provenance, str)
            or not self.provenance.strip()
            or self.provenance != self.provenance.strip()
            or self.therapist_id != self.therapist_id.strip()
            or self.resource_role != "PHYSIOTHERAPIST"
        ):
            raise RecurringSharedSlotError("Invalid recurring shared-slot approval")


@dataclass(frozen=True)
class RecurringSharedSlotReport:
    shared_slot_count: int
    matched_approval_count: int
    rejected_approval_count: int
    unapproved_slot_count: int

    @property
    def ready(self) -> bool:
        return not self.rejected_approval_count and not self.unapproved_slot_count



APPROVAL_RECORD_FIELDS = (
    "Therapist",
    "Weekday",
    "StartTime",
    "DurationMinutes",
    "PatientIDs",
    "ResourceRole",
    "TreatmentClasses",
    "Decision",
    "Provenance",
)


def _approval_time(value: object) -> time:
    if isinstance(value, time):
        if value.second or value.microsecond:
            raise RecurringSharedSlotError("Approval times must be minute-precision")
        return value
    if isinstance(value, datetime):
        if value.second or value.microsecond:
            raise RecurringSharedSlotError("Approval times must be minute-precision")
        return value.time()
    if isinstance(value, str):
        try:
            parsed = time.fromisoformat(value.strip())
            if parsed.second or parsed.microsecond:
                raise ValueError("Approval times must be minute-precision")
            return parsed
        except ValueError as exc:
            raise RecurringSharedSlotError("Invalid shared-slot approval time") from exc
    raise RecurringSharedSlotError("Invalid shared-slot approval time")


def _approval_tokens(value: object, *, field_name: str) -> frozenset[str]:
    if not isinstance(value, str) or not value.strip():
        raise RecurringSharedSlotError(f"Invalid shared-slot approval {field_name}")
    raw_tokens = tuple(value.split(";"))
    if any(not token or token != token.strip() for token in raw_tokens):
        raise RecurringSharedSlotError(f"Invalid shared-slot approval {field_name}")
    tokens = raw_tokens
    if (
        len(set(tokens)) != len(tokens)
        or len({token.casefold() for token in tokens}) != len(tokens)
    ):
        raise RecurringSharedSlotError(f"Invalid shared-slot approval {field_name}")
    return frozenset(tokens)


def parse_recurring_shared_slot_approvals(
    records: Iterable[Mapping[str, object]],
) -> tuple[RecurringSharedSlotApproval, ...]:
    """Parse canonical approval records without reading or writing a workbook.

    Each record must have exactly APPROVAL_RECORD_FIELDS. PatientIDs and
    TreatmentClasses are semicolon-separated exact sets. Blank rows are ignored;
    malformed, partial, extra-field or duplicate-token rows fail closed.
    """
    parsed: list[RecurringSharedSlotApproval] = []
    try:
        for record in records:
            if not isinstance(record, Mapping):
                raise RecurringSharedSlotError("Invalid shared-slot approval record")
            if all(value is None or str(value).strip() == "" for value in record.values()):
                continue
            if set(record) != set(APPROVAL_RECORD_FIELDS):
                raise RecurringSharedSlotError("Shared-slot approval fields differ from contract")
            weekday_value = record["Weekday"]
            if isinstance(weekday_value, RehabWeekday):
                weekday = weekday_value
            elif isinstance(weekday_value, str):
                days = parse_day_pattern(weekday_value)
                if len(days) != 1:
                    raise RecurringSharedSlotError("Approval must name exactly one weekday")
                weekday = next(iter(days))
            else:
                raise RecurringSharedSlotError("Invalid shared-slot approval weekday")
            duration = record["DurationMinutes"]
            if type(duration) is not int:
                raise RecurringSharedSlotError("Invalid shared-slot approval duration")
            patient_ids = _approval_tokens(record["PatientIDs"], field_name="PatientIDs")
            treatment_classes = _approval_tokens(
                record["TreatmentClasses"], field_name="TreatmentClasses"
            )
            parsed.append(
                RecurringSharedSlotApproval(
                    therapist_id=record["Therapist"],
                    weekday=weekday,
                    start_time=_approval_time(record["StartTime"]),
                    duration_minutes=duration,
                    patient_ids=patient_ids,
                    treatment_classes=treatment_classes,
                    decision=record["Decision"],
                    provenance=record["Provenance"],
                    resource_role=record["ResourceRole"],
                )
            )
    except RecurringSharedSlotError:
        raise
    except (AttributeError, TypeError, ValueError) as exc:
        raise RecurringSharedSlotError("Invalid shared-slot approval record") from exc
    return tuple(parsed)



def review_recurring_shared_slot_records(
    entries: Iterable[BaseScheduleEntry],
    records: Iterable[Mapping[str, object]],
) -> RecurringSharedSlotReport:
    """Parse canonical approval records and review them against effective entries."""
    approvals = parse_recurring_shared_slot_approvals(records)
    return review_recurring_shared_slots(entries, approvals)


def review_recurring_shared_slots(
    entries: Iterable[BaseScheduleEntry],
    approvals: Iterable[RecurringSharedSlotApproval] = (),
) -> RecurringSharedSlotReport:
    """Require exact member approval for same-time, same-provider shared slots.

    ΦΘ and Ρομποτικό reserve physiotherapist capacity. Optional OT/ST/psychology
    display labels are excluded. Staggered/partial overlaps are never approved.
    """
    items = tuple(
        entry for entry in entries
        if entry.treatment in PHYSIOTHERAPIST_RESOURCE_TREATMENTS
        and entry.therapist_id
        and entry.therapist_id.strip()
    )

    expanded: list[tuple[BaseScheduleEntry, RehabWeekday, int, str]] = []
    try:
        for entry in items:
            provider_key = _provider_key(entry.therapist_id)
            duration = _treatment_duration_minutes(entry.treatment)
            for weekday in parse_day_pattern(entry.day_pattern):
                expanded.append((entry, weekday, duration, provider_key))
    except (AttributeError, TypeError, ValueError) as exc:
        raise RecurringSharedSlotError("Invalid recurring schedule entry") from exc

    groups: dict[
        tuple[str, RehabWeekday, time, int, str],
        tuple[set[str], set[str]],
    ] = {}
    for index, (left, day, left_duration, provider) in enumerate(expanded):
        for right, right_day, right_duration, right_provider in expanded[index + 1:]:
            if day != right_day or provider != right_provider:
                continue
            if left.patient_id.strip() == right.patient_id.strip():
                continue
            if not _intervals_overlap(
                left.start_time, left_duration, right.start_time, right_duration
            ):
                continue
            if left.start_time != right.start_time or left_duration != right_duration:
                raise RecurringSharedSlotError(
                    "SAFETY STOP: Staggered or duration-mismatched provider overlap"
                )
            key = (provider, day, left.start_time, left_duration, "PHYSIOTHERAPIST")
            members, treatment_classes = groups.setdefault(key, (set(), set()))
            members.update((left.patient_id.strip(), right.patient_id.strip()))
            treatment_classes.update((left.treatment, right.treatment))

    collisions = {
        key: (frozenset(members), frozenset(treatment_classes))
        for key, (members, treatment_classes) in groups.items()
        if len(members) > 1
    }
    accepted: dict[
        tuple[str, RehabWeekday, time, int, str],
        tuple[frozenset[str], frozenset[str]],
    ] = {}
    rejected = 0
    for approval in approvals:
        if not isinstance(approval, RecurringSharedSlotApproval):
            rejected += 1
            continue
        key = (
            _provider_key(approval.therapist_id),
            approval.weekday,
            approval.start_time,
            approval.duration_minutes,
            approval.resource_role,
        )
        if key in accepted:
            rejected += 1
        else:
            accepted[key] = (
                frozenset(pid.strip() for pid in approval.patient_ids),
                frozenset(approval.treatment_classes),
            )

    rejected += sum(
        approval_value != collisions.get(key)
        for key, approval_value in accepted.items()
    )
    missing = sum(
        accepted.get(key) != expected
        for key, expected in collisions.items()
    )
    report = RecurringSharedSlotReport(
        shared_slot_count=len(collisions),
        matched_approval_count=sum(
            accepted.get(key) == expected for key, expected in collisions.items()
        ),
        rejected_approval_count=rejected,
        unapproved_slot_count=missing,
    )
    if not report.ready:
        raise RecurringSharedSlotError(
            "SAFETY STOP: Missing, stale, duplicate or mismatched shared-slot approval"
        )
    return report
