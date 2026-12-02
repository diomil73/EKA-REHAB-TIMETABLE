"""Isolated exact-member approval review for morning recurring physiotherapy slots.

This module is a pure validation primitive. It does not read or write Excel,
persist approvals, or integrate with Patient Program / Grouped Save.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import time
from typing import Iterable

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
    resource_role: str = "PHYSIOTHERAPIST"

    def __post_init__(self) -> None:
        if (
            not isinstance(self.therapist_id, str)
            or not self.therapist_id.strip()
            or not isinstance(self.weekday, RehabWeekday)
            or not isinstance(self.start_time, time)
            or not isinstance(self.duration_minutes, int)
            or self.duration_minutes <= 0
            or not isinstance(self.patient_ids, frozenset)
            or len(self.patient_ids) < 2
            or any(not isinstance(pid, str) or not pid.strip() for pid in self.patient_ids)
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


def review_recurring_shared_slots(
    entries: Iterable[BaseScheduleEntry],
    approvals: Iterable[RecurringSharedSlotApproval] = (),
) -> RecurringSharedSlotReport:
    """Require exact member approval for same-time, same-provider shared slots.

    The default is to reject every cross-patient overlapping interval for the
    same named physiotherapist. An exception is limited to the exact patient
    set, provider identity, weekday, start time, resource role and duration.
    Staggered/partial overlaps are never authorized by a same-time approval.
    ΦΘ and Ρομποτικό reserve physiotherapist capacity; optional OT/ST/psychology
    display labels are excluded. This function performs no workbook I/O.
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

    groups: dict[tuple[str, RehabWeekday, time, int, str], set[str]] = {}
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
            key = (
                provider, day, left.start_time, left_duration, "PHYSIOTHERAPIST"
            )
            groups.setdefault(key, set()).update(
                (left.patient_id.strip(), right.patient_id.strip())
            )

    collisions = {
        key: frozenset(members)
        for key, members in groups.items() if len(members) > 1
    }
    accepted: dict[
        tuple[str, RehabWeekday, time, int, str], frozenset[str]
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
            accepted[key] = frozenset(pid.strip() for pid in approval.patient_ids)

    rejected += sum(
        members != collisions.get(key) for key, members in accepted.items()
    )
    missing = sum(
        accepted.get(key) != members for key, members in collisions.items()
    )
    report = RecurringSharedSlotReport(
        shared_slot_count=len(collisions),
        matched_approval_count=sum(
            accepted.get(key) == members for key, members in collisions.items()
        ),
        rejected_approval_count=rejected,
        unapproved_slot_count=missing,
    )
    if not report.ready:
        raise RecurringSharedSlotError(
            "SAFETY STOP: Missing, stale, duplicate or mismatched shared-slot approval"
        )
    return report
