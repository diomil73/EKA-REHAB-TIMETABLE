"""Pure append-only event model for recurring shared-slot approvals.

This module is deliberately storage- and Excel-independent. It does not
authenticate users itself: callers must supply the trusted approver allowlist
from an independently protected identity/authorization source.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Iterable

from .recurring_shared_slots import RecurringSharedSlotApproval


class SharedSlotLedgerError(ValueError):
    """Approval event history is invalid or cannot be resolved safely."""


@dataclass(frozen=True)
class SharedSlotApprovalEvent:
    event_id: str
    event_type: str
    occurred_at: str
    approver_id: str
    schedule_fingerprint: str
    approval: RecurringSharedSlotApproval | None = None
    target_event_id: str | None = None

    def __post_init__(self) -> None:
        if (
            not isinstance(self.event_id, str) or not self.event_id.strip()
            or self.event_id != self.event_id.strip()
            or not isinstance(self.event_type, str)
            or self.event_type not in ("APPROVE", "REVOKE")
            or not isinstance(self.approver_id, str) or not self.approver_id.strip()
            or self.approver_id != self.approver_id.strip()
            or not isinstance(self.schedule_fingerprint, str)
            or not self.schedule_fingerprint.strip()
            or self.schedule_fingerprint != self.schedule_fingerprint.strip()
        ):
            raise SharedSlotLedgerError("Invalid shared-slot approval event")
        if not isinstance(self.occurred_at, str):
            raise SharedSlotLedgerError("Invalid shared-slot event timestamp")
        try:
            parsed = datetime.fromisoformat(self.occurred_at)
        except ValueError as exc:
            raise SharedSlotLedgerError("Invalid shared-slot event timestamp") from exc
        if parsed.tzinfo is None or parsed.utcoffset() is None:
            raise SharedSlotLedgerError("Shared-slot event timestamp must include timezone")
        if self.event_type == "APPROVE":
            if not isinstance(self.approval, RecurringSharedSlotApproval) or self.target_event_id is not None:
                raise SharedSlotLedgerError("APPROVE event requires one approval and no target")
        elif (
            self.approval is not None
            or not isinstance(self.target_event_id, str)
            or not self.target_event_id.strip()
            or self.target_event_id != self.target_event_id.strip()
        ):
            raise SharedSlotLedgerError("REVOKE event requires a target and no approval")


@dataclass(frozen=True)
class SharedSlotApprovalLedgerReport:
    active_approvals: tuple[RecurringSharedSlotApproval, ...]
    active_event_ids: tuple[str, ...]
    revoked_event_ids: tuple[str, ...]


def _event_time(event: SharedSlotApprovalEvent) -> datetime:
    return datetime.fromisoformat(event.occurred_at)


def resolve_active_shared_slot_approvals(
    events: Iterable[SharedSlotApprovalEvent],
    *,
    authorized_approver_ids: frozenset[str],
    current_schedule_fingerprint: str,
) -> SharedSlotApprovalLedgerReport:
    """Resolve current approvals from append-only events, failing closed.

    The allowlist is supplied by the caller and must come from a trusted
    authorization source. The free-text approval Provenance field is never
    treated as proof of identity. Event order must be chronological. Revocation
    changes state but never removes the original approval event from history.
    """
    if (
        not isinstance(authorized_approver_ids, frozenset)
        or not authorized_approver_ids
        or any(
            not isinstance(value, str) or not value.strip()
            or value != value.strip()
            for value in authorized_approver_ids
        )
        or not isinstance(current_schedule_fingerprint, str)
        or not current_schedule_fingerprint.strip()
        or current_schedule_fingerprint != current_schedule_fingerprint.strip()
    ):
        raise SharedSlotLedgerError("Trusted approver allowlist and current fingerprint are required")

    seen_ids: set[str] = set()
    approval_events: dict[str, SharedSlotApprovalEvent] = {}
    revoked: set[str] = set()
    last_time: datetime | None = None

    for event in events:
        if not isinstance(event, SharedSlotApprovalEvent):
            raise SharedSlotLedgerError("Invalid event in shared-slot history")
        event_key = event.event_id.casefold()
        if event_key in seen_ids:
            raise SharedSlotLedgerError("Duplicate shared-slot event identity")
        seen_ids.add(event_key)

        if event.approver_id not in authorized_approver_ids:
            raise SharedSlotLedgerError("Shared-slot event has no authorized approver")

        occurred = _event_time(event)
        if last_time is not None and occurred < last_time:
            raise SharedSlotLedgerError("Shared-slot event history is not chronological")
        last_time = occurred

        if event.event_type == "APPROVE":
            if event.schedule_fingerprint != current_schedule_fingerprint:
                raise SharedSlotLedgerError("Stale shared-slot approval fingerprint")
            approval_events[event_key] = event
            continue

        target = event.target_event_id
        target_key = target.casefold()
        original = approval_events.get(target_key)
        if original is None or target_key in revoked:
            raise SharedSlotLedgerError("Revocation target is missing or already revoked")
        if event.approver_id != original.approver_id:
            raise SharedSlotLedgerError("Only the original approver may revoke this approval")
        if event.schedule_fingerprint != original.schedule_fingerprint:
            raise SharedSlotLedgerError("Revocation fingerprint differs from approval")
        revoked.add(target_key)

    active = [
        (event.event_id, event.approval)
        for event_id, event in approval_events.items()
        if event_id not in revoked
        for event in (approval_events[event_id],)
    ]
    keys: set[tuple[object, ...]] = set()
    for _, approval in active:
        assert approval is not None
        key = (
            approval.therapist_id.casefold(),
            approval.weekday,
            approval.start_time,
            approval.duration_minutes,
            approval.resource_role,
            approval.patient_ids,
            approval.treatment_classes,
        )
        if key in keys:
            raise SharedSlotLedgerError("Duplicate active shared-slot approval")
        keys.add(key)

    return SharedSlotApprovalLedgerReport(
        active_approvals=tuple(approval for _, approval in active if approval is not None),
        active_event_ids=tuple(event_id for event_id, _ in active),
        revoked_event_ids=tuple(sorted(
            event.event_id
            for event in approval_events.values()
            if event.event_id.casefold() in revoked
        )),
    )
