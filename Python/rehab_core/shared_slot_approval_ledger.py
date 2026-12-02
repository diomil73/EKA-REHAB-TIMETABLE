"""Pure append-only event model for recurring shared-slot approvals.

This module is deliberately storage- and Excel-independent. It does not
authenticate users itself: callers must supply the trusted approver allowlist
from an independently protected identity/authorization source.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, time
import hashlib
import json
from typing import Iterable

from .day_patterns import RehabWeekday, parse_day_pattern
from .models import BaseScheduleEntry
from .recurring_conflicts import (
    PHYSIOTHERAPIST_RESOURCE_TREATMENTS,
    _intervals_overlap,
    _provider_key,
    _treatment_duration_minutes,
)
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



def fingerprint_effective_shared_slot(
    entries: Iterable[BaseScheduleEntry],
    approval: RecurringSharedSlotApproval,
) -> str:
    """Fingerprint the authoritative effective schedule around one approved slot.

    entries must be the fully resolved all-patient schedule after the
    weekly-over-legacy overlay. This function is deterministic and read-only.
    It verifies that the exact approved member set/classes currently exist at
    the exact provider/day/start/duration, then hashes every resource-owning
    entry for that provider/day whose interval overlaps the approved interval.
    Callers must still run the recurring shared-slot validator; this digest is
    an invalidation token, not proof that the schedule is conflict-free.
    """
    if not isinstance(approval, RecurringSharedSlotApproval):
        raise SharedSlotLedgerError("A validated shared-slot approval is required")

    provider_key = _provider_key(approval.therapist_id)
    rows: list[dict[str, object]] = []
    exact_members: set[str] = set()
    exact_classes: set[str] = set()

    for entry in entries:
        if not isinstance(entry, BaseScheduleEntry):
            raise SharedSlotLedgerError("Effective schedule contains an invalid entry")
        if entry.treatment not in PHYSIOTHERAPIST_RESOURCE_TREATMENTS:
            continue
        if not entry.therapist_id or _provider_key(entry.therapist_id) != provider_key:
            continue
        try:
            weekdays = parse_day_pattern(entry.day_pattern)
        except (TypeError, ValueError) as exc:
            raise SharedSlotLedgerError("Effective schedule contains an invalid day pattern") from exc
        if approval.weekday not in weekdays:
            continue

        duration = _treatment_duration_minutes(entry.treatment)
        if not _intervals_overlap(
            approval.start_time,
            approval.duration_minutes,
            entry.start_time,
            duration,
        ):
            continue

        rows.append({
            "base_entry_id": entry.base_entry_id,
            "patient_id": entry.patient_id,
            "treatment": entry.treatment,
            "start_time": entry.start_time.isoformat(),
            "duration_minutes": duration,
            "day_pattern": tuple(sorted(day.value for day in weekdays)),
        })

        if (
            entry.start_time == approval.start_time
            and duration == approval.duration_minutes
        ):
            exact_members.add(entry.patient_id)
            exact_classes.add(entry.treatment)

    if exact_members != set(approval.patient_ids):
        raise SharedSlotLedgerError("Approval patient membership differs from effective schedule")
    if exact_classes != set(approval.treatment_classes):
        raise SharedSlotLedgerError("Approval treatment classes differ from effective schedule")

    payload = {
        "schema": "DIOMIL_SHARED_SLOT_SCHEDULE_V1",
        "provider_key": provider_key,
        "resource_role": approval.resource_role,
        "weekday": approval.weekday.value,
        "start_time": approval.start_time.isoformat(),
        "duration_minutes": approval.duration_minutes,
        "patient_ids": sorted(approval.patient_ids),
        "treatment_classes": sorted(approval.treatment_classes),
        "overlapping_resource_entries": sorted(
            rows,
            key=lambda row: (
                str(row["start_time"]),
                str(row["patient_id"]),
                str(row["base_entry_id"]),
                str(row["treatment"]),
            ),
        ),
    }
    encoded = json.dumps(
        payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return "sha256:" + hashlib.sha256(encoded).hexdigest()



EVENT_HISTORY_SCHEMA_VERSION = 1
_EVENT_HISTORY_GENESIS = "DIOMIL_SHARED_SLOT_EVENT_HISTORY_V1:GENESIS"
_EVENT_RECORD_FIELDS = frozenset({"event", "previous_hash", "event_hash"})
_EVENT_FIELDS = frozenset({
    "event_id", "event_type", "occurred_at", "approver_id",
    "schedule_fingerprint", "approval", "target_event_id",
})
_APPROVAL_FIELDS = frozenset({
    "therapist_id", "weekday", "start_time", "duration_minutes",
    "patient_ids", "treatment_classes", "decision", "provenance",
    "resource_role",
})


def _canonical_json(value: object) -> bytes:
    return json.dumps(
        value, ensure_ascii=False, sort_keys=True, separators=(",", ":"),
    ).encode("utf-8")


def _event_payload(event: SharedSlotApprovalEvent) -> dict[str, object]:
    approval_payload: dict[str, object] | None = None
    if event.approval is not None:
        approval = event.approval
        approval_payload = {
            "therapist_id": approval.therapist_id,
            "weekday": int(approval.weekday),
            "start_time": approval.start_time.isoformat(),
            "duration_minutes": approval.duration_minutes,
            "patient_ids": sorted(approval.patient_ids),
            "treatment_classes": sorted(approval.treatment_classes),
            "decision": approval.decision,
            "provenance": approval.provenance,
            "resource_role": approval.resource_role,
        }
    return {
        "event_id": event.event_id,
        "event_type": event.event_type,
        "occurred_at": event.occurred_at,
        "approver_id": event.approver_id,
        "schedule_fingerprint": event.schedule_fingerprint,
        "approval": approval_payload,
        "target_event_id": event.target_event_id,
    }


def _strict_object_pairs(pairs: list[tuple[str, object]]) -> dict[str, object]:
    result: dict[str, object] = {}
    for key, value in pairs:
        if key in result:
            raise SharedSlotLedgerError("Duplicate key in shared-slot event history")
        result[key] = value
    return result


def serialize_shared_slot_approval_events(
    events: Iterable[SharedSlotApprovalEvent],
) -> str:
    """Encode an append-only event sequence as canonical, hash-chained JSON.

    The hash chain detects edits/reordering/truncation when the trusted head
    hash is retained independently. It is not a digital signature, approver
    authentication, authorization source, or secure storage mechanism.
    """
    records: list[dict[str, object]] = []
    previous_hash = _EVENT_HISTORY_GENESIS
    seen_ids: set[str] = set()
    for event in events:
        if not isinstance(event, SharedSlotApprovalEvent):
            raise SharedSlotLedgerError("Invalid event in shared-slot history")
        event_key = event.event_id.casefold()
        if event_key in seen_ids:
            raise SharedSlotLedgerError("Duplicate shared-slot event identity")
        seen_ids.add(event_key)
        payload = _event_payload(event)
        event_hash = "sha256:" + hashlib.sha256(
            previous_hash.encode("utf-8") + b"\\n" + _canonical_json(payload)
        ).hexdigest()
        records.append({
            "event": payload,
            "previous_hash": previous_hash,
            "event_hash": event_hash,
        })
        previous_hash = event_hash

    envelope = {
        "schema_version": EVENT_HISTORY_SCHEMA_VERSION,
        "events": records,
        "head_hash": previous_hash,
    }
    return _canonical_json(envelope).decode("utf-8")


def parse_shared_slot_approval_events(serialized: str) -> tuple[SharedSlotApprovalEvent, ...]:
    """Strictly decode and verify a canonical hash-chained event history."""
    if not isinstance(serialized, str) or not serialized:
        raise SharedSlotLedgerError("Shared-slot event history must be nonempty JSON")
    try:
        envelope = json.loads(serialized, object_pairs_hook=_strict_object_pairs)
    except SharedSlotLedgerError:
        raise
    except (json.JSONDecodeError, TypeError, ValueError) as exc:
        raise SharedSlotLedgerError("Malformed shared-slot event history JSON") from exc

    if not isinstance(envelope, dict) or set(envelope) != {
        "schema_version", "events", "head_hash"
    }:
        raise SharedSlotLedgerError("Shared-slot event history envelope fields differ")
    if type(envelope["schema_version"]) is not int or envelope["schema_version"] != EVENT_HISTORY_SCHEMA_VERSION:
        raise SharedSlotLedgerError("Unsupported shared-slot event history schema")
    records = envelope["events"]
    if not isinstance(records, list):
        raise SharedSlotLedgerError("Shared-slot event history events must be a list")

    events: list[SharedSlotApprovalEvent] = []
    previous_hash = _EVENT_HISTORY_GENESIS
    seen_ids: set[str] = set()
    for record in records:
        if not isinstance(record, dict) or set(record) != _EVENT_RECORD_FIELDS:
            raise SharedSlotLedgerError("Shared-slot event record fields differ")
        payload = record["event"]
        if not isinstance(payload, dict) or set(payload) != _EVENT_FIELDS:
            raise SharedSlotLedgerError("Shared-slot event fields differ")
        if record["previous_hash"] != previous_hash:
            raise SharedSlotLedgerError("Shared-slot event hash-chain link mismatch")
        expected_hash = "sha256:" + hashlib.sha256(
            previous_hash.encode("utf-8") + b"\\n" + _canonical_json(payload)
        ).hexdigest()
        if record["event_hash"] != expected_hash:
            raise SharedSlotLedgerError("Shared-slot event hash mismatch")

        approval_data = payload["approval"]
        approval: RecurringSharedSlotApproval | None = None
        if approval_data is not None:
            if not isinstance(approval_data, dict) or set(approval_data) != _APPROVAL_FIELDS:
                raise SharedSlotLedgerError("Shared-slot approval event fields differ")
            try:
                weekday_value = approval_data["weekday"]
                if type(weekday_value) is not int:
                    raise ValueError("weekday must be an integer")
                approval = RecurringSharedSlotApproval(
                    therapist_id=approval_data["therapist_id"],
                    weekday=RehabWeekday(weekday_value),
                    start_time=time.fromisoformat(approval_data["start_time"]),
                    duration_minutes=approval_data["duration_minutes"],
                    patient_ids=frozenset(approval_data["patient_ids"]),
                    treatment_classes=frozenset(approval_data["treatment_classes"]),
                    decision=approval_data["decision"],
                    provenance=approval_data["provenance"],
                    resource_role=approval_data["resource_role"],
                )
            except (TypeError, ValueError) as exc:
                raise SharedSlotLedgerError("Invalid serialized shared-slot approval") from exc

        try:
            event = SharedSlotApprovalEvent(
                event_id=payload["event_id"],
                event_type=payload["event_type"],
                occurred_at=payload["occurred_at"],
                approver_id=payload["approver_id"],
                schedule_fingerprint=payload["schedule_fingerprint"],
                approval=approval,
                target_event_id=payload["target_event_id"],
            )
        except (TypeError, ValueError) as exc:
            raise SharedSlotLedgerError("Invalid serialized shared-slot event") from exc
        event_key = event.event_id.casefold()
        if event_key in seen_ids:
            raise SharedSlotLedgerError("Duplicate shared-slot event identity")
        seen_ids.add(event_key)
        events.append(event)
        previous_hash = expected_hash

    if envelope["head_hash"] != previous_hash:
        raise SharedSlotLedgerError("Shared-slot event history head hash mismatch")
    return tuple(events)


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
