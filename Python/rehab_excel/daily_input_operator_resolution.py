"""Canonical evidence artifact for the explicit DAILY_INPUT operator decision.

This artifact is deliberately separate from DailyInputOperation.operator_resolution.
The lifecycle enum is not proof that an operator reviewed the pending targets.
The builder therefore requires an explicit decision-record ID, resolution mode,
and exact target-session set, all bound to the prior pending inventory digest.
The self-digest and reader prove integrity/canonical encoding only, not actor
identity or trusted attestation, and do not authorize a journal append or Apply.
"""
from __future__ import annotations

from dataclasses import asdict, dataclass
from datetime import date
from hashlib import sha256
import json
import os
from pathlib import Path
import re

from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from .daily_input_pending_decision_inventory import (
    PendingDecisionInventory,
    PendingDecisionInventoryError,
    validate_pending_decision_inventory,
)
from .daily_input_phase_evidence import (
    EvidenceKind,
    PhaseEvidenceContractError,
    required_evidence_for_transition,
)


SCHEMA = "diomil-operator-resolution-v1"
_ALLOWED_MODES = frozenset({"automatic_accepted", "manual_completed"})
_HEX = re.compile(r"^[0-9a-f]{64}$")
_ID = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._:-]{0,127}$")


class OperatorResolutionError(ValueError):
    """Operator-resolution evidence is incomplete, inconsistent or unsafe."""


@dataclass(frozen=True)
class OperatorResolutionRecord:
    schema: str
    decision_record_id: str
    operation_id: str
    operation_source_sha256: str
    service_date: str
    pending_inventory_sha256: str
    resolution_mode: str
    target_session_ids: tuple[str, ...]
    record_sha256: str

    def unsigned_dict(self) -> dict:
        value = asdict(self)
        value.pop("record_sha256")
        value["target_session_ids"] = list(self.target_session_ids)
        return value

    def to_dict(self) -> dict:
        value = self.unsigned_dict()
        value["record_sha256"] = self.record_sha256
        return value

    def to_json(self) -> str:
        return _canonical_json(self.to_dict())


@dataclass(frozen=True)
class OperatorResolutionArtifact:
    artifact_locator: str
    artifact_sha256: str
    byte_count: int


def _canonical_json(value: dict) -> str:
    return json.dumps(
        value, ensure_ascii=True, allow_nan=False,
        sort_keys=True, separators=(",", ":"),
    )


def build_operator_resolution_record(
    previous_operation: DailyInputOperation,
    operation: DailyInputOperation,
    pending_inventory: PendingDecisionInventory,
    *,
    decision_record_id: str,
    resolution_mode: str,
    target_session_ids: tuple[str, ...],
) -> OperatorResolutionRecord:
    """Build explicit decision evidence; never infer it from the lifecycle enum.

    The caller must supply the decision-record identity, chosen resolution mode,
    and the complete target set. These are cross-checked against the exact
    PENDING_OPERATOR_DECISION inventory and the legal REPLACEMENTS_RESOLVED
    transition. This is an integrity artifact, not an authenticated signature.
    """
    if (type(previous_operation) is not DailyInputOperation
            or type(operation) is not DailyInputOperation
            or type(pending_inventory) is not PendingDecisionInventory):
        raise OperatorResolutionError("Exact operation and pending inventory types required")
    try:
        obligations = required_evidence_for_transition(previous_operation, operation)
        validate_pending_decision_inventory(pending_inventory)
    except (PhaseEvidenceContractError, PendingDecisionInventoryError) as exc:
        raise OperatorResolutionError("Operation transition or pending inventory is invalid") from exc

    if (previous_operation.phase != DailyInputOperationPhase.PENDING_OPERATOR_DECISION
            or operation.phase != DailyInputOperationPhase.REPLACEMENTS_RESOLVED
            or obligations != (
                EvidenceKind.OPERATOR_RESOLUTION,
                EvidenceKind.REPLACEMENTS_REOPEN,
            )):
        raise OperatorResolutionError(
            "Expected PENDING_OPERATOR_DECISION to REPLACEMENTS_RESOLVED transition"
        )
    if (pending_inventory.operation_id != previous_operation.operation_id
            or pending_inventory.operation_source_sha256 != previous_operation.source_sha256
            or pending_inventory.service_date != previous_operation.service_date):
        raise OperatorResolutionError("Pending inventory does not bind to prior operation")
    if (operation.operation_id != pending_inventory.operation_id
            or operation.source_sha256 != pending_inventory.operation_source_sha256
            or operation.service_date != pending_inventory.service_date):
        raise OperatorResolutionError("Resolved operation differs from pending inventory")
    if (type(decision_record_id) is not str or not _ID.fullmatch(decision_record_id)
            or type(resolution_mode) is not str
            or resolution_mode not in _ALLOWED_MODES
            or resolution_mode != operation.operator_resolution):
        raise OperatorResolutionError("Explicit decision identity or resolution mode is invalid")
    if type(target_session_ids) is not tuple or not target_session_ids:
        raise OperatorResolutionError("Explicit non-empty target-session tuple is required")
    if any(type(item) is not str or not item.strip() or item != item.strip()
           or len(item) > 256 or any(ord(char) < 33 or ord(char) == 127 for char in item)
           for item in target_session_ids):
        raise OperatorResolutionError("Decision target-session identity is invalid")
    if len(set(target_session_ids)) != len(target_session_ids):
        raise OperatorResolutionError("Decision target-session set contains duplicates")

    expected_targets = {item.session_id for item in pending_inventory.targets}
    supplied_targets = set(target_session_ids)
    if supplied_targets != expected_targets:
        raise OperatorResolutionError("Decision target-session set differs from pending inventory")

    unsigned = {
        "schema": SCHEMA,
        "decision_record_id": decision_record_id,
        "operation_id": operation.operation_id,
        "operation_source_sha256": operation.source_sha256,
        "service_date": operation.service_date,
        "pending_inventory_sha256": pending_inventory.inventory_sha256,
        "resolution_mode": resolution_mode,
        "target_session_ids": sorted(supplied_targets),
    }
    digest = sha256(_canonical_json(unsigned).encode("ascii")).hexdigest()
    return OperatorResolutionRecord(
        schema=SCHEMA,
        decision_record_id=decision_record_id,
        operation_id=operation.operation_id,
        operation_source_sha256=operation.source_sha256,
        service_date=operation.service_date,
        pending_inventory_sha256=pending_inventory.inventory_sha256,
        resolution_mode=resolution_mode,
        target_session_ids=tuple(sorted(supplied_targets)),
        record_sha256=digest,
    )


def validate_operator_resolution_binding(
    record: OperatorResolutionRecord,
    previous_operation: DailyInputOperation,
    operation: DailyInputOperation,
    pending_inventory: PendingDecisionInventory,
) -> None:
    """Verify that a reopened record binds to this exact operation and inventory.

    This checks the explicit decision artifact against the legal transition and
    exact pending target inventory. It still does not authenticate the actor or
    provide trusted verifier attestation.
    """
    validate_operator_resolution_record(record)
    expected = build_operator_resolution_record(
        previous_operation,
        operation,
        pending_inventory,
        decision_record_id=record.decision_record_id,
        resolution_mode=record.resolution_mode,
        target_session_ids=record.target_session_ids,
    )
    if record != expected:
        raise OperatorResolutionError(
            "Operator-resolution record does not bind to exact operation and pending inventory"
        )


def validate_operator_resolution_record(record: OperatorResolutionRecord) -> None:
    """Validate a caller-constructed record and its self-digest."""
    if type(record) is not OperatorResolutionRecord or record.schema != SCHEMA:
        raise OperatorResolutionError("Exact supported operator-resolution record required")
    if (type(record.decision_record_id) is not str or not _ID.fullmatch(record.decision_record_id)
            or type(record.operation_id) is not str or not _ID.fullmatch(record.operation_id)
            or type(record.service_date) is not str or not record.service_date.strip()
            or type(record.resolution_mode) is not str
            or record.resolution_mode not in _ALLOWED_MODES):
        raise OperatorResolutionError("Operator-resolution identity or mode is invalid")
    try:
        if date.fromisoformat(record.service_date).isoformat() != record.service_date:
            raise ValueError("non-canonical date")
    except ValueError as exc:
        raise OperatorResolutionError("Operator-resolution service date is invalid") from exc
    for value in (
        record.operation_source_sha256,
        record.pending_inventory_sha256,
        record.record_sha256,
    ):
        if type(value) is not str or not _HEX.fullmatch(value):
            raise OperatorResolutionError("Operator-resolution digest is invalid")
    if type(record.target_session_ids) is not tuple or not record.target_session_ids:
        raise OperatorResolutionError("Operator-resolution target set is empty or mutable")
    if (any(type(item) is not str or not item.strip() or item != item.strip()
                or len(item) > 256 or any(ord(char) < 33 or ord(char) == 127 for char in item)
                for item in record.target_session_ids)
            or tuple(sorted(set(record.target_session_ids))) != record.target_session_ids):
        raise OperatorResolutionError("Operator-resolution target set is invalid or non-canonical")
    expected = sha256(_canonical_json(record.unsigned_dict()).encode("ascii")).hexdigest()
    if record.record_sha256 != expected:
        raise OperatorResolutionError("Operator-resolution record digest mismatch")


def decode_operator_resolution_record(value: str | bytes | dict) -> OperatorResolutionRecord:
    """Decode strict canonical JSON and verify integrity, not authenticity."""
    try:
        if isinstance(value, bytes):
            value = value.decode("utf-8")
        data = json.loads(value) if isinstance(value, str) else value
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise OperatorResolutionError("Operator-resolution JSON is invalid") from exc
    fields = {
        "schema", "decision_record_id", "operation_id", "operation_source_sha256",
        "service_date", "pending_inventory_sha256", "resolution_mode",
        "target_session_ids", "record_sha256",
    }
    if (type(data) is not dict or set(data) != fields
            or type(data.get("target_session_ids")) is not list):
        raise OperatorResolutionError("Operator-resolution fields missing or unexpected")
    normalized = dict(data)
    normalized["target_session_ids"] = tuple(normalized["target_session_ids"])
    try:
        record = OperatorResolutionRecord(**normalized)
    except TypeError as exc:
        raise OperatorResolutionError("Operator-resolution fields have invalid types") from exc
    validate_operator_resolution_record(record)
    if isinstance(value, str) and record.to_json() != value:
        raise OperatorResolutionError("Operator-resolution JSON is not canonical")
    return record


def write_operator_resolution_artifact(
    record: OperatorResolutionRecord,
    *,
    evidence_root: str | Path,
    artifact_path: str | Path,
) -> OperatorResolutionArtifact:
    """Write canonical record bytes once, exclusively, beneath evidence_root."""
    validate_operator_resolution_record(record)
    try:
        root = Path(evidence_root).resolve(strict=True)
        parent = Path(artifact_path).parent.resolve(strict=True)
        name = Path(artifact_path).name
        if not root.is_dir() or not name or name in {".", ".."}:
            raise OperatorResolutionError("Invalid evidence root or artifact filename")
        locator_parent = parent.relative_to(root)
        locator = (locator_parent / name).as_posix()
        if locator in {"", "."} or any(part in {"", ".", ".."} for part in Path(locator).parts):
            raise OperatorResolutionError("Unsafe operator-resolution artifact locator")
        output = parent / name
    except OperatorResolutionError:
        raise
    except (OSError, ValueError) as exc:
        raise OperatorResolutionError("Operator-resolution artifact escapes evidence root") from exc

    payload = record.to_json().encode("utf-8")
    digest = sha256(payload).hexdigest()
    created = False
    try:
        with output.open("xb") as handle:
            created = True
            handle.write(payload)
            handle.flush()
            os.fsync(handle.fileno())
    except FileExistsError as exc:
        raise OperatorResolutionError("Operator-resolution artifact already exists") from exc
    except OSError as exc:
        if created:
            output.unlink(missing_ok=True)
        raise OperatorResolutionError("Could not persist operator-resolution artifact") from exc
    return OperatorResolutionArtifact(locator, digest, len(payload))


def read_operator_resolution_artifact(
    *,
    evidence_root: str | Path,
    artifact_path: str | Path,
) -> tuple[OperatorResolutionRecord, OperatorResolutionArtifact]:
    """Read exact canonical bytes beneath evidence_root and verify the record digest."""
    try:
        root = Path(evidence_root).resolve(strict=True)
        candidate = Path(artifact_path).resolve(strict=True)
        locator = candidate.relative_to(root).as_posix()
    except (OSError, ValueError) as exc:
        raise OperatorResolutionError(
            "Operator-resolution artifact missing or escapes evidence root"
        ) from exc
    if not root.is_dir() or not locator or locator == "." or not candidate.is_file():
        raise OperatorResolutionError("Operator-resolution artifact is not a regular file under evidence root")
    try:
        payload = candidate.read_bytes()
        record = decode_operator_resolution_record(payload)
        if record.to_json().encode("utf-8") != payload:
            raise OperatorResolutionError("Operator-resolution artifact bytes are not canonical")
    except OSError as exc:
        raise OperatorResolutionError("Operator-resolution artifact readback failed") from exc
    return record, OperatorResolutionArtifact(
        artifact_locator=locator,
        artifact_sha256=sha256(payload).hexdigest(),
        byte_count=len(payload),
    )
