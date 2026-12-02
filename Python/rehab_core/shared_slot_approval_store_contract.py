"""Backend-neutral append-store contract and synthetic reference model.

This module defines the atomicity/idempotency contract for shared-slot
approval persistence. The in-memory implementation is a test reference only:
it is NOT durable storage, does NOT authenticate users, and does NOT provide
a production integrity-key implementation.
"""
from __future__ import annotations

from dataclasses import dataclass
import hashlib
from threading import RLock
from typing import Protocol, runtime_checkable


GENESIS_HEAD = "DIOMIL_SHARED_SLOT_STORE_V1:GENESIS"


class SharedSlotApprovalStoreError(RuntimeError):
    """The approval store cannot safely accept or return state."""


class SharedSlotApprovalStoreConflict(SharedSlotApprovalStoreError):
    """The expected store head is stale or a unique identity conflicts."""


class SharedSlotApprovalStoreIntegrityError(SharedSlotApprovalStoreError):
    """Stored records or independently protected checkpoint are invalid."""


class SharedSlotApprovalCommitOutcomeUnknown(SharedSlotApprovalStoreError):
    """Commit may have completed; caller must reopen and reconcile by event ID."""


@dataclass(frozen=True)
class ApprovalStoreRecord:
    sequence: int
    event_id: str
    payload: bytes
    previous_hash: str
    record_hash: str


@dataclass(frozen=True)
class ApprovalStoreSnapshot:
    sequence: int
    head_hash: str
    checkpoint_tag: str
    records: tuple[ApprovalStoreRecord, ...]


@dataclass(frozen=True)
class ApprovalStoreAppend:
    event_id: str
    payload: bytes
    expected_sequence: int
    expected_head_hash: str


@runtime_checkable
class ApprovalStoreIntegrityProvider(Protocol):
    """External trust/key boundary for authenticating a sequence/head pair."""

    def seal(self, sequence: int, head_hash: str) -> str:
        """Return an authenticated checkpoint tag."""

    def verify(self, sequence: int, head_hash: str, tag: str) -> bool:
        """Verify the checkpoint against an independently protected key."""


@runtime_checkable
class SharedSlotApprovalAppendStore(Protocol):
    """Required backend contract; implementations must provide atomic commit."""

    def read_verified_snapshot(self) -> ApprovalStoreSnapshot:
        """Return a fully chain- and checkpoint-verified snapshot."""

    def append_if_head_matches(self, request: ApprovalStoreAppend) -> ApprovalStoreRecord:
        """Atomically compare head, append record, update checkpoint and commit."""


def _record_hash(
    sequence: int, event_id: str, payload: bytes, previous_hash: str
) -> str:
    digest = hashlib.sha256()
    digest.update(previous_hash.encode("utf-8"))
    digest.update(b"\n")
    digest.update(str(sequence).encode("ascii"))
    digest.update(b"\n")
    digest.update(event_id.encode("utf-8"))
    digest.update(b"\n")
    digest.update(payload)
    return "sha256:" + digest.hexdigest()


class InMemoryApprovalStoreReference:
    """Atomic reference model for synthetic tests only, never production use."""

    def __init__(self, integrity_provider: ApprovalStoreIntegrityProvider) -> None:
        if not isinstance(integrity_provider, ApprovalStoreIntegrityProvider):
            raise SharedSlotApprovalStoreError(
                "An independent checkpoint integrity provider is required"
            )
        self._integrity_provider = integrity_provider
        self._lock = RLock()
        self._records: list[ApprovalStoreRecord] = []
        self._sequence = 0
        self._head_hash = GENESIS_HEAD
        self._checkpoint_tag = integrity_provider.seal(0, GENESIS_HEAD)

    def read_verified_snapshot(self) -> ApprovalStoreSnapshot:
        with self._lock:
            previous_hash = GENESIS_HEAD
            seen_ids: set[str] = set()
            for expected_sequence, record in enumerate(self._records, start=1):
                if not isinstance(record, ApprovalStoreRecord):
                    raise SharedSlotApprovalStoreIntegrityError("Invalid stored record")
                if record.sequence != expected_sequence:
                    raise SharedSlotApprovalStoreIntegrityError("Non-monotonic sequence")
                if (
                    not isinstance(record.event_id, str)
                    or not record.event_id.strip()
                    or record.event_id != record.event_id.strip()
                ):
                    raise SharedSlotApprovalStoreIntegrityError("Invalid stored event ID")
                key = record.event_id.casefold()
                if key in seen_ids:
                    raise SharedSlotApprovalStoreIntegrityError("Duplicate stored event ID")
                seen_ids.add(key)
                if not isinstance(record.payload, bytes) or not record.payload:
                    raise SharedSlotApprovalStoreIntegrityError("Invalid stored payload")
                if record.previous_hash != previous_hash:
                    raise SharedSlotApprovalStoreIntegrityError("Stored chain link mismatch")
                expected_hash = _record_hash(
                    record.sequence, record.event_id, record.payload, previous_hash
                )
                if record.record_hash != expected_hash:
                    raise SharedSlotApprovalStoreIntegrityError("Stored record hash mismatch")
                previous_hash = record.record_hash

            if self._sequence != len(self._records):
                raise SharedSlotApprovalStoreIntegrityError("Checkpoint sequence mismatch")
            if self._head_hash != previous_hash:
                raise SharedSlotApprovalStoreIntegrityError("Checkpoint head mismatch")
            try:
                valid_tag = self._integrity_provider.verify(
                    self._sequence, self._head_hash, self._checkpoint_tag
                )
            except Exception as exc:
                raise SharedSlotApprovalStoreIntegrityError(
                    "Checkpoint verifier unavailable"
                ) from exc
            if valid_tag is not True:
                raise SharedSlotApprovalStoreIntegrityError(
                    "Authenticated checkpoint verification failed"
                )
            return ApprovalStoreSnapshot(
                sequence=self._sequence,
                head_hash=self._head_hash,
                checkpoint_tag=self._checkpoint_tag,
                records=tuple(self._records),
            )

    def append_if_head_matches(self, request: ApprovalStoreAppend) -> ApprovalStoreRecord:
        if (
            not isinstance(request, ApprovalStoreAppend)
            or not isinstance(request.event_id, str)
            or not request.event_id.strip()
            or request.event_id != request.event_id.strip()
            or not isinstance(request.payload, bytes)
            or not request.payload
            or type(request.expected_sequence) is not int
            or request.expected_sequence < 0
            or not isinstance(request.expected_head_hash, str)
            or not request.expected_head_hash
        ):
            raise SharedSlotApprovalStoreError("Invalid append request")

        with self._lock:
            snapshot = self.read_verified_snapshot()
            existing = next(
                (
                    item for item in snapshot.records
                    if item.event_id.casefold() == request.event_id.casefold()
                ),
                None,
            )
            if existing is not None:
                if existing.payload == request.payload:
                    return existing
                raise SharedSlotApprovalStoreConflict(
                    "Event ID already committed with different payload"
                )

            if (
                request.expected_sequence != snapshot.sequence
                or request.expected_head_hash != snapshot.head_hash
            ):
                raise SharedSlotApprovalStoreConflict("Stale expected store head")

            sequence = snapshot.sequence + 1
            record_hash = _record_hash(
                sequence, request.event_id, request.payload, snapshot.head_hash
            )
            candidate = ApprovalStoreRecord(
                sequence=sequence,
                event_id=request.event_id,
                payload=request.payload,
                previous_hash=snapshot.head_hash,
                record_hash=record_hash,
            )
            new_tag = self._integrity_provider.seal(sequence, record_hash)
            # The following state replacement is the reference model's single
            # atomic commit point. Production adapters must map it to one DB txn.
            self._records = [*self._records, candidate]
            self._sequence = sequence
            self._head_hash = record_hash
            self._checkpoint_tag = new_tag
            return candidate

    def _append_with_fault_for_test(
        self, request: ApprovalStoreAppend, fault_point: str
    ) -> ApprovalStoreRecord:
        """Inject a synthetic interruption at a transaction boundary."""
        if fault_point not in {
            "before_insert", "after_stage", "before_head_update",
            "during_commit", "after_commit_before_response",
        }:
            raise ValueError("Unknown synthetic fault point")
        if fault_point == "after_commit_before_response":
            record = self.append_if_head_matches(request)
            raise SharedSlotApprovalCommitOutcomeUnknown(
                f"Commit outcome unknown for {record.event_id}"
            )
        if (
            not isinstance(request, ApprovalStoreAppend)
            or not request.event_id
            or not request.payload
        ):
            raise SharedSlotApprovalStoreError("Invalid append request")
        with self._lock:
            snapshot = self.read_verified_snapshot()
            if (
                request.expected_sequence != snapshot.sequence
                or request.expected_head_hash != snapshot.head_hash
            ):
                raise SharedSlotApprovalStoreConflict("Stale expected store head")
            if fault_point == "before_insert":
                raise SharedSlotApprovalStoreError("Injected failure before insert")
            candidate = ApprovalStoreRecord(
                sequence=snapshot.sequence + 1,
                event_id=request.event_id,
                payload=request.payload,
                previous_hash=snapshot.head_hash,
                record_hash=_record_hash(
                    snapshot.sequence + 1,
                    request.event_id,
                    request.payload,
                    snapshot.head_hash,
                ),
            )
            if fault_point == "after_stage":
                raise SharedSlotApprovalStoreError("Injected failure after staging")
            new_tag = self._integrity_provider.seal(
                candidate.sequence, candidate.record_hash
            )
            if fault_point == "before_head_update":
                raise SharedSlotApprovalStoreError("Injected failure before head update")
            if fault_point == "during_commit":
                raise SharedSlotApprovalStoreError("Injected transaction rollback")
            self._records = [*self._records, candidate]
            self._sequence = candidate.sequence
            self._head_hash = candidate.record_hash
            self._checkpoint_tag = new_tag
            return candidate

    def _corrupt_record_for_test(self, index: int, **changes: object) -> None:
        """Test-only corruption hook; deliberately not part of the store protocol."""
        with self._lock:
            record = self._records[index]
            self._records[index] = ApprovalStoreRecord(
                sequence=changes.get("sequence", record.sequence),
                event_id=changes.get("event_id", record.event_id),
                payload=changes.get("payload", record.payload),
                previous_hash=changes.get("previous_hash", record.previous_hash),
                record_hash=changes.get("record_hash", record.record_hash),
            )

    def _corrupt_checkpoint_for_test(
        self, *, sequence: int | None = None,
        head_hash: str | None = None, checkpoint_tag: str | None = None,
    ) -> None:
        """Test-only checkpoint corruption hook."""
        with self._lock:
            if sequence is not None:
                self._sequence = sequence
            if head_hash is not None:
                self._head_hash = head_hash
            if checkpoint_tag is not None:
                self._checkpoint_tag = checkpoint_tag
