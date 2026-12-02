"""SQLite durable adapter for the shared-slot approval append-store contract.

The adapter provides SQLite transaction durability and verifies a hash chain
plus an externally keyed checkpoint. The checkpoint provider/key must live
outside this database and be provisioned by trusted application composition.

IMPORTANT SECURITY LIMIT:
A stateless seal/verify provider detects content tampering but does not detect
restoration of an older, internally valid database snapshot. Rollback resistance
requires an independently maintained monotonic anchor/provider, which is not
implemented here. This adapter is not yet approved for production approval use.
"""
from __future__ import annotations

from pathlib import Path
import sqlite3
from typing import Callable

from .shared_slot_approval_store_contract import (
    ApprovalStoreAppend,
    ApprovalStoreIntegrityProvider,
    ApprovalStoreRecord,
    ApprovalStoreSnapshot,
    GENESIS_HEAD,
    SharedSlotApprovalCommitOutcomeUnknown,
    SharedSlotApprovalStoreConflict,
    SharedSlotApprovalStoreError,
    SharedSlotApprovalStoreIntegrityError,
    _record_hash,
)


_SCHEMA_VERSION = 1
_META_TABLE = "shared_slot_approval_meta"
_RECORD_TABLE = "shared_slot_approval_records"


class SQLiteSharedSlotApprovalStore:
    """Persistent append-only store using one SQLite transaction per append."""

    def __init__(
        self,
        database_path: str | Path,
        integrity_provider: ApprovalStoreIntegrityProvider,
        *,
        busy_timeout_ms: int = 5000,
    ) -> None:
        if not isinstance(integrity_provider, ApprovalStoreIntegrityProvider):
            raise SharedSlotApprovalStoreError(
                "An independent checkpoint integrity provider is required"
            )
        if type(busy_timeout_ms) is not int or busy_timeout_ms < 0:
            raise SharedSlotApprovalStoreError("Invalid SQLite busy timeout")
        self._path = Path(database_path).expanduser().resolve()
        if self._path.exists() and not self._path.is_file():
            raise SharedSlotApprovalStoreError("SQLite store path is not a regular file")
        self._path.parent.mkdir(parents=True, exist_ok=True)
        self._integrity_provider = integrity_provider
        self._busy_timeout_ms = busy_timeout_ms
        self._initialize_or_validate()

    def _connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(
            str(self._path),
            timeout=self._busy_timeout_ms / 1000,
            isolation_level=None,
        )
        connection.execute(f"PRAGMA busy_timeout={self._busy_timeout_ms}")
        connection.execute("PRAGMA foreign_keys=ON")
        try:
            connection.execute("PRAGMA synchronous=FULL")
        except sqlite3.DatabaseError as exc:
            connection.close()
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite database file is malformed or corrupt"
            ) from exc
        return connection

    def _initialize_or_validate(self) -> None:
        connection = self._connect()
        try:
            journal_mode = connection.execute("PRAGMA journal_mode=WAL").fetchone()
            if not journal_mode or str(journal_mode[0]).casefold() != "wal":
                raise SharedSlotApprovalStoreIntegrityError(
                    "SQLite WAL journal mode is unavailable"
                )
            connection.execute("BEGIN IMMEDIATE")
            tables = {
                row[0] for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            expected = {_META_TABLE, _RECORD_TABLE}
            if not tables:
                tag = self._integrity_provider.seal(0, GENESIS_HEAD)
                connection.execute(
                    f"""CREATE TABLE {_META_TABLE} (
                        singleton INTEGER PRIMARY KEY CHECK(singleton=1),
                        schema_version INTEGER NOT NULL,
                        sequence INTEGER NOT NULL CHECK(sequence>=0),
                        head_hash TEXT NOT NULL,
                        checkpoint_tag TEXT NOT NULL
                    )"""
                )
                connection.execute(
                    f"""CREATE TABLE {_RECORD_TABLE} (
                        sequence INTEGER PRIMARY KEY CHECK(sequence>0),
                        event_id TEXT NOT NULL,
                        event_id_key TEXT NOT NULL UNIQUE,
                        payload BLOB NOT NULL,
                        previous_hash TEXT NOT NULL,
                        record_hash TEXT NOT NULL
                    )"""
                )
                connection.execute(
                    f"INSERT INTO {_META_TABLE} VALUES (1, ?, 0, ?, ?)",
                    (_SCHEMA_VERSION, GENESIS_HEAD, tag),
                )
            elif tables != expected:
                raise SharedSlotApprovalStoreIntegrityError(
                    "SQLite store tables do not match authoritative schema"
                )

            self._validate_sqlite_schema(connection)
            self._read_snapshot(connection)
            connection.execute("COMMIT")
        except Exception:
            if connection.in_transaction:
                connection.execute("ROLLBACK")
            raise
        finally:
            connection.close()

    @staticmethod
    def _validate_sqlite_schema(connection: sqlite3.Connection) -> None:
        integrity_rows = connection.execute("PRAGMA quick_check").fetchall()
        if integrity_rows != [("ok",)]:
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite database integrity check failed"
            )

        objects = connection.execute(
            "SELECT type, name FROM sqlite_master "
            "WHERE type IN ('view', 'trigger') "
            "OR (type='index' AND sql IS NOT NULL)"
        ).fetchall()
        if objects:
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite store contains unexpected views, triggers or indexes"
            )

        expected_columns = {
            _META_TABLE: (
                ("singleton", "INTEGER", 0, 1),
                ("schema_version", "INTEGER", 1, 0),
                ("sequence", "INTEGER", 1, 0),
                ("head_hash", "TEXT", 1, 0),
                ("checkpoint_tag", "TEXT", 1, 0),
            ),
            _RECORD_TABLE: (
                ("sequence", "INTEGER", 0, 1),
                ("event_id", "TEXT", 1, 0),
                ("event_id_key", "TEXT", 1, 0),
                ("payload", "BLOB", 1, 0),
                ("previous_hash", "TEXT", 1, 0),
                ("record_hash", "TEXT", 1, 0),
            ),
        }
        for table_name, expected in expected_columns.items():
            rows = connection.execute(
                f"PRAGMA table_info({table_name})"
            ).fetchall()
            actual = tuple(
                (row[1], str(row[2]).upper(), row[3], row[5])
                for row in rows
            )
            if actual != expected:
                raise SharedSlotApprovalStoreIntegrityError(
                    f"SQLite store schema differs for table {table_name}"
                )

    def _read_snapshot(self, connection: sqlite3.Connection) -> ApprovalStoreSnapshot:
        meta_rows = connection.execute(
            f"SELECT singleton, schema_version, sequence, head_hash, checkpoint_tag "
            f"FROM {_META_TABLE} ORDER BY singleton"
        ).fetchall()
        if len(meta_rows) != 1 or meta_rows[0][0] != 1:
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite approval metadata row is missing, duplicated or unexpected"
            )
        _, schema_version, sequence, head_hash, checkpoint_tag = meta_rows[0]
        if (
            type(schema_version) is not int or schema_version != _SCHEMA_VERSION
            or type(sequence) is not int or sequence < 0
            or not isinstance(head_hash, str) or not head_hash
            or not isinstance(checkpoint_tag, str) or not checkpoint_tag
        ):
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite approval metadata is malformed"
            )

        rows = connection.execute(
            f"SELECT sequence, event_id, event_id_key, payload, previous_hash, record_hash "
            f"FROM {_RECORD_TABLE} ORDER BY sequence"
        ).fetchall()
        previous_hash = GENESIS_HEAD
        records: list[ApprovalStoreRecord] = []
        seen_ids: set[str] = set()
        for expected_sequence, row in enumerate(rows, start=1):
            seq, event_id, event_id_key, payload, previous, record_hash = row
            if (
                type(seq) is not int or seq != expected_sequence
                or not isinstance(event_id, str) or not event_id.strip()
                or event_id != event_id.strip()
                or not isinstance(event_id_key, str)
                or event_id_key != event_id.casefold()
                or event_id_key in seen_ids
                or not isinstance(payload, bytes) or not payload
                or previous != previous_hash
                or not isinstance(record_hash, str)
            ):
                raise SharedSlotApprovalStoreIntegrityError(
                    "SQLite approval record schema or sequence is invalid"
                )
            seen_ids.add(event_id_key)
            expected_hash = _record_hash(seq, event_id, payload, previous_hash)
            if record_hash != expected_hash:
                raise SharedSlotApprovalStoreIntegrityError(
                    "SQLite approval record hash mismatch"
                )
            record = ApprovalStoreRecord(
                seq, event_id, payload, previous, record_hash
            )
            records.append(record)
            previous_hash = record_hash

        if sequence != len(records) or head_hash != previous_hash:
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite approval checkpoint sequence/head mismatch"
            )
        try:
            valid = self._integrity_provider.verify(
                sequence, head_hash, checkpoint_tag
            )
        except Exception as exc:
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite approval checkpoint verifier unavailable"
            ) from exc
        if valid is not True:
            raise SharedSlotApprovalStoreIntegrityError(
                "SQLite authenticated checkpoint verification failed"
            )
        return ApprovalStoreSnapshot(
            sequence, head_hash, checkpoint_tag, tuple(records)
        )

    def read_verified_snapshot(self) -> ApprovalStoreSnapshot:
        connection = self._connect()
        try:
            connection.execute("BEGIN")
            snapshot = self._read_snapshot(connection)
            connection.execute("COMMIT")
            return snapshot
        except Exception:
            if connection.in_transaction:
                connection.execute("ROLLBACK")
            raise
        finally:
            connection.close()

    def _commit_transaction(self, connection: sqlite3.Connection) -> None:
        connection.execute("COMMIT")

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
            raise SharedSlotApprovalStoreError("Invalid SQLite append request")

        connection = self._connect()
        try:
            connection.execute("BEGIN IMMEDIATE")
            snapshot = self._read_snapshot(connection)
            event_key = request.event_id.casefold()
            existing = next(
                (record for record in snapshot.records
                 if record.event_id.casefold() == event_key),
                None,
            )
            if existing is not None:
                if existing.payload == request.payload:
                    connection.execute("ROLLBACK")
                    return existing
                raise SharedSlotApprovalStoreConflict(
                    "Event ID already committed with different payload"
                )

            if (
                request.expected_sequence != snapshot.sequence
                or request.expected_head_hash != snapshot.head_hash
            ):
                raise SharedSlotApprovalStoreConflict("Stale expected SQLite store head")

            next_sequence = snapshot.sequence + 1
            next_hash = _record_hash(
                next_sequence, request.event_id, request.payload, snapshot.head_hash
            )
            next_tag = self._integrity_provider.seal(next_sequence, next_hash)
            connection.execute(
                f"""INSERT INTO {_RECORD_TABLE}
                    (sequence, event_id, event_id_key, payload, previous_hash, record_hash)
                    VALUES (?, ?, ?, ?, ?, ?)""",
                (
                    next_sequence, request.event_id, event_key, request.payload,
                    snapshot.head_hash, next_hash,
                ),
            )
            cursor = connection.execute(
                f"""UPDATE {_META_TABLE}
                    SET sequence=?, head_hash=?, checkpoint_tag=?
                    WHERE singleton=1 AND sequence=? AND head_hash=?""",
                (
                    next_sequence, next_hash, next_tag,
                    snapshot.sequence, snapshot.head_hash,
                ),
            )
            if cursor.rowcount != 1:
                raise SharedSlotApprovalStoreConflict(
                    "SQLite expected-head compare-and-swap failed"
                )
            # Read back the complete uncommitted transaction before commit.
            verified = self._read_snapshot(connection)
            if (
                verified.sequence != next_sequence
                or verified.head_hash != next_hash
                or verified.records[-1].payload != request.payload
            ):
                raise SharedSlotApprovalStoreIntegrityError(
                    "SQLite pre-commit semantic readback mismatch"
                )
            try:
                self._commit_transaction(connection)
            except sqlite3.Error as exc:
                raise SharedSlotApprovalCommitOutcomeUnknown(
                    "SQLite commit outcome is unknown; reopen and reconcile by event ID"
                ) from exc
            return verified.records[-1]
        except SharedSlotApprovalCommitOutcomeUnknown:
            raise
        except Exception:
            if connection.in_transaction:
                connection.execute("ROLLBACK")
            raise
        finally:
            connection.close()
