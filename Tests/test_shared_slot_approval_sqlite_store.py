import hashlib
import hmac
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier

import pytest

from rehab_core.shared_slot_approval_store_contract import (
    ApprovalStoreAppend,
    ApprovalStoreIntegrityProvider,
    SharedSlotApprovalCommitOutcomeUnknown,
    SharedSlotApprovalStoreConflict,
    SharedSlotApprovalStoreError,
    SharedSlotApprovalStoreIntegrityError,
)
from rehab_core.shared_slot_approval_sqlite_store import (
    SQLiteSharedSlotApprovalStore,
)


class SyntheticCheckpointProvider:
    """Synthetic test key only. Not a production key-custody implementation."""

    def __init__(self, key=b"sqlite-test-key-only"):
        self.key = key

    def seal(self, sequence, head_hash):
        payload = f"{sequence}:{head_hash}".encode()
        return hmac.new(self.key, payload, hashlib.sha256).hexdigest()

    def verify(self, sequence, head_hash, tag):
        return hmac.compare_digest(self.seal(sequence, head_hash), tag)


def make_store(path, provider=None, store_type=SQLiteSharedSlotApprovalStore):
    return store_type(path, provider or SyntheticCheckpointProvider())


def make_request(store, event_id="EV-1", payload=b'{"approval":"synthetic"}'):
    snapshot = store.read_verified_snapshot()
    return ApprovalStoreAppend(
        event_id, payload, snapshot.sequence, snapshot.head_hash
    )


def test_sqlite_store_initializes_and_reopens_durable_genesis(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    first = make_store(path, provider)
    assert first.read_verified_snapshot().sequence == 0
    reopened = make_store(path, provider)
    snapshot = reopened.read_verified_snapshot()
    assert snapshot.sequence == 0
    assert snapshot.records == ()


def test_sqlite_append_survives_close_and_reopen(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    record = store.append_if_head_matches(make_request(store))
    reopened = make_store(path, provider)
    snapshot = reopened.read_verified_snapshot()
    assert snapshot.sequence == 1
    assert snapshot.records == (record,)
    assert snapshot.head_hash == record.record_hash


def test_sqlite_appends_are_chained_and_monotonic(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    first = store.append_if_head_matches(make_request(store, "EV-1", b"one"))
    second = store.append_if_head_matches(make_request(store, "EV-2", b"two"))
    assert second.sequence == 2
    assert second.previous_hash == first.record_hash
    assert store.read_verified_snapshot().sequence == 2


def test_sqlite_retries_same_id_and_payload_idempotently_after_reopen(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    request = make_request(store)
    first = store.append_if_head_matches(request)
    reopened = make_store(path, provider)
    assert reopened.append_if_head_matches(request) == first
    assert reopened.read_verified_snapshot().sequence == 1


def test_sqlite_rejects_same_event_id_with_different_payload(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    store = make_store(path)
    store.append_if_head_matches(make_request(store, "EV-1", b"first"))
    snapshot = store.read_verified_snapshot()
    with pytest.raises(SharedSlotApprovalStoreConflict, match="different payload"):
        store.append_if_head_matches(
            ApprovalStoreAppend("ev-1", b"changed", snapshot.sequence, snapshot.head_hash)
        )


def test_sqlite_rejects_stale_expected_head(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    store = make_store(path)
    stale = store.read_verified_snapshot()
    store.append_if_head_matches(make_request(store, "EV-1", b"one"))
    with pytest.raises(SharedSlotApprovalStoreConflict, match="Stale"):
        store.append_if_head_matches(
            ApprovalStoreAppend("EV-2", b"two", stale.sequence, stale.head_hash)
        )


def test_sqlite_two_connections_serialize_concurrent_writers(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    first_store = make_store(path, provider)
    second_store = make_store(path, provider)
    base = first_store.read_verified_snapshot()
    barrier = Barrier(2)

    def write(store, event_id):
        barrier.wait()
        try:
            result = store.append_if_head_matches(
                ApprovalStoreAppend(event_id, event_id.encode(), base.sequence, base.head_hash)
            )
            return ("committed", result)
        except SharedSlotApprovalStoreConflict:
            return ("conflict", event_id)

    with ThreadPoolExecutor(max_workers=2) as pool:
        results = list(pool.map(
            lambda item: write(*item),
            ((first_store, "EV-A"), (second_store, "EV-B")),
        ))
    assert sorted(result[0] for result in results) == ["committed", "conflict"]
    assert first_store.read_verified_snapshot().sequence == 1


def test_sqlite_precommit_failure_rolls_back_complete_transaction(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"

    class FailingBeforeCommitStore(SQLiteSharedSlotApprovalStore):
        def _commit_transaction(self, connection):
            raise RuntimeError("synthetic failure before SQLite commit")

    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider, FailingBeforeCommitStore)
    before = store.read_verified_snapshot()
    with pytest.raises(RuntimeError, match="before SQLite commit"):
        store.append_if_head_matches(make_request(store))
    reopened = make_store(path, provider)
    assert reopened.read_verified_snapshot() == before


def test_sqlite_commit_then_lost_response_reconciles_by_event_id(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"

    class CommitThenLoseResponseStore(SQLiteSharedSlotApprovalStore):
        def _commit_transaction(self, connection):
            connection.execute("COMMIT")
            import sqlite3
            raise sqlite3.OperationalError("synthetic lost response after commit")

    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider, CommitThenLoseResponseStore)
    request = make_request(store)
    with pytest.raises(SharedSlotApprovalCommitOutcomeUnknown):
        store.append_if_head_matches(request)

    reopened = make_store(path, provider)
    snapshot = reopened.read_verified_snapshot()
    assert snapshot.sequence == 1
    assert snapshot.records[0].event_id == request.event_id
    assert reopened.append_if_head_matches(request) == snapshot.records[0]
    assert reopened.read_verified_snapshot().sequence == 1


def test_sqlite_payload_tampering_fails_chain_verification(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    store.append_if_head_matches(make_request(store))
    import sqlite3
    with sqlite3.connect(path) as connection:
        connection.execute(
            "UPDATE shared_slot_approval_records SET payload=? WHERE sequence=1",
            (b"tampered",),
        )
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="hash mismatch"):
        make_store(path, provider)


def test_sqlite_record_deletion_or_tail_truncation_fails_checkpoint(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    store.append_if_head_matches(make_request(store))
    import sqlite3
    with sqlite3.connect(path) as connection:
        connection.execute("DELETE FROM shared_slot_approval_records WHERE sequence=1")
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="sequence/head"):
        make_store(path, provider)


def test_sqlite_checkpoint_tag_tampering_fails_closed(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    store.append_if_head_matches(make_request(store))
    import sqlite3
    with sqlite3.connect(path) as connection:
        connection.execute(
            "UPDATE shared_slot_approval_meta SET checkpoint_tag='forged'"
        )
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="(?i)authenticated checkpoint"):
        make_store(path, provider)


def test_sqlite_key_rotation_fails_closed(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)
    store.append_if_head_matches(make_request(store))
    provider.key = b"rotated-test-key"
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="(?i)authenticated checkpoint"):
        make_store(path, provider)


def test_sqlite_unknown_or_extra_tables_fail_closed(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    import sqlite3
    with sqlite3.connect(path) as connection:
        connection.execute("CREATE TABLE unrelated(value TEXT)")
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="tables"):
        make_store(path)


def test_sqlite_existing_malformed_database_is_not_silently_reinitialized(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    path.write_bytes(b"not a sqlite database")
    with pytest.raises(SharedSlotApprovalStoreError):
        make_store(path)


def test_sqlite_rejects_invalid_checkpoint_provider(tmp_path):
    with pytest.raises(SharedSlotApprovalStoreError, match="integrity provider"):
        SQLiteSharedSlotApprovalStore(tmp_path / "bad.sqlite3", None)


def test_sqlite_rejects_invalid_busy_timeout(tmp_path):
    with pytest.raises(SharedSlotApprovalStoreError, match="busy timeout"):
        SQLiteSharedSlotApprovalStore(
            tmp_path / "bad.sqlite3", SyntheticCheckpointProvider(),
            busy_timeout_ms=True,
        )


def test_sqlite_duplicate_event_identity_casefolds_unicode(tmp_path):
    path = tmp_path / "approval-ledger.sqlite3"
    store = make_store(path)
    store.append_if_head_matches(make_request(store, "Straße", b"same"))
    snapshot = store.read_verified_snapshot()
    assert store.append_if_head_matches(
        ApprovalStoreAppend("STRASSE", b"same", snapshot.sequence, snapshot.head_hash)
    ).event_id == "Straße"


def test_restoring_an_older_complete_valid_database_is_not_detected_without_monotonic_anchor(tmp_path):
    """Executable evidence of the documented anti-rollback limitation."""
    import sqlite3
    import shutil

    path = tmp_path / "approval-ledger.sqlite3"
    backup_path = tmp_path / "older-valid-backup.sqlite3"
    provider = SyntheticCheckpointProvider()
    store = make_store(path, provider)

    source = sqlite3.connect(path)
    backup = sqlite3.connect(backup_path)
    try:
        source.backup(backup)
    finally:
        backup.close()
        source.close()

    store.append_if_head_matches(make_request(store, "EV-1", b"newer committed event"))
    assert store.read_verified_snapshot().sequence == 1

    # Simulate restoring the DB backup as a coherent file set: stale WAL/SHM
    # sidecars from the newer database must not be mixed with the older backup.
    for suffix in ("-wal", "-shm"):
        sidecar = Path(str(path) + suffix)
        if sidecar.exists():
            sidecar.unlink()
    shutil.copyfile(backup_path, path)
    reopened = make_store(path, provider)
    assert reopened.read_verified_snapshot().sequence == 0


def test_sqlite_unexpected_trigger_fails_schema_validation(tmp_path):
    import sqlite3
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    make_store(path, provider)
    with sqlite3.connect(path) as connection:
        connection.execute(
            """CREATE TRIGGER injected_trigger
               AFTER INSERT ON shared_slot_approval_records
               BEGIN DELETE FROM shared_slot_approval_records; END"""
        )
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="unexpected"):
        make_store(path, provider)


def test_sqlite_extra_column_fails_schema_validation(tmp_path):
    import sqlite3
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    make_store(path, provider)
    with sqlite3.connect(path) as connection:
        connection.execute(
            "ALTER TABLE shared_slot_approval_records ADD COLUMN injected TEXT"
        )
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="schema differs"):
        make_store(path, provider)


def test_sqlite_uses_wal_and_full_synchronous_commit_settings(tmp_path):
    import sqlite3
    path = tmp_path / "approval-ledger.sqlite3"
    store = make_store(path)
    connection = store._connect()
    try:
        assert connection.execute("PRAGMA journal_mode").fetchone()[0].casefold() == "wal"
        assert connection.execute("PRAGMA synchronous").fetchone()[0] == 2
    finally:
        connection.close()


def test_sqlite_checkpoint_signing_failure_rolls_back_append(tmp_path):
    class IntermittentProvider(SyntheticCheckpointProvider):
        fail_seal = False

        def seal(self, sequence, head_hash):
            if self.fail_seal and sequence > 0:
                raise RuntimeError("synthetic checkpoint signing outage")
            return super().seal(sequence, head_hash)

    path = tmp_path / "approval-ledger.sqlite3"
    provider = IntermittentProvider()
    store = make_store(path, provider)
    before = store.read_verified_snapshot()
    provider.fail_seal = True
    with pytest.raises(RuntimeError, match="signing outage"):
        store.append_if_head_matches(make_request(store))
    provider.fail_seal = False
    reopened = make_store(path, provider)
    assert reopened.read_verified_snapshot() == before


def test_sqlite_checkpoint_verification_failure_fails_closed(tmp_path):
    class IntermittentProvider(SyntheticCheckpointProvider):
        fail_verify = False

        def verify(self, sequence, head_hash, tag):
            if self.fail_verify:
                return False
            return super().verify(sequence, head_hash, tag)

    path = tmp_path / "approval-ledger.sqlite3"
    provider = IntermittentProvider()
    store = make_store(path, provider)
    store.append_if_head_matches(make_request(store))
    provider.fail_verify = True
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="authenticated checkpoint"):
        store.read_verified_snapshot()


def test_sqlite_unexpected_metadata_rows_fail_closed(tmp_path):
    import sqlite3
    path = tmp_path / "approval-ledger.sqlite3"
    provider = SyntheticCheckpointProvider()
    make_store(path, provider)
    with sqlite3.connect(path) as connection:
        connection.execute("PRAGMA ignore_check_constraints=ON")
        tag = provider.seal(0, "DIOMIL_SHARED_SLOT_STORE_V1:GENESIS")
        connection.execute(
            "INSERT INTO shared_slot_approval_meta "
            "(singleton, schema_version, sequence, head_hash, checkpoint_tag) "
            "VALUES (2, 1, 0, ?, ?)",
            ("DIOMIL_SHARED_SLOT_STORE_V1:GENESIS", tag),
        )
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="unexpected"):
        make_store(path, provider)
