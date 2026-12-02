import hashlib
import hmac
from concurrent.futures import ThreadPoolExecutor
from threading import Barrier

import pytest

from rehab_core.shared_slot_approval_store_contract import (
    ApprovalStoreAppend,
    ApprovalStoreIntegrityProvider,
    GENESIS_HEAD,
    InMemoryApprovalStoreReference,
    SharedSlotApprovalCommitOutcomeUnknown,
    SharedSlotApprovalStoreConflict,
    SharedSlotApprovalStoreError,
    SharedSlotApprovalStoreIntegrityError,
)


class SyntheticCheckpointProvider:
    """Test-only HMAC provider. Never use this key handling in production."""

    def __init__(self, key=b"synthetic-test-key-only"):
        self.key = key

    def seal(self, sequence, head_hash):
        message = f"{sequence}:{head_hash}".encode("utf-8")
        return hmac.new(self.key, message, hashlib.sha256).hexdigest()

    def verify(self, sequence, head_hash, tag):
        expected = self.seal(sequence, head_hash)
        return hmac.compare_digest(expected, tag)


def new_store(provider=None):
    return InMemoryApprovalStoreReference(provider or SyntheticCheckpointProvider())


def request(snapshot, event_id="EV-1", payload=b'{"event":"synthetic"}'):
    return ApprovalStoreAppend(
        event_id=event_id,
        payload=payload,
        expected_sequence=snapshot.sequence,
        expected_head_hash=snapshot.head_hash,
    )


def test_reference_store_starts_with_verified_genesis_checkpoint():
    store = new_store()
    snapshot = store.read_verified_snapshot()
    assert snapshot.sequence == 0
    assert snapshot.head_hash == GENESIS_HEAD
    assert snapshot.records == ()


def test_append_atomically_advances_sequence_head_and_checkpoint():
    store = new_store()
    record = store.append_if_head_matches(request(store.read_verified_snapshot()))

    snapshot = store.read_verified_snapshot()
    assert record.sequence == 1
    assert snapshot.sequence == 1
    assert snapshot.head_hash == record.record_hash
    assert snapshot.records == (record,)
    assert snapshot.checkpoint_tag


def test_second_append_chains_from_first_record():
    store = new_store()
    first = store.append_if_head_matches(request(store.read_verified_snapshot()))
    second = store.append_if_head_matches(
        request(store.read_verified_snapshot(), "EV-2", b'{"event":2}')
    )
    assert second.sequence == 2
    assert second.previous_hash == first.record_hash
    assert store.read_verified_snapshot().sequence == 2


def test_stale_expected_head_is_rejected():
    store = new_store()
    old = store.read_verified_snapshot()
    store.append_if_head_matches(request(old))
    with pytest.raises(SharedSlotApprovalStoreConflict, match="Stale"):
        store.append_if_head_matches(
            ApprovalStoreAppend("EV-2", b"second", old.sequence, old.head_hash)
        )


def test_retry_after_commit_is_idempotent_for_same_event_id_and_payload():
    store = new_store()
    original = request(store.read_verified_snapshot())
    first = store.append_if_head_matches(original)
    # Retry uses the old expected head, as it would after a lost response.
    retried = store.append_if_head_matches(original)
    assert retried == first
    assert store.read_verified_snapshot().sequence == 1


def test_duplicate_event_id_with_different_payload_is_rejected():
    store = new_store()
    old = store.read_verified_snapshot()
    store.append_if_head_matches(request(old, payload=b"first"))
    with pytest.raises(SharedSlotApprovalStoreConflict, match="different payload"):
        store.append_if_head_matches(
            ApprovalStoreAppend("EV-1", b"changed", old.sequence, old.head_hash)
        )


@pytest.mark.parametrize(
    "fault_point",
    ["before_insert", "after_stage", "before_head_update", "during_commit"],
)
def test_precommit_faults_leave_complete_old_state(fault_point):
    store = new_store()
    before = store.read_verified_snapshot()
    with pytest.raises(SharedSlotApprovalStoreError):
        store._append_with_fault_for_test(
            request(before), fault_point
        )
    after = store.read_verified_snapshot()
    assert after == before


def test_commit_then_lost_response_reopens_as_complete_new_state_and_retry_is_safe():
    store = new_store()
    before = store.read_verified_snapshot()
    append = request(before)
    with pytest.raises(SharedSlotApprovalCommitOutcomeUnknown):
        store._append_with_fault_for_test(append, "after_commit_before_response")

    reopened = store.read_verified_snapshot()
    assert reopened.sequence == 1
    assert reopened.records[0].event_id == "EV-1"
    assert store.append_if_head_matches(append) == reopened.records[0]
    assert store.read_verified_snapshot().sequence == 1


def test_two_concurrent_writers_with_same_head_allow_exactly_one_commit():
    store = new_store()
    base = store.read_verified_snapshot()
    barrier = Barrier(2)

    def write(event_id):
        barrier.wait()
        try:
            return ("committed", store.append_if_head_matches(
                ApprovalStoreAppend(event_id, event_id.encode(), base.sequence, base.head_hash)
            ))
        except SharedSlotApprovalStoreConflict:
            return ("conflict", event_id)

    with ThreadPoolExecutor(max_workers=2) as pool:
        results = list(pool.map(write, ("EV-A", "EV-B")))

    assert sorted(result[0] for result in results) == ["committed", "conflict"]
    snapshot = store.read_verified_snapshot()
    assert snapshot.sequence == 1
    assert len(snapshot.records) == 1


def test_tampered_payload_fails_chain_verification():
    store = new_store()
    store.append_if_head_matches(request(store.read_verified_snapshot()))
    store._corrupt_record_for_test(0, payload=b"tampered")
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="hash mismatch"):
        store.read_verified_snapshot()


def test_deleted_middle_record_fails_sequence_or_chain_verification():
    store = new_store()
    store.append_if_head_matches(request(store.read_verified_snapshot(), "EV-1", b"1"))
    store.append_if_head_matches(request(store.read_verified_snapshot(), "EV-2", b"2"))
    store._records.pop(0)
    with pytest.raises(SharedSlotApprovalStoreIntegrityError):
        store.read_verified_snapshot()


def test_truncated_tail_fails_checkpoint_verification():
    store = new_store()
    store.append_if_head_matches(request(store.read_verified_snapshot()))
    store._records.pop()
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="Checkpoint"):
        store.read_verified_snapshot()


def test_modified_head_checkpoint_fails_closed():
    store = new_store()
    store.append_if_head_matches(request(store.read_verified_snapshot()))
    store._corrupt_checkpoint_for_test(head_hash="sha256:forged")
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="Checkpoint"):
        store.read_verified_snapshot()


def test_modified_checkpoint_tag_fails_closed():
    store = new_store()
    store.append_if_head_matches(request(store.read_verified_snapshot()))
    store._corrupt_checkpoint_for_test(checkpoint_tag="forged")
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="(?i)authenticated checkpoint"):
        store.read_verified_snapshot()


def test_key_rotation_or_missing_old_key_fails_closed():
    provider = SyntheticCheckpointProvider()
    store = new_store(provider)
    store.append_if_head_matches(request(store.read_verified_snapshot()))
    provider.key = b"different-synthetic-key"
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="(?i)authenticated checkpoint"):
        store.read_verified_snapshot()


def test_duplicate_sequence_and_event_id_corruption_fail_closed():
    store = new_store()
    store.append_if_head_matches(request(store.read_verified_snapshot(), "EV-1", b"1"))
    store.append_if_head_matches(request(store.read_verified_snapshot(), "EV-2", b"2"))
    store._corrupt_record_for_test(1, sequence=1)
    with pytest.raises(SharedSlotApprovalStoreIntegrityError, match="sequence"):
        store.read_verified_snapshot()


def test_invalid_integrity_provider_is_rejected():
    with pytest.raises(SharedSlotApprovalStoreError, match="integrity provider"):
        InMemoryApprovalStoreReference(None)


def test_integrity_provider_must_implement_both_methods():
    class IncompleteProvider:
        def seal(self, sequence, head_hash):
            return "tag"

    assert not isinstance(IncompleteProvider(), ApprovalStoreIntegrityProvider)
    with pytest.raises(SharedSlotApprovalStoreError):
        InMemoryApprovalStoreReference(IncompleteProvider())


@pytest.mark.parametrize(
    "bad_request",
    [
        None,
        ApprovalStoreAppend("", b"payload", 0, GENESIS_HEAD),
        ApprovalStoreAppend("EV", b"", 0, GENESIS_HEAD),
        ApprovalStoreAppend("EV", b"payload", -1, GENESIS_HEAD),
        ApprovalStoreAppend("EV", b"payload", True, GENESIS_HEAD),
        ApprovalStoreAppend("EV", b"payload", 0, ""),
    ],
)
def test_malformed_append_requests_fail_closed(bad_request):
    store = new_store()
    with pytest.raises(SharedSlotApprovalStoreError):
        store.append_if_head_matches(bad_request)


def test_duplicate_casefolded_event_identity_is_rejected_idempotently_only_if_payload_matches():
    store = new_store()
    old = store.read_verified_snapshot()
    record = store.append_if_head_matches(
        ApprovalStoreAppend("Event-A", b"payload", old.sequence, old.head_hash)
    )
    assert store.append_if_head_matches(
        ApprovalStoreAppend("event-a", b"payload", old.sequence, old.head_hash)
    ) == record
    with pytest.raises(SharedSlotApprovalStoreConflict):
        store.append_if_head_matches(
            ApprovalStoreAppend("event-a", b"other", old.sequence, old.head_hash)
        )
