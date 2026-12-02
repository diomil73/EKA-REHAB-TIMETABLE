from datetime import time

import pytest

from rehab_core.day_patterns import RehabWeekday
from rehab_core.models import BaseScheduleEntry
from rehab_core.recurring_shared_slots import RecurringSharedSlotApproval
from rehab_core.shared_slot_approval_ledger import (
    SharedSlotApprovalEvent,
    SharedSlotLedgerError,
    fingerprint_effective_shared_slot,
    parse_shared_slot_approval_events,
    resolve_active_shared_slot_approvals,
    serialize_shared_slot_approval_events,
)


APPROVER = "SYNTH-AUTHORIZED-APPROVER"
FINGERPRINT = "sha256:SYNTHETIC-SCHEDULE-001"


def approval(*patients):
    return RecurringSharedSlotApproval(
        therapist_id="SYNTH-PT",
        weekday=RehabWeekday.MONDAY,
        start_time=time(9),
        duration_minutes=45,
        patient_ids=frozenset(patients),
        treatment_classes=frozenset({"ΦΘ"}),
        decision="APPROVED_SHARED",
        provenance="SYNTHETIC-SOURCE-ONLY",
    )


def approve(event_id="EV-1", *, at="2026-12-02T09:00:00+02:00", value=None,
            fingerprint=FINGERPRINT, approver=APPROVER):
    return SharedSlotApprovalEvent(
        event_id=event_id,
        event_type="APPROVE",
        occurred_at=at,
        approver_id=approver,
        schedule_fingerprint=fingerprint,
        approval=value or approval("SYNTH-P1", "SYNTH-P2"),
    )


def revoke(event_id="EV-2", *, target="EV-1",
           at="2026-12-02T09:05:00+02:00", fingerprint=FINGERPRINT,
           approver=APPROVER):
    return SharedSlotApprovalEvent(
        event_id=event_id,
        event_type="REVOKE",
        occurred_at=at,
        approver_id=approver,
        schedule_fingerprint=fingerprint,
        target_event_id=target,
    )


def resolve(events):
    return resolve_active_shared_slot_approvals(
        events,
        authorized_approver_ids=frozenset({APPROVER}),
        current_schedule_fingerprint=FINGERPRINT,
    )


def test_approval_event_resolves_as_active():
    report = resolve((approve(),))
    assert report.active_event_ids == ("EV-1",)
    assert report.active_approvals == (approval("SYNTH-P1", "SYNTH-P2"),)
    assert report.revoked_event_ids == ()


def test_revocation_is_append_only_and_removes_only_active_projection():
    history = (approve(), revoke())
    report = resolve(history)
    assert len(history) == 2
    assert report.active_approvals == ()
    assert report.active_event_ids == ()
    assert report.revoked_event_ids == ("EV-1",)


def test_new_approval_after_revocation_becomes_active():
    history = (
        approve(),
        revoke(),
        approve("EV-3", at="2026-12-02T09:06:00+02:00"),
    )
    report = resolve(history)
    assert report.active_event_ids == ("EV-3",)
    assert report.revoked_event_ids == ("EV-1",)


def test_duplicate_event_identity_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="Duplicate"):
        resolve((approve(), approve()))


def test_unknown_approver_is_rejected_even_with_nonblank_provenance():
    with pytest.raises(SharedSlotLedgerError, match="authorized approver"):
        resolve((approve(approver="UNTRUSTED-USER"),))


def test_naive_timestamp_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="timezone"):
        approve(at="2026-12-02T09:00:00")


def test_malformed_timestamp_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="timestamp"):
        approve(at="not-a-timestamp")


def test_out_of_order_history_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="chronological"):
        resolve((
            approve(at="2026-12-02T09:10:00+02:00"),
            revoke(at="2026-12-02T09:05:00+02:00"),
        ))


def test_stale_schedule_fingerprint_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="Stale"):
        resolve((approve(fingerprint="sha256:OLD-SCHEDULE"),))


def test_revocation_must_match_original_fingerprint():
    with pytest.raises(SharedSlotLedgerError, match="fingerprint"):
        resolve((
            approve(),
            revoke(fingerprint="sha256:OTHER-SCHEDULE"),
        ))


def test_revocation_must_target_an_existing_approval():
    with pytest.raises(SharedSlotLedgerError, match="target"):
        resolve((revoke(target="MISSING"),))


def test_duplicate_revocation_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="already revoked"):
        resolve((approve(), revoke(), revoke(
            "EV-3", at="2026-12-02T09:06:00+02:00"
        )))


def test_duplicate_active_approval_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="Duplicate active"):
        resolve((
            approve(),
            approve("EV-2", at="2026-12-02T09:01:00+02:00"),
        ))


@pytest.mark.parametrize("event_type,approval_value,target", [
    ("APPROVE", None, None),
    ("REVOKE", approval("SYNTH-P1", "SYNTH-P2"), None),
    ("REVOKE", None, ""),
])
def test_event_shape_is_strict(event_type, approval_value, target):
    with pytest.raises(SharedSlotLedgerError):
        SharedSlotApprovalEvent(
            event_id="EV-X",
            event_type=event_type,
            occurred_at="2026-12-02T09:00:00+02:00",
            approver_id=APPROVER,
            schedule_fingerprint=FINGERPRINT,
            approval=approval_value,
            target_event_id=target,
        )


def test_empty_trusted_allowlist_is_rejected():
    with pytest.raises(SharedSlotLedgerError, match="allowlist"):
        resolve_active_shared_slot_approvals(
            (approve(),),
            authorized_approver_ids=frozenset(),
            current_schedule_fingerprint=FINGERPRINT,
        )


def test_event_ids_are_unique_case_insensitively():
    with pytest.raises(SharedSlotLedgerError, match="Duplicate"):
        resolve((
            approve("EV-1"),
            approve("ev-1", at="2026-12-02T09:01:00+02:00"),
        ))


def test_only_original_approver_may_revoke_an_approval():
    history = (
        approve(approver=APPROVER),
        revoke(approver="SYNTH-OTHER-AUTHORIZED-APPROVER"),
    )
    with pytest.raises(SharedSlotLedgerError, match="original approver"):
        resolve_active_shared_slot_approvals(
            history,
            authorized_approver_ids=frozenset({
                APPROVER, "SYNTH-OTHER-AUTHORIZED-APPROVER"
            }),
            current_schedule_fingerprint=FINGERPRINT,
        )


def test_revoked_event_id_preserves_original_canonical_case():
    report = resolve((approve("Ev-MixedCase"), revoke(target="ev-mixedcase")))
    assert report.revoked_event_ids == ("Ev-MixedCase",)


def effective_entries():
    return (
        BaseScheduleEntry(
            base_entry_id="BASE-1", patient_id="SYNTH-P1", treatment="ΦΘ",
            start_time=time(9), day_pattern="Δ", therapist_id="SYNTH-PT",
        ),
        BaseScheduleEntry(
            base_entry_id="BASE-2", patient_id="SYNTH-P2", treatment="ΦΘ",
            start_time=time(9), day_pattern="Δ", therapist_id="SYNTH-PT",
        ),
    )


def test_effective_schedule_fingerprint_is_stable_under_input_order():
    entries = effective_entries()
    value = approval("SYNTH-P1", "SYNTH-P2")
    assert fingerprint_effective_shared_slot(entries, value) == (
        fingerprint_effective_shared_slot(tuple(reversed(entries)), value)
    )


def test_effective_schedule_fingerprint_binds_exact_patient_membership():
    value = approval("SYNTH-P1", "SYNTH-P2")
    changed = (
        effective_entries()[0],
        BaseScheduleEntry(
            base_entry_id="BASE-3", patient_id="SYNTH-P3", treatment="ΦΘ",
            start_time=time(9), day_pattern="Δ", therapist_id="SYNTH-PT",
        ),
    )
    with pytest.raises(SharedSlotLedgerError, match="membership"):
        fingerprint_effective_shared_slot(changed, value)


def test_effective_schedule_fingerprint_changes_when_overlapping_resource_is_added():
    entries = effective_entries()
    value = approval("SYNTH-P1", "SYNTH-P2")
    before = fingerprint_effective_shared_slot(entries, value)
    changed = entries + (
        BaseScheduleEntry(
            base_entry_id="BASE-3", patient_id="SYNTH-P3", treatment="ΦΘ",
            start_time=time(9, 30), day_pattern="Δ", therapist_id="SYNTH-PT",
        ),
    )
    after = fingerprint_effective_shared_slot(changed, value)
    assert before != after


def test_event_history_codec_round_trips_approval_and_revocation():
    history = (
        approve("EV-1"),
        revoke("EV-2", target="EV-1"),
        approve("EV-3", at="2026-12-02T09:06:00+02:00"),
    )
    encoded = serialize_shared_slot_approval_events(history)
    decoded = parse_shared_slot_approval_events(encoded)
    assert decoded == history
    assert serialize_shared_slot_approval_events(decoded) == encoded


def test_event_history_codec_round_trips_empty_history():
    encoded = serialize_shared_slot_approval_events(())
    assert parse_shared_slot_approval_events(encoded) == ()


def test_event_history_codec_rejects_payload_tampering():
    import json

    envelope = json.loads(serialize_shared_slot_approval_events((approve(),)))
    envelope["events"][0]["event"]["approver_id"] = "ALTERED-APPROVER"
    with pytest.raises(SharedSlotLedgerError, match="hash mismatch"):
        parse_shared_slot_approval_events(json.dumps(envelope))


def test_event_history_codec_rejects_truncation_or_head_mismatch():
    import json

    envelope = json.loads(serialize_shared_slot_approval_events((approve(),)))
    envelope["events"] = []
    with pytest.raises(SharedSlotLedgerError, match="head hash mismatch"):
        parse_shared_slot_approval_events(json.dumps(envelope))


def test_event_history_codec_rejects_unknown_envelope_fields():
    import json

    envelope = json.loads(serialize_shared_slot_approval_events((approve(),)))
    envelope["unrecognized"] = "must fail closed"
    with pytest.raises(SharedSlotLedgerError, match="envelope fields"):
        parse_shared_slot_approval_events(json.dumps(envelope))


def test_event_history_codec_rejects_unknown_event_fields():
    import json

    envelope = json.loads(serialize_shared_slot_approval_events((approve(),)))
    envelope["events"][0]["event"]["unrecognized"] = "must fail closed"
    with pytest.raises(SharedSlotLedgerError, match="event fields differ"):
        parse_shared_slot_approval_events(json.dumps(envelope))


def test_event_history_codec_rejects_duplicate_json_object_keys():
    with pytest.raises(SharedSlotLedgerError, match="Duplicate key"):
        parse_shared_slot_approval_events(
            '{"schema_version":1,"schema_version":1,"events":[],"head_hash":"x"}'
        )


def test_event_history_codec_rejects_reordered_or_modified_chain_link():
    import json

    history = (approve("EV-1"), approve(
        "EV-2", at="2026-12-02T09:01:00+02:00"
    ))
    envelope = json.loads(serialize_shared_slot_approval_events(history))
    envelope["events"][1]["previous_hash"] = "sha256:wrong"
    with pytest.raises(SharedSlotLedgerError, match="chain link mismatch"):
        parse_shared_slot_approval_events(json.dumps(envelope))


def test_event_history_codec_rejects_duplicate_event_ids_before_serializing():
    with pytest.raises(SharedSlotLedgerError, match="Duplicate"):
        serialize_shared_slot_approval_events((approve("EV-1"), approve("ev-1")))
