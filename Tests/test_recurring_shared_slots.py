from datetime import time

import pytest

from rehab_core.day_patterns import RehabWeekday
from rehab_core.models import BaseScheduleEntry
from rehab_core.recurring_shared_slots import (
    RecurringSharedSlotApproval,
    RecurringSharedSlotError,
    parse_recurring_shared_slot_approvals,
    review_recurring_shared_slot_records,
    review_recurring_shared_slots,
)


def entry(patient, *, treatment="ΦΘ", start=time(9), days="Δ", provider="SYNTH-PT", row=None):
    return BaseScheduleEntry(
        row or f"ROW-{patient}-{treatment}",
        patient,
        treatment,
        start,
        days,
        provider,
    )


def approval(
    *patients,
    weekday=RehabWeekday.MONDAY,
    start=time(9),
    duration=45,
    provider="SYNTH-PT",
    treatment_classes=frozenset({"ΦΘ"}),
    decision="APPROVED_SHARED",
    provenance="SYNTHETIC-OPERATOR-APPROVAL-001",
):
    return RecurringSharedSlotApproval(
        provider,
        weekday,
        start,
        duration,
        frozenset(patients),
        treatment_classes,
        decision,
        provenance,
    )


def test_no_shared_slot_needs_no_approval():
    assert review_recurring_shared_slots((entry("SYNTH-P1"),)).ready


def test_exact_same_time_same_provider_requires_exact_member_approval():
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2"))
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(rows)
    report = review_recurring_shared_slots(
        rows, (approval("SYNTH-P1", "SYNTH-P2"),)
    )
    assert report.ready
    assert report.shared_slot_count == report.matched_approval_count == 1


def test_approval_is_scoped_to_each_exact_weekday():
    rows = (entry("SYNTH-P1", days="Δ-Τρ"), entry("SYNTH-P2", days="Δ-Τρ"))
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(
            rows, (approval("SYNTH-P1", "SYNTH-P2"),)
        )
    report = review_recurring_shared_slots(
        rows,
        (
            approval("SYNTH-P1", "SYNTH-P2", weekday=RehabWeekday.MONDAY),
            approval("SYNTH-P1", "SYNTH-P2", weekday=RehabWeekday.TUESDAY),
        ),
    )
    assert report.ready
    assert report.shared_slot_count == 2


@pytest.mark.parametrize("members", [
    ("SYNTH-P1",),
    ("SYNTH-P1", "SYNTH-P3"),
    ("SYNTH-P1", "SYNTH-P2", "SYNTH-P3"),
])
def test_missing_or_stale_exact_membership_is_rejected(members):
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2"))
    if len(members) < 2:
        with pytest.raises(RecurringSharedSlotError):
            approval(*members)
    else:
        with pytest.raises(RecurringSharedSlotError):
            review_recurring_shared_slots(rows, (approval(*members),))


def test_duplicate_approval_is_rejected():
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2"))
    exact = approval("SYNTH-P1", "SYNTH-P2")
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(rows, (exact, exact))


def test_stale_approval_is_rejected_when_shared_group_dissolves():
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(
            (entry("SYNTH-P1"),),
            (approval("SYNTH-P1", "SYNTH-P2"),),
        )


def test_different_provider_does_not_form_shared_slot():
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2", provider="SYNTH-OTHER"))
    assert review_recurring_shared_slots(rows).ready


def test_different_weekday_does_not_form_shared_slot():
    rows = (entry("SYNTH-P1", days="Δ"), entry("SYNTH-P2", days="Τρ"))
    assert review_recurring_shared_slots(rows).ready


def test_staggered_partial_overlap_is_rejected_even_with_same_time_approval():
    rows = (
        entry("SYNTH-P1", start=time(9)),
        entry("SYNTH-P2", start=time(9, 15)),
    )
    with pytest.raises(RecurringSharedSlotError, match="Staggered"):
        review_recurring_shared_slots(
            rows, (approval("SYNTH-P1", "SYNTH-P2"),)
        )


def test_approval_with_wrong_duration_is_rejected_as_stale():
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2"))
    with pytest.raises(RecurringSharedSlotError, match="Missing, stale"):
        review_recurring_shared_slots(
            rows,
            (approval("SYNTH-P1", "SYNTH-P2", duration=30),),
        )


def test_robot_provider_uses_same_physiotherapist_shared_slot_rule():
    rows = (
        entry("SYNTH-P1", treatment="Ρομποτικό"),
        entry("SYNTH-P2", treatment="ΦΘ"),
    )
    report = review_recurring_shared_slots(
        rows,
        (approval(
            "SYNTH-P1",
            "SYNTH-P2",
            treatment_classes=frozenset({"ΦΘ", "Ρομποτικό"}),
        ),),
    )
    assert report.ready


def test_optional_display_roles_do_not_reserve_physio_capacity():
    rows = (
        entry("SYNTH-P1", treatment="Εργοθεραπεία"),
        entry("SYNTH-P2", treatment="Λογοθεραπεία"),
        entry("SYNTH-P3", treatment="Ψυχολογία"),
    )
    assert review_recurring_shared_slots(rows).ready


def test_wrong_provider_or_time_approval_is_stale():
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2"))
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(
            rows, (approval("SYNTH-P1", "SYNTH-P2", provider="SYNTH-OTHER"),)
        )
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(
            rows, (approval("SYNTH-P1", "SYNTH-P2", start=time(9, 15)),)
        )


def test_patient_identifiers_are_not_disclosed_in_failure_message():
    with pytest.raises(RecurringSharedSlotError) as failure:
        review_recurring_shared_slots((entry("SYNTH-P1"), entry("SYNTH-P2")))
    assert "SYNTH-P1" not in str(failure.value)
    assert "SYNTH-P2" not in str(failure.value)

    
def test_approval_is_bound_to_exact_treatment_class_set():
    rows = (
        entry("SYNTH-P1", treatment="Ρομποτικό"),
        entry("SYNTH-P2", treatment="ΦΘ"),
    )
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slots(
            rows,
            (approval(
                "SYNTH-P1",
                "SYNTH-P2",
                treatment_classes=frozenset({"ΦΘ"}),
            ),),
        )
    report = review_recurring_shared_slots(
        rows,
        (approval(
            "SYNTH-P1",
            "SYNTH-P2",
            treatment_classes=frozenset({"ΦΘ", "Ρομποτικό"}),
        ),),
    )
    assert report.ready


@pytest.mark.parametrize("decision,provenance", [
    ("PENDING", "SYNTHETIC-APPROVAL-002"),
    ("APPROVED_SHARED", ""),
])
def test_approval_requires_explicit_approved_decision_and_provenance(decision, provenance):
    with pytest.raises(RecurringSharedSlotError, match="Invalid"):
        approval(
            "SYNTH-P1",
            "SYNTH-P2",
            decision=decision,
            provenance=provenance,
        )


def test_approval_cannot_use_boolean_as_duration():
    with pytest.raises(RecurringSharedSlotError, match="Invalid"):
        approval("SYNTH-P1", "SYNTH-P2", duration=True)


def approval_record(**overrides):
    record = {
        "Therapist": "SYNTH-PT",
        "Weekday": "Δ",
        "StartTime": "09:00",
        "DurationMinutes": 45,
        "PatientIDs": "SYNTH-P1;SYNTH-P2",
        "ResourceRole": "PHYSIOTHERAPIST",
        "TreatmentClasses": "ΦΘ",
        "Decision": "APPROVED_SHARED",
        "Provenance": "SYNTHETIC-OPERATOR-APPROVAL-001",
    }
    record.update(overrides)
    return record


def test_canonical_approval_record_parser_accepts_exact_record():
    parsed = parse_recurring_shared_slot_approvals((approval_record(),))
    assert parsed == (approval("SYNTH-P1", "SYNTH-P2"),)


@pytest.mark.parametrize("changes", [
    {"PatientIDs": "SYNTH-P1;SYNTH-P1"},
    {"TreatmentClasses": "ΦΘ;UNKNOWN"},
    {"Weekday": "Δ-Τρ"},
    {"DurationMinutes": True},
    {"StartTime": "09:00:30"},
    {"Decision": "PENDING"},
    {"Provenance": ""},
    {"ResourceRole": "DISPLAY_ONLY"},
])
def test_canonical_approval_record_parser_rejects_malformed_or_unauthorized_record(changes):
    with pytest.raises(RecurringSharedSlotError):
        parse_recurring_shared_slot_approvals((approval_record(**changes),))


@pytest.mark.parametrize("missing", [
    "Therapist",
    "Weekday",
    "StartTime",
    "DurationMinutes",
    "PatientIDs",
    "ResourceRole",
    "TreatmentClasses",
    "Decision",
    "Provenance",
])
def test_canonical_approval_record_parser_rejects_missing_field(missing):
    record = approval_record()
    del record[missing]
    with pytest.raises(RecurringSharedSlotError, match="fields differ"):
        parse_recurring_shared_slot_approvals((record,))


def test_canonical_approval_record_parser_rejects_unrecognized_field():
    with pytest.raises(RecurringSharedSlotError, match="fields differ"):
        parse_recurring_shared_slot_approvals(
            (approval_record(Unexpected="not allowed"),)
        )


def test_canonical_approval_record_parser_ignores_blank_rows():
    parsed = parse_recurring_shared_slot_approvals(
        (approval_record(), {key: None for key in approval_record()})
    )
    assert len(parsed) == 1


def test_approval_rejects_noncanonical_patient_identifiers():
    with pytest.raises(RecurringSharedSlotError, match="Invalid"):
        approval("SYNTH-P1", " SYNTH-P2")


def test_approval_rejects_casefold_duplicate_patient_identifiers():
    with pytest.raises(RecurringSharedSlotError, match="Invalid"):
        approval("SYNTH-P1", "synth-p1")


def test_record_review_entrypoint_composes_parser_and_shared_slot_validator():
    rows = (entry("SYNTH-P1"), entry("SYNTH-P2"))
    report = review_recurring_shared_slot_records(
        rows, (approval_record(),)
    )
    assert report.ready
    with pytest.raises(RecurringSharedSlotError):
        review_recurring_shared_slot_records(rows, ())


@pytest.mark.parametrize("changes", [
    {"PatientIDs": "SYNTH-P1; SYNTH-P2"},
    {"PatientIDs": "SYNTH-P1;synth-p1"},
    {"TreatmentClasses": "ΦΘ;φθ"},
    {"TreatmentClasses": "ΦΘ; Ρομποτικό"},
])
def test_canonical_parser_rejects_noncanonical_or_casefold_duplicate_tokens(changes):
    with pytest.raises(RecurringSharedSlotError):
        parse_recurring_shared_slot_approvals((approval_record(**changes),))


@pytest.mark.parametrize("time_value", [
    __import__("datetime").time(9, 0, 1),
    __import__("datetime").time(9, 0, 0, 1),
    __import__("datetime").datetime(2026, 12, 2, 9, 0, 1),
])
def test_canonical_parser_rejects_second_or_microsecond_time_objects(time_value):
    with pytest.raises(RecurringSharedSlotError, match="minute-precision"):
        parse_recurring_shared_slot_approvals(
            (approval_record(StartTime=time_value),)
        )
