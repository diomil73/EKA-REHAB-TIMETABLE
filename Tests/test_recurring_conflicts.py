from datetime import time

from rehab_core.models import BaseScheduleEntry, Patient
from rehab_core.recurring_conflicts import find_recurring_therapist_conflicts


def test_same_therapist_time_and_overlapping_days_is_conflict():
    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(9, 15), "Δ-Τε", "Χρήστου"),
    ]
    patients = [Patient("P1", "ΔΙΑΤΣΙΝΤΟΣ"), Patient("P2", "ΠΑΠΑΓΕΩΡΓΙΟΥ")]

    conflicts = find_recurring_therapist_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 15),
        day_pattern="Δ-Π",
        existing_entries=entries,
        patients=patients,
    )

    assert len(conflicts) == 1
    conflict = conflicts[0]
    assert conflict.therapist_id == "Χρήστου"
    assert conflict.existing_patient_name == "ΔΙΑΤΣΙΝΤΟΣ"
    assert conflict.new_patient_name == "ΠΑΠΑΓΕΩΡΓΙΟΥ"
    assert conflict.start_time == time(9, 15)


def test_provider_name_accent_spacing_and_period_variants_still_conflict():
    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(10, 0), "Δε-Τε", "Ν. Πέτσιος"),
    ]

    conflicts = find_recurring_therapist_conflicts(
        patient_id="P2",
        therapist_id="Ν Πετσιος",
        start_time=time(10, 0),
        day_pattern="Τε-Πα",
        existing_entries=entries,
    )

    assert len(conflicts) == 1
    assert conflicts[0].existing_base_entry_id == "E1"


def test_non_overlapping_days_are_not_conflict():
    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(9, 15), "Δ-Τε", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 15),
        day_pattern="Τρ-Π",
        existing_entries=entries,
    )

    assert conflicts == ()


def test_edit_can_ignore_current_recurring_entry():
    entries = [
        BaseScheduleEntry("CURRENT", "P2", "ΦΘ", time(9, 15), "Δ-Τε", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 15),
        day_pattern="Δ-Τε",
        existing_entries=entries,
        ignore_base_entry_id="CURRENT",
    )

    assert conflicts == ()


def test_interval_conflict_detects_partial_overlap_between_patients():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(9, 0), "Δ-Τε", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 30),
        duration_minutes=45,
        day_pattern="Δ-Π",
        existing_entries=entries,
    )

    assert len(conflicts) == 1
    assert conflicts[0].existing_base_entry_id == "E1"
    assert conflicts[0].start_time == time(9, 0)


def test_interval_conflict_allows_touching_endpoints():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(9, 0), "Δ", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 45),
        duration_minutes=45,
        day_pattern="Δ",
        existing_entries=entries,
    )

    assert conflicts == ()


def test_interval_conflict_uses_30_minute_reclined_duration():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("E1", "P1", "Ανακλινόμενο", time(9, 0), "Δ", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 30),
        duration_minutes=45,
        day_pattern="Δ",
        existing_entries=entries,
    )

    assert conflicts == ()


def test_interval_conflict_keeps_existing_same_patient_schedule_out_of_cross_patient_check():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("E1", "P2", "ΦΘ", time(9, 0), "Δ", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 15),
        duration_minutes=45,
        day_pattern="Δ",
        existing_entries=entries,
    )

    assert conflicts == ()


def test_interval_conflict_rejects_non_positive_duration():
    import pytest
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    with pytest.raises(ValueError, match="positive"):
        find_recurring_therapist_interval_conflicts(
            patient_id="P2",
            therapist_id="Χρήστου",
            start_time=time(9, 0),
            duration_minutes=0,
            day_pattern="Δ",
            existing_entries=[],
        )


def test_interval_conflict_allows_non_overlapping_weekdays():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(9, 0), "Δ-Τε", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 30),
        duration_minutes=45,
        day_pattern="Τρ-Π",
        existing_entries=entries,
    )

    assert conflicts == ()


def test_interval_conflict_normalizes_provider_accent_spacing_and_period():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("E1", "P1", "ΦΘ", time(9, 0), "Δ", "Ν. Πέτσιος"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Ν Πετσιος",
        start_time=time(9, 15),
        duration_minutes=45,
        day_pattern="Δ",
        existing_entries=entries,
    )

    assert len(conflicts) == 1
    assert conflicts[0].existing_base_entry_id == "E1"


def test_interval_conflict_treats_robot_provider_as_reserved_physiotherapist_capacity():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("ROBOT-E1", "P1", "Ρομποτικό", time(9, 0), "Δ-Τε", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 15),
        duration_minutes=45,
        day_pattern="Δ-Π",
        existing_entries=entries,
    )

    assert len(conflicts) == 1
    assert conflicts[0].existing_base_entry_id == "ROBOT-E1"
    assert conflicts[0].existing_patient_id == "P1"


def test_interval_conflict_does_not_treat_optional_display_provider_as_physio_reservation():
    from rehab_core.recurring_conflicts import (
        find_recurring_therapist_interval_conflicts,
    )

    entries = [
        BaseScheduleEntry("OT-E1", "P1", "Εργοθεραπεία", time(9, 0), "Δ-Τε", "Χρήστου"),
        BaseScheduleEntry("ST-E1", "P3", "Λογοθεραπεία", time(9, 0), "Δ-Τε", "Χρήστου"),
        BaseScheduleEntry("PSY-E1", "P4", "Ψυχολογία", time(9, 0), "Δ-Τε", "Χρήστου"),
    ]

    conflicts = find_recurring_therapist_interval_conflicts(
        patient_id="P2",
        therapist_id="Χρήστου",
        start_time=time(9, 15),
        duration_minutes=45,
        day_pattern="Δ-Π",
        existing_entries=entries,
    )

    assert conflicts == ()
