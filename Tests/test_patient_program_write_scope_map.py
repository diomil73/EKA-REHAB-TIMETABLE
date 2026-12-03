import re

from rehab_core.application_access_policy import AccessRole, WriteScope
from rehab_core.patient_program_write_scope_map import (
    MASTER_COLUMN_WRITE_SCOPES,
    TREATMENT_WRITE_SCOPES,
    can_edit_master_column,
    can_edit_treatment,
    scope_for_master_column,
    scope_for_treatment,
)


def test_canonical_patient_program_treatments_map_to_exact_write_scopes():
    assert TREATMENT_WRITE_SCOPES == {
        "ΦΘ": WriteScope.PHYSIOTHERAPY,
        "Ρομποτικό": WriteScope.ROBOTICS,
        "Πισίνα": WriteScope.POOL,
        "Ανακλινόμενο": WriteScope.RECLINING,
        "Εργο": WriteScope.OCCUPATIONAL_THERAPY,
        "Λογο": WriteScope.SPEECH_THERAPY,
        "ΕΦΑ": WriteScope.SPECIAL_PE,
        "Ψυχ": WriteScope.PSYCHOLOGY,
    }


def test_master_treatment_columns_map_to_the_operator_write_scopes():
    assert MASTER_COLUMN_WRITE_SCOPES == {
        4: WriteScope.PHYSIOTHERAPY,
        5: WriteScope.ROBOTICS,
        6: WriteScope.POOL,
        7: WriteScope.RECLINING,
        8: WriteScope.OCCUPATIONAL_THERAPY,
        9: WriteScope.SPEECH_THERAPY,
        10: WriteScope.SPECIAL_PE,
        11: WriteScope.PSYCHOLOGY,
        12: WriteScope.AFTERNOON_PROGRAM,
    }


def test_physio_can_edit_only_its_four_patient_program_treatments():
    allowed = {"ΦΘ", "Ρομποτικό", "Πισίνα", "Ανακλινόμενο"}
    for treatment in TREATMENT_WRITE_SCOPES:
        assert can_edit_treatment(
            AccessRole.PHYSIOTHERAPIST, treatment
        ) is (treatment in allowed)


def test_each_specialty_can_edit_only_its_own_program_treatment():
    cases = {
        AccessRole.OCCUPATIONAL_THERAPIST: "Εργο",
        AccessRole.SPEECH_THERAPIST: "Λογο",
        AccessRole.PSYCHOLOGIST: "Ψυχ",
        AccessRole.SPECIAL_PE_INSTRUCTOR: "ΕΦΑ",
    }
    for role, treatment in cases.items():
        for candidate in TREATMENT_WRITE_SCOPES:
            assert can_edit_treatment(role, candidate) is (candidate == treatment)


def test_master_column_write_scope_matches_treatment_scope():
    treatment_columns = {
        "ΦΘ": 4,
        "Ρομποτικό": 5,
        "Πισίνα": 6,
        "Ανακλινόμενο": 7,
        "Εργο": 8,
        "Λογο": 9,
        "ΕΦΑ": 10,
        "Ψυχ": 11,
    }
    for treatment, column in treatment_columns.items():
        assert scope_for_master_column(column) is scope_for_treatment(treatment)


def test_afternoon_program_is_a_separate_master_scope_not_a_patient_program_treatment():
    assert scope_for_master_column(12) is WriteScope.AFTERNOON_PROGRAM
    assert "Απογευματινό πρόγραμμα" not in TREATMENT_WRITE_SCOPES


def test_superuser_can_edit_all_known_and_future_treatment_scopes():
    for treatment in TREATMENT_WRITE_SCOPES:
        assert can_edit_treatment(AccessRole.SUPERUSER, treatment)
    assert can_edit_treatment(AccessRole.SUPERUSER, "future treatment")
    assert can_edit_master_column(AccessRole.SUPERUSER, 99)


def test_observers_cannot_edit_treatment_or_master_column():
    for role in (AccessRole.OBSERVER, AccessRole.ADMINISTRATOR_OBSERVER):
        assert not any(can_edit_treatment(role, t) for t in TREATMENT_WRITE_SCOPES)
        assert not any(can_edit_master_column(role, c) for c in MASTER_COLUMN_WRITE_SCOPES)


def test_unknown_treatment_and_column_fail_closed_for_non_superusers():
    for role in AccessRole:
        if role is AccessRole.SUPERUSER:
            continue
        assert not can_edit_treatment(role, "unknown treatment")
        assert not can_edit_master_column(role, 99)
    assert scope_for_treatment(" ΦΘ ") is WriteScope.PHYSIOTHERAPY
    assert scope_for_master_column(True) is None


def test_mapping_matches_native_vba_patient_program_transaction_columns():
    from rehab_excel.patient_program_transaction_vba import (
        PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
    )

    code = PATIENT_PROGRAM_TRANSACTION_MODULE_CODE
    source_map = {
        treatment: int(column)
        for treatment, column in re.findall(
            r'Case "([^"]+)": TxMasterColumn = (\d+)', code
        )
    }
    assert source_map == {
        "ΦΘ": 4,
        "Ρομποτικό": 5,
        "Πισίνα": 6,
        "Ανακλινόμενο": 7,
        "Εργο": 8,
        "Λογο": 9,
        "ΕΦΑ": 10,
        "Ψυχ": 11,
    }
