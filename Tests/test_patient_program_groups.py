from datetime import time

import pytest

from rehab_core.programme_mapping import ProgrammeMappingError
from rehab_excel.patient_program_groups import (
    GroupedTreatmentProgram,
    WeeklySlotRecord,
    expand_grouped_program,
    serialize_editor_groups,
)


def test_grouped_program_expands_positional_clock_day_groups_losslessly():
    records = expand_grouped_program(
        [
            GroupedTreatmentProgram(
                patient_id="P001",
                treatment="Εργο",
                clock_groups="09:00/11:15",
                weekday_groups="ΔΕ-ΤΕ/ΤΡ-ΠΕ",
            )
        ],
        source_cells={"Εργο": "G2"},
    )

    assert [item.as_sheet_row() for item in records] == [
        ("P001", "Εργο", "ΔΕ", time(9, 0), None, "G2"),
        ("P001", "Εργο", "ΤΕ", time(9, 0), None, "G2"),
        ("P001", "Εργο", "ΤΡ", time(11, 15), None, "G2"),
        ("P001", "Εργο", "ΠΕ", time(11, 15), None, "G2"),
    ]


def test_grouped_program_keeps_manual_non_physio_name_as_metadata():
    records = expand_grouped_program(
        [
            GroupedTreatmentProgram(
                patient_id="P001",
                treatment="Ψυχ",
                clock_groups="10:00/12:00",
                weekday_groups="ΔΕ/ΠΑ",
                therapist_groups="Όνομα χειροκίνητο",
            )
        ],
        source_cells={"Ψυχ": "J2"},
    )

    assert [item.therapist_name for item in records] == [
        "Όνομα χειροκίνητο",
        "Όνομα χειροκίνητο",
    ]


@pytest.mark.parametrize(
    ("clocks", "days"),
    [
        ("09:00/11:00", "ΔΕ-ΤΕ"),
        ("09:00", "ΔΕ/ΤΕ"),
        ("09:00//11:00", "ΔΕ/ΤΕ/ΠΕ"),
    ],
)
def test_grouped_program_rejects_misaligned_or_empty_groups(clocks, days):
    with pytest.raises(ProgrammeMappingError):
        GroupedTreatmentProgram(
            "P001", "Εργο", clocks, days
        ).to_weekly_entries(source_cell="G2")


def test_grouped_program_requires_physio_provider_but_not_ergo_provider():
    with pytest.raises(ProgrammeMappingError):
        GroupedTreatmentProgram(
            "P001", "ΦΘ", "09:00", "ΔΕ"
        ).to_weekly_entries(source_cell="G2")

    records = GroupedTreatmentProgram(
        "P001", "Εργο", "09:00", "ΔΕ"
    ).to_weekly_entries(source_cell="G2")
    assert len(records) == 1
    assert records[0].therapist_name is None


def test_grouped_program_rejects_duplicate_treatment_and_missing_source_mapping():
    with pytest.raises(ProgrammeMappingError, match="Duplicate treatment"):
        expand_grouped_program(
            [
                GroupedTreatmentProgram("P001", "Εργο", "09:00", "ΔΕ"),
                GroupedTreatmentProgram("P001", "Εργο", "11:00", "ΤΡ"),
            ],
            source_cells={"Εργο": "G2"},
        )

    with pytest.raises(ProgrammeMappingError, match="Missing legacy source-cell"):
        expand_grouped_program(
            [GroupedTreatmentProgram("P001", "Εργο", "09:00", "ΔΕ")],
            source_cells={},
        )


def test_grouped_program_rejects_cross_treatment_patient_time_collision():
    with pytest.raises(ProgrammeMappingError, match="Patient slot conflict"):
        expand_grouped_program(
            [
                GroupedTreatmentProgram("P001", "Εργο", "09:00", "ΔΕ"),
                GroupedTreatmentProgram("P001", "Ψυχ", "09:00", "ΔΕ"),
            ],
            source_cells={"Εργο": "G2", "Ψυχ": "J2"},
        )



def test_editor_group_serializer_preserves_order_and_expands_to_weekly_rows():
    program = serialize_editor_groups(
        patient_id="P001",
        treatment="Εργο",
        groups=[
            ("ΔΕ-ΤΕ", "09:00", ""),
            ("ΤΡ-ΠΕ", "11:15", ""),
        ],
    )

    assert program.clock_groups == "09:00/11:15"
    assert program.weekday_groups == "ΔΕ-ΤΕ/ΤΡ-ΠΕ"
    assert program.therapist_groups == ""
    records = expand_grouped_program([program], source_cells={"Εργο": "G2"})
    assert [item.as_sheet_row() for item in records] == [
        ("P001", "Εργο", "ΔΕ", time(9, 0), None, "G2"),
        ("P001", "Εργο", "ΤΕ", time(9, 0), None, "G2"),
        ("P001", "Εργο", "ΤΡ", time(11, 15), None, "G2"),
        ("P001", "Εργο", "ΠΕ", time(11, 15), None, "G2"),
    ]


def test_editor_group_serializer_preserves_optional_provider_group_alignment():
    program = serialize_editor_groups(
        patient_id="P001",
        treatment="Ψυχ",
        groups=[
            ("ΔΕ", "10:00", ""),
            ("ΠΑ", "12:00", "Χειροκίνητο όνομα"),
        ],
    )

    assert program.therapist_groups == "/Χειροκίνητο όνομα"
    records = expand_grouped_program([program], source_cells={"Ψυχ": "J2"})
    assert [item.therapist_name for item in records] == [
        None,
        "Χειροκίνητο όνομα",
    ]


def test_editor_group_serializer_rejects_empty_or_ambiguous_group_values():
    with pytest.raises(ProgrammeMappingError, match="At least one editor group"):
        serialize_editor_groups(patient_id="P001", treatment="Εργο", groups=[])

    with pytest.raises(ProgrammeMappingError, match="requires days and time"):
        serialize_editor_groups(
            patient_id="P001",
            treatment="Εργο",
            groups=[("", "09:00", "")],
        )

    with pytest.raises(ProgrammeMappingError, match="reserved bridge separator"):
        serialize_editor_groups(
            patient_id="P001",
            treatment="Εργο",
            groups=[("ΔΕ", "09:00", "Όνομα/Δεύτερο")],
        )


def test_editor_group_serializer_does_not_hide_missing_required_provider():
    program = serialize_editor_groups(
        patient_id="P001",
        treatment="ΦΘ",
        groups=[
            ("ΔΕ", "09:00", ""),
            ("ΤΕ", "11:00", "Φυσιο 1"),
        ],
    )
    with pytest.raises(ProgrammeMappingError, match="Named therapist required"):
        program.to_weekly_entries(source_cell="G2")
