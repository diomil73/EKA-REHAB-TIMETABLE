from datetime import time

import pytest

from rehab_core.programme_mapping import ProgrammeMappingError
from rehab_excel.patient_program_groups import (
    GroupedTreatmentProgram,
    WeeklySlotRecord,
    expand_grouped_program,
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
