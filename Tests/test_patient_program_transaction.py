from datetime import time

import pytest
from openpyxl import Workbook

from rehab_excel.patient_program_groups import WeeklySlotRecord
from rehab_excel.patient_program_transaction import (
    PatientProgramTransactionError,
    replace_patient_program_partitions,
)


def _worksheets():
    workbook = Workbook()
    planner = workbook.active
    planner.title = "PATIENT_PLANNER"
    planner.append((
        "PatientID", "ΦΘ_Ώρα", "ΦΘ_Ημέρες", "ΦΘ_Θεραπευτής",
        "Εργο_Ώρα", "Εργο_Ημέρες", "Εργο_Θεραπευτής",
        "Λογο_Ώρα", "Λογο_Ημέρες",
    ))
    planner.append((
        "P001", time(9, 0), "Δε-Τε", "Φυσιο 1",
        time(11, 0), "Τρ-Πε", "Εργοθεραπευτής",
        time(12, 0), "Πα",
    ))
    patients = workbook.create_sheet("PATIENTS")
    patients.append(("PatientID",))
    patients.append(("P001",))
    weekly = workbook.create_sheet("PROGRAM_WEEKLY_SLOTS")
    weekly.append((
        "PatientID", "Treatment", "Weekday", "StartTime", "Therapist", "SourceCell"
    ))
    weekly.append(("P002", "Εργο", "ΔΕ", time(10, 0), "Άλλος", "E3"))
    return planner, weekly, patients


def test_two_sheet_grouped_replacement_clears_legacy_cells_and_writes_all_rows():
    planner, weekly, patients = _worksheets()
    records = {
        "Εργο": (
            WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(9, 0), "Χειροκίνητο", "E2"),
            WeeklySlotRecord("P001", "Εργο", "ΤΕ", time(11, 0), "Χειροκίνητο", "E2"),
        ),
        "Λογο": (
            WeeklySlotRecord("P001", "Λογο", "ΠΑ", time(13, 0), None, "H2"),
        ),
    }

    written = replace_patient_program_partitions(
        planner,
        weekly,
        patients_worksheet=patients,
        patient_id="P001",
        planner_row=2,
        patients_row=2,
        partitions=records,
        inpatient_ids=("P001", "P002"),
    )

    assert written == {"Εργο": (3, 4), "Λογο": (5,)}
    assert [planner.cell(2, col).value for col in (5, 6, 7, 8, 9)] == [
        None, None, None, None, None
    ]
    assert weekly.cell(2, 1).value == "P002"
    assert weekly.cell(3, 1).value == "P001"
    assert weekly.cell(5, 2).value == "Λογο"


def test_multiple_partitions_validate_final_state_not_intermediate_old_rows():
    planner, weekly, patients = _worksheets()
    weekly.append(("P001", "Εργο", "ΔΕ", time(8, 45), None, "E2"))
    weekly.append(("P001", "Λογο", "ΔΕ", time(9, 30), None, "H2"))

    written = replace_patient_program_partitions(
        planner,
        weekly,
        patients_worksheet=patients,
        patient_id="P001",
        planner_row=2,
        patients_row=2,
        partitions={
            "Εργο": (
                WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(9, 30), None, "E2"),
            ),
            "Λογο": (
                WeeklySlotRecord("P001", "Λογο", "ΔΕ", time(10, 15), None, "H2"),
            ),
        },
        inpatient_ids=("P001", "P002"),
    )

    assert written == {"Εργο": (3,), "Λογο": (4,)}
    assert weekly.cell(3, 4).value == time(9, 30)
    assert weekly.cell(4, 4).value == time(10, 15)


def test_two_sheet_grouped_replacement_rolls_back_both_sheets_on_late_conflict():
    planner, weekly, patients = _worksheets()
    planner_before = [
        (planner.cell(2, col).value, planner.cell(2, col).number_format)
        for col in range(1, planner.max_column + 1)
    ]
    weekly_before = [
        tuple((weekly.cell(row, col).value, weekly.cell(row, col).number_format)
              for col in range(1, 7))
        for row in range(1, weekly.max_row + 1)
    ]
    records = {
        "Εργο": (
            WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(9, 0), None, "E2"),
        ),
        # Same patient/day/time as Ergo. The second partition must fail after
        # the first partition has already changed the in-memory weekly sheet.
        "Λογο": (
            WeeklySlotRecord("P001", "Λογο", "ΔΕ", time(9, 0), None, "H2"),
        ),
    }

    with pytest.raises(PatientProgramTransactionError, match="rolled back"):
        replace_patient_program_partitions(
            planner,
            weekly,
            patients_worksheet=patients,
            patient_id="P001",
            planner_row=2,
        patients_row=2,
            partitions=records,
            inpatient_ids=("P001", "P002"),
        )

    planner_after = [
        (planner.cell(2, col).value, planner.cell(2, col).number_format)
        for col in range(1, planner.max_column + 1)
    ]
    weekly_after = [
        tuple((weekly.cell(row, col).value, weekly.cell(row, col).number_format)
              for col in range(1, 7))
        for row in range(1, weekly.max_row + 1)
    ]
    assert planner_after == planner_before
    assert weekly_after == weekly_before


def test_transaction_rejects_planner_row_for_different_patient_before_any_write():
    planner, weekly, patients = _worksheets()
    before_planner = [planner.cell(2, col).value for col in range(1, planner.max_column + 1)]
    before_weekly = [
        [weekly.cell(row, col).value for col in range(1, 7)]
        for row in range(1, weekly.max_row + 1)
    ]
    with pytest.raises(PatientProgramTransactionError, match="registry row does not belong"):
        replace_patient_program_partitions(
            planner,
            weekly,
            patients_worksheet=patients,
            patient_id="P999",
            planner_row=2,
        patients_row=2,
            partitions={
                "Εργο": (
                    WeeklySlotRecord("P999", "Εργο", "ΔΕ", time(9, 0), None, "E2"),
                )
            },
            inpatient_ids=("P001", "P002", "P999"),
        )
    assert [planner.cell(2, col).value for col in range(1, planner.max_column + 1)] == before_planner
    assert [
        [weekly.cell(row, col).value for col in range(1, 7)]
        for row in range(1, weekly.max_row + 1)
    ] == before_weekly


def test_transaction_resolves_registry_and_planner_rows_independently():
    planner, weekly, patients = _worksheets()
    patients.insert_rows(2)
    patients["A2"] = "P002"
    patients["A3"] = "P001"

    written = replace_patient_program_partitions(
        planner,
        weekly,
        patients_worksheet=patients,
        patient_id="P001",
        planner_row=2,
        patients_row=3,
        partitions={
            "Εργο": (
                WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(9, 0), None, "E2"),
            )
        },
        inpatient_ids=("P001", "P002"),
    )

    assert written == {"Εργο": (3,)}
    assert planner["E2"].value is None
    assert planner["F2"].value is None
    assert patients["A3"].value == "P001"
    assert patients["A2"].value == "P002"


def test_empty_partition_requires_explicit_clear_authorization():
    planner, weekly, patients = _worksheets()
    with pytest.raises(PatientProgramTransactionError, match="explicit clear_treatments"):
        replace_patient_program_partitions(
            planner,
            weekly,
            patients_worksheet=patients,
            patient_id="P001",
            planner_row=2,
        patients_row=2,
            partitions={"Εργο": ()},
            inpatient_ids=("P001", "P002"),
        )


def test_explicit_clear_removes_only_matching_patient_treatment_and_legacy_cells():
    planner, weekly, patients = _worksheets()
    written = replace_patient_program_partitions(
        planner,
        weekly,
        patients_worksheet=patients,
        patient_id="P001",
        planner_row=2,
        patients_row=2,
        partitions={"Εργο": ()},
        inpatient_ids=("P001", "P002"),
        clear_treatments=("Εργο",),
    )

    assert written == {"Εργο": ()}
    assert all(weekly.cell(3, col).value is None for col in range(1, 7))
    assert weekly.cell(2, 1).value == "P002"
    assert planner["E2"].value is None
    assert planner["F2"].value is None
    assert planner["G2"].value is None


def test_grouped_source_cell_must_match_patient_planner_time_cell():
    planner, weekly, patients = _worksheets()
    records = {
        "Εργο": (
            WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(9, 0), None, "F2"),
        )
    }
    with pytest.raises(PatientProgramTransactionError, match="do not point to E2"):
        replace_patient_program_partitions(
            planner,
            weekly,
            patients_worksheet=patients,
            patient_id="P001",
            planner_row=2,
        patients_row=2,
            partitions=records,
            inpatient_ids=("P001", "P002"),
        )
