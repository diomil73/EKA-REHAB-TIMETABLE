from datetime import time

import pytest
from openpyxl import Workbook

from rehab_excel.patient_program_groups import WeeklySlotRecord
from rehab_excel.weekly_slots_source import HEADERS, read_weekly_slots_sheet
from rehab_excel.weekly_slots_writer import (
    WeeklySlotsWriteError,
    replace_patient_treatment_rows,
)


def _sheet():
    wb = Workbook()
    ws = wb.active
    ws.title = "PROGRAM_WEEKLY_SLOTS"
    ws.append(HEADERS)
    ws.append(("P001", "Εργο", "ΔΕ", time(9, 0), None, "G2"))
    ws.append(("P002", "Λογο", "ΤΡ", time(10, 0), None, "H3"))
    return ws


def test_writer_replaces_only_target_partition_and_preserves_other_patients():
    ws = _sheet()
    records = (
        WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(11, 0), "Χειροκίνητο", "G2"),
        WeeklySlotRecord("P001", "Εργο", "ΠΕ", time(12, 0), "Χειροκίνητο", "G2"),
    )

    rows = replace_patient_treatment_rows(
        ws, patient_id="P001", treatment="Εργο",
        records=records, inpatient_ids=("P001", "P002"),
    )

    assert rows == (2, 4)
    assert tuple(ws.cell(2, col).value for col in range(1, 7)) == records[0].as_sheet_row()
    assert tuple(ws.cell(4, col).value for col in range(1, 7)) == records[1].as_sheet_row()
    reread = read_weekly_slots_sheet(ws, inpatient_ids=("P001", "P002"))
    assert len(reread) == 3
    assert ws.cell(3, 1).value == "P002"


def test_writer_rejects_empty_clear_and_mismatched_partition_without_changes():
    ws = _sheet()
    before = [tuple(ws.cell(row, col).value for col in range(1, 7)) for row in range(1, 4)]

    with pytest.raises(WeeklySlotsWriteError, match="Empty replacement"):
        replace_patient_treatment_rows(
            ws, patient_id="P001", treatment="Εργο",
            records=(), inpatient_ids=("P001", "P002"),
        )
    with pytest.raises(WeeklySlotsWriteError, match="different patient"):
        replace_patient_treatment_rows(
            ws, patient_id="P001", treatment="Εργο",
            records=(WeeklySlotRecord("P002", "Εργο", "ΔΕ", time(11), None, "G2"),),
            inpatient_ids=("P001", "P002"),
        )

    after = [tuple(ws.cell(row, col).value for col in range(1, 7)) for row in range(1, 4)]
    assert after == before


def test_writer_allows_explicit_clear_of_exact_patient_treatment_partition():
    ws = _sheet()
    before_other = tuple(ws.cell(3, col).value for col in range(1, 7))

    rows = replace_patient_treatment_rows(
        ws,
        patient_id="P001",
        treatment="Εργο",
        records=(),
        inpatient_ids=("P001", "P002"),
        allow_clear=True,
    )

    assert rows == ()
    assert all(ws.cell(2, col).value is None for col in range(1, 7))
    assert tuple(ws.cell(3, col).value for col in range(1, 7)) == before_other
    reread = read_weekly_slots_sheet(ws, inpatient_ids=("P001", "P002"))
    assert [(item.patient_id, item.treatment) for item in reread] == [("P002", "Λογο")]


def test_writer_explicit_clear_rolls_back_when_unrelated_weekly_source_is_invalid():
    ws = _sheet()
    ws.append(("P002", "Unknown", "ΔΕ", time(12), None, "X1"))
    before = [
        tuple(ws.cell(row, col).value for col in range(1, 7))
        for row in range(1, ws.max_row + 1)
    ]

    with pytest.raises(WeeklySlotsWriteError, match="not safe to edit"):
        replace_patient_treatment_rows(
            ws,
            patient_id="P001",
            treatment="Εργο",
            records=(),
            inpatient_ids=("P001", "P002"),
            allow_clear=True,
        )

    after = [
        tuple(ws.cell(row, col).value for col in range(1, 7))
        for row in range(1, ws.max_row + 1)
    ]
    assert after == before


def test_writer_fails_closed_on_cross_specialty_conflict_and_rolls_back():
    ws = _sheet()
    # The conflicting appointment must belong to the SAME patient. The
    # original fixture's P002 appointment cannot block P001.
    ws.append(("P001", "Λογο", "ΤΡ", time(10), None, "H4"))
    before = [
        tuple(ws.cell(row, col).value for col in range(1, 7))
        for row in range(1, 5)
    ]

    with pytest.raises(WeeklySlotsWriteError, match="rolled back"):
        replace_patient_treatment_rows(
            ws, patient_id="P001", treatment="Εργο",
            records=(WeeklySlotRecord("P001", "Εργο", "ΤΡ", time(10), None, "G2"),),
            inpatient_ids=("P001", "P002"),
        )

    after = [
        tuple(ws.cell(row, col).value for col in range(1, 7))
        for row in range(1, 5)
    ]
    assert after == before


def test_writer_rejects_unknown_inpatient_before_modifying_rows():
    ws = _sheet()
    before = [tuple(ws.cell(row, col).value for col in range(1, 7)) for row in range(1, 4)]
    with pytest.raises(WeeklySlotsWriteError, match="not safe to edit"):
        replace_patient_treatment_rows(
            ws, patient_id="P001", treatment="Εργο",
            records=(WeeklySlotRecord("P001", "Εργο", "ΔΕ", time(11), None, "G2"),),
            inpatient_ids=("P002",),
        )
    after = [tuple(ws.cell(row, col).value for col in range(1, 7)) for row in range(1, 4)]
    assert after == before
