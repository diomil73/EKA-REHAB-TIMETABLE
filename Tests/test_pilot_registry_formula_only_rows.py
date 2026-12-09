"""Synthetic regression for ID formulas in the empty PATIENTS template."""
from __future__ import annotations

from openpyxl import Workbook

from tools.audit_pilot_source_readiness import (
    _is_real_patient_registry_row,
    inspect_source,
)


def test_549_formula_only_rows_are_not_patients(tmp_path):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "PATIENTS"
    sheet.append(["PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση"])
    for i in range(2, 551):
        sheet.cell(i, 1, f'=IF(C{i}="", "", ROW())')
    for name in ("MASTER_SCHEDULE", "DAILY_INPUT", "THERAPIST_DAILY"):
        wb.create_sheet(name)
    path = tmp_path / "synthetic_empty_registry.xlsx"
    wb.save(path)
    result = inspect_source(path)
    assert result["patient_registry_rows"] == 0
    assert result["incomplete_registry_rows"] == 0
    assert result["history_rows"] == 0
    assert "EMPTY_OR_MISSING_PATIENT_REGISTRY" in result["issues"]
    assert "INCOMPLETE_PATIENT_REGISTRY_ROWS" not in result["issues"]


def test_partial_records_are_not_ignored(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "PATIENTS"
    ws.append(["PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση"])
    ws.append(['=IF(C2="", "", ROW())', "A1", None, None, None])
    ws.append([None, None, None, "ΝΑΙ", None])
    ws.append(["P123", None, None, None, None])
    ws.append(['=IF(C5="", "", ROW())', None, None, None, None])
    for name in ("MASTER_SCHEDULE", "DAILY_INPUT", "THERAPIST_DAILY"):
        wb.create_sheet(name)
    path = tmp_path / "synthetic_partial_registry.xlsx"
    wb.save(path)
    result = inspect_source(path)
    assert result["patient_registry_rows"] == 3
    assert result["incomplete_registry_rows"] == 3
    assert "INCOMPLETE_PATIENT_REGISTRY_ROWS" in result["issues"]


def test_formula_only_vs_literal_id_and_non_id_fields():
    assert not _is_real_patient_registry_row(('=IF(C2="", "", ROW())', None, None, None, None))
    assert not _is_real_patient_registry_row((None, None, None, None, None))
    assert _is_real_patient_registry_row(("P001", None, None, None, None))
    assert _is_real_patient_registry_row(('=IF(C2="", "", ROW())', None, "synthetic patient", None, None))
    assert _is_real_patient_registry_row((None, None, None, None, "ACTIVE"))
