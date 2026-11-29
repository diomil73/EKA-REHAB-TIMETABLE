from __future__ import annotations

import importlib.util
from pathlib import Path

from openpyxl import Workbook
import pytest


MODULE_PATH = (
    Path(__file__).resolve().parents[1]
    / "Python"
    / "tools"
    / "inspect_disposable_treatment_catalogue.py"
)
SPEC = importlib.util.spec_from_file_location("inspect_disposable_treatment_catalogue", MODULE_PATH)
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC and SPEC.loader
SPEC.loader.exec_module(MODULE)


def _workbook(path: Path) -> None:
    wb = Workbook()
    settings = wb.active
    settings.title = "SETTINGS"
    settings.cell(1, 5, "THERAPIES")
    settings.cell(2, 5, "ΦΘ")
    settings.cell(3, 5, "Εργο")
    settings.cell(4, 9, "PSYCHOLOGISTS")
    settings.cell(5, 9, "FICTIONAL PROVIDER")
    planner = wb.create_sheet("PATIENT_PLANNER")
    headers = [
        "PatientID", "Ασθενής", "ΦΘ_Ώρα", "ΦΘ_Ημέρες",
        "ΦΘ_Θεραπευτής", "Εργο_Ώρα", "Εργο_Ημέρες", "Εργο_Θεραπευτής",
        "Ψυχ_Ώρα", "Ψυχ_Ημέρες", "Ψυχ_Ψυχολόγος",
    ]
    for column, value in enumerate(headers, start=1):
        planner.cell(1, column, value)
    planner.cell(2, 1, "PRIVATE-ID-MUST-NOT-LEAK")
    planner.cell(2, 2, "PRIVATE-NAME-MUST-NOT-LEAK")
    planner.cell(3, 1, "FICTIONAL-ID")
    planner.cell(3, 2, "FICTIONAL PATIENT")
    wb.save(path)
    wb.close()


def test_readonly_catalogue_audit_reports_only_schema_and_aggregate_counts(tmp_path, capsys):
    source = tmp_path / "fixture.xlsm"
    _workbook(source)
    before = MODULE._sha256(source)

    report = MODULE.inspect_workbook(source)

    assert report["settings_treatment_catalogue"] == ["ΦΘ", "Εργο"]
    assert report["psychologists_column_i_nonempty_count"] == 2
    assert report["patient_planner_data_rows"] == 2
    assert report["patients_registry_data_rows"] is None
    assert report["treatment_planner_schema"]["Ψυχ"]["headers_missing"] == []
    assert report["treatment_planner_schema"]["Πισίνα"]["headers_missing"]
    assert report["source_unchanged"] is True
    assert MODULE._sha256(source) == before
    captured = capsys.readouterr()
    assert "PRIVATE-ID-MUST-NOT-LEAK" not in captured.out
    assert "PRIVATE-NAME-MUST-NOT-LEAK" not in captured.out


def test_missing_application_sheets_fail_closed(tmp_path):
    source = tmp_path / "incomplete.xlsx"
    wb = Workbook()
    wb.active.title = "OTHER"
    wb.save(source)
    wb.close()

    with pytest.raises(ValueError, match="Required application sheets are missing"):
        MODULE.inspect_workbook(source)


def test_catalogue_audit_detects_duplicate_headers_without_patient_values(tmp_path):
    source = tmp_path / "duplicate.xlsm"
    _workbook(source)
    wb = MODULE.load_workbook(source, read_only=False, data_only=False, keep_vba=True)
    ws = wb["PATIENT_PLANNER"]
    ws.cell(1, 12, "Ψυχ_Ώρα")
    wb.save(source)
    wb.close()

    report = MODULE.inspect_workbook(source)

    assert report["patient_planner_duplicate_headers"] == ["Ψυχ_Ώρα"]
    assert report["source_unchanged"] is True
