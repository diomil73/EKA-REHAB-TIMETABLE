"""Safety properties of fresh fictional-only patient-entry VBA assembly."""
from pathlib import Path
from unittest.mock import Mock

import pytest

from tools import build_synthetic_patient_entry_scheduling_native as tool
from tools.inspect_private_v5_patient_entry_wiring_readonly import (
    classify_patient_path,
    FORM_NAME, BRIDGE_NAME, SCHEDULE_FORM, SCHEDULE_RUNTIME, MASTER_RUNTIME,
)


def test_refuses_private_directory_even_with_synthetic_name(tmp_path):
    p = tmp_path / "DIOMIL_SYNTHETIC_PATIENT_ENTRY_TEST.xlsm"
    with pytest.raises(tool.SyntheticAssemblyStop, match="unsafe_or_existing_synthetic_output"):
        tool.validate_output(p)


def test_refuses_existing_output(monkeypatch, tmp_path):
    monkeypatch.setattr(tool, "ALLOWED_ROOT", tmp_path.resolve())
    p = tmp_path / "DIOMIL_SYNTHETIC_PATIENT_ENTRY_TEST.xlsm"
    p.write_bytes(b"existing")
    with pytest.raises(tool.SyntheticAssemblyStop, match="unsafe_or_existing_synthetic_output"):
        tool.validate_output(p)
    assert p.read_bytes() == b"existing"


def test_rejects_non_synthetic_filename(monkeypatch, tmp_path):
    monkeypatch.setattr(tool, "ALLOWED_ROOT", tmp_path.resolve())
    with pytest.raises(tool.SyntheticAssemblyStop, match="unsafe_or_existing_synthetic_output"):
        tool.validate_output(tmp_path / "patient_data.xlsm")


def test_fixture_contains_no_patient_records(tmp_path):
    path = tmp_path / "fictional_only.xlsx"
    tool.create_fictional_xlsx(path)
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    try:
        assert wb["PATIENTS"].max_row == 1
        assert wb["PATIENT_PLANNER"].max_row == 1
        assert wb["PROGRAM_WEEKLY_SLOTS"].max_row == 1
        assert wb["SETTINGS"]["A2"].value == "Fictional Therapist"
    finally:
        wb.close()


def test_installed_composed_sources_match_expected_entry_chain():
    from rehab_excel.patient_registration_scheduling_slice import _scheduling_form_code
    from rehab_excel.patient_registration_vertical_slice import _vertical_module_code
    from rehab_excel.patient_program_form_vba import (
        PATIENT_PROGRAM_FORM_CODE, PATIENT_PROGRAM_MODULE_CODE,
    )
    from rehab_excel.patient_program_master_render_vba import MASTER_RENDER_MODULE_CODE

    result = classify_patient_path({
        FORM_NAME: (3, _scheduling_form_code()),
        BRIDGE_NAME: (1, _vertical_module_code()),
        SCHEDULE_FORM: (3, PATIENT_PROGRAM_FORM_CODE),
        SCHEDULE_RUNTIME: (1, PATIENT_PROGRAM_MODULE_CODE),
        MASTER_RUNTIME: (1, MASTER_RENDER_MODULE_CODE),
    })
    assert result["PATIENT_REGISTRATION"] == "WIRED_SOURCE_ONLY"
    assert result["REGISTRATION_TO_SCHEDULING"] == "PRESENT"
    assert result["REGISTRATION_BRIDGE"] == "PRESENT_EFFECTFUL"
    assert result["PATIENT_SCHEDULING"] == "WIRED_SOURCE_ONLY"


def test_missing_master_renderer_does_not_count_as_complete():
    from rehab_excel.patient_registration_scheduling_slice import _scheduling_form_code
    from rehab_excel.patient_registration_vertical_slice import _vertical_module_code
    from rehab_excel.patient_program_form_vba import (
        PATIENT_PROGRAM_FORM_CODE, PATIENT_PROGRAM_MODULE_CODE,
    )
    outcome = classify_patient_path({
        FORM_NAME: (3, _scheduling_form_code()),
        BRIDGE_NAME: (1, _vertical_module_code()),
        SCHEDULE_FORM: (3, PATIENT_PROGRAM_FORM_CODE),
        SCHEDULE_RUNTIME: (1, PATIENT_PROGRAM_MODULE_CODE),
    })
    assert outcome["MASTER_RENDER_COMPONENT"] == "MISSING"
    assert outcome["PATIENT_SCHEDULING"] == "NOT_WIRED"


def test_build_refuses_existing_output_before_any_excel_launch(monkeypatch, tmp_path):
    monkeypatch.setattr(tool, "ALLOWED_ROOT", tmp_path.resolve())
    p = tmp_path / "DIOMIL_SYNTHETIC_PATIENT_ENTRY_TEST.xlsm"
    p.write_bytes(b"untouched")
    used = []
    with pytest.raises(tool.SyntheticAssemblyStop, match="unsafe_or_existing_synthetic_output"):
        tool.build(p, excel_factory=lambda: used.append(True))
    assert not used
    assert p.read_bytes() == b"untouched"
