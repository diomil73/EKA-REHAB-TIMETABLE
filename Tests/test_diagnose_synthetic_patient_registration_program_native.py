"""Fully fictional patient→weekly schedule transaction guard tests."""
from datetime import time

import pytest
from openpyxl import load_workbook

from tools import diagnose_synthetic_patient_registration_program_native as diag
from tools import build_synthetic_patient_entry_scheduling_native as assembly


def build_fictional_registered(tmp_path):
    p = tmp_path / "fake.xlsx"
    assembly.create_fictional_xlsx(p)
    wb = load_workbook(p)
    wb["PATIENTS"].append([
        1, "A01", diag.TEST_PATIENT, None, "Παρόν",
        "Εσωτερικός", "SYNTH-MRN-01", diag.TEST_DOCTOR,
    ])
    planner = wb["PATIENT_PLANNER"]
    for column in "ABCDE":
        planner[f"{column}2"] = '=IF(PATIENTS!C2="","",PATIENTS!A2)'
    master = wb["MASTER_SCHEDULE"]
    master["C3"] = diag.TEST_PATIENT + "\n" + ("─" * 24) + "\n" + diag.TEST_DOCTOR
    wb.save(p)
    wb.close()
    return p


def test_response_has_authoritative_source_cell_and_no_private_data():
    assert diag.fictional_therapy_response() == (
        "OK\t1\n"
        "SLOT\t1\tΦΘ\tΔΕ\t09:00\tFictional Therapist\tF2\n"
        "SLOT\t1\tΦΘ\tΤΕ\t09:00\tFictional Therapist\tF2"
    )
    with pytest.raises(assembly.SyntheticAssemblyStop, match="unexpected_fictional_patient_id"):
        diag.fictional_therapy_response("REAL")


def test_disk_readback_requires_two_weekly_rows_and_exact_planner(tmp_path):
    p = build_fictional_registered(tmp_path)
    wb = load_workbook(p)
    wb["PROGRAM_WEEKLY_SLOTS"].append(
        ["1", "ΦΘ", "ΔΕ", time(9, 0), "Fictional Therapist", "F2"]
    )
    wb["PROGRAM_WEEKLY_SLOTS"].append(
        ["1", "ΦΘ", "ΤΕ", time(9, 0), "Fictional Therapist", "F2"]
    )
    wb["PATIENT_PLANNER"]["F2"] = time(9, 0)
    wb["PATIENT_PLANNER"]["G2"] = "Δε-Τε"
    wb["PATIENT_PLANNER"]["H2"] = "Fictional Therapist"
    wb["MASTER_SCHEDULE"]["D3"] = "09:00\nΔε-Τε\nFictional Therapist"
    wb.save(p)
    wb.close()
    diag.assert_fictional_weekly_saved(p)


def test_missing_weekly_row_is_not_success(tmp_path):
    p = build_fictional_registered(tmp_path)
    with pytest.raises(assembly.SyntheticAssemblyStop, match="fictional_weekly_disk_readback_mismatch"):
        diag.assert_fictional_weekly_saved(p)


def test_fail_closed_on_existing_output_without_running_registration(tmp_path, monkeypatch):
    monkeypatch.setattr(assembly, "ALLOWED_ROOT", tmp_path.resolve())
    monkeypatch.setattr(diag, "validate_output", assembly.validate_output)
    p = tmp_path / "DIOMIL_SYNTHETIC_PATIENT_ENTRY_TEST.xlsm"
    p.write_bytes(b"untouched")
    used = []
    with pytest.raises(assembly.SyntheticAssemblyStop, match="unsafe_or_existing_synthetic_output"):
        diag.run(p, register=lambda _: used.append(True))
    assert not used
    assert p.read_bytes() == b"untouched"


def test_rejects_nonfictional_registered_registry_before_any_vba(tmp_path):
    p = build_fictional_registered(tmp_path)
    wb = load_workbook(p)
    wb["PATIENTS"]["C2"] = "Unknown"
    wb.save(p)
    wb.close()
    with pytest.raises(assembly.SyntheticAssemblyStop, match="registered_patient_fact_mismatch"):
        diag.save_fictional_therapy(p, excel_factory=lambda: pytest.fail("Excel must not be used"))


@pytest.mark.parametrize("value", [1, 1.0, "1", "1.0", " 1 "])
def test_excel_numeric_patient_id_normalization(value):
    assert diag._is_expected_fictional_patient_id(value)


@pytest.mark.parametrize(
    "value", [None, True, False, 0, 2, "", "P-1"]
)
def test_excel_patient_id_normalization_rejects_wrong_identity(value):
    assert not diag._is_expected_fictional_patient_id(value)


def test_readonly_vba_archive_is_closed():
    class Archive:
        closed = False
        def close(self):
            self.closed = True

    class Workbook:
        def __init__(self):
            self.vba_archive = Archive()
            self.closed = False

        def close(self):
            self.closed = True

    wb = Workbook()
    diag._close_readonly_workbook(wb)

    assert wb.closed
    assert wb.vba_archive.closed
