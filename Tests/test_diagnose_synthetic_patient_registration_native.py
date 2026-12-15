"""Focused fictional registration preflight/readback; never launch Excel."""
from pathlib import Path

import pytest
from openpyxl import load_workbook

from tools import diagnose_synthetic_patient_registration_native as diag
from tools import build_synthetic_patient_entry_scheduling_native as assembly


def fresh(tmp_path):
    p = tmp_path / "fictional_only.xlsx"
    assembly.create_fictional_xlsx(p)
    return p


def test_fictional_source_provenance_and_empty_registry(tmp_path):
    p = fresh(tmp_path)
    diag.assert_fictional_empty(p)


def test_refuse_source_without_explicit_provenance(tmp_path):
    p = fresh(tmp_path)
    wb = load_workbook(p)
    del wb["_DIOMIL_SYNTHETIC_PROVENANCE"]
    wb.save(p)
    wb.close()
    with pytest.raises(assembly.SyntheticAssemblyStop, match="missing_fictional_provenance"):
        diag.assert_fictional_empty(p)


def test_refuse_nonempty_source_even_with_provenance(tmp_path):
    p = fresh(tmp_path)
    wb = load_workbook(p)
    wb["PATIENTS"].append(["P-EXISTING", "A01", "Unknown"])
    wb.save(p)
    wb.close()
    with pytest.raises(assembly.SyntheticAssemblyStop, match="nonempty_fictional_patient_registry"):
        diag.assert_fictional_empty(p)


def test_refuse_changed_fictional_token(tmp_path):
    p = fresh(tmp_path)
    wb = load_workbook(p)
    wb["_DIOMIL_SYNTHETIC_PROVENANCE"]["A1"] = "NOT-A-FICTIONAL-FIXTURE"
    wb.save(p)
    wb.close()
    with pytest.raises(assembly.SyntheticAssemblyStop, match="invalid_fictional_provenance"):
        diag.assert_fictional_empty(p)


def test_native_disk_readback_requires_registry_planner_and_master(tmp_path):
    p = fresh(tmp_path)
    wb = load_workbook(p)
    patient = wb["PATIENTS"]
    patient.append([
        1, "A01", diag.TEST_PATIENT, None, "Παρόν",
        "Εσωτερικός", "SYNTH-MRN-01", diag.TEST_DOCTOR,
    ])
    planner = wb["PATIENT_PLANNER"]
    for col, source in zip("ABCDE", "ABCDE"):
        planner[f"{col}2"] = (
            f'=IF(PATIENTS!C2="","",PATIENTS!{source}2)'
        )
    master = wb["MASTER_SCHEDULE"]
    master["C3"] = diag.TEST_PATIENT + "\n" + ("─" * 24) + "\n" + diag.TEST_DOCTOR
    wb.save(p)
    wb.close()
    diag.assert_fictional_registered(p)


def test_missing_planner_identity_formula_does_not_pass(tmp_path):
    p = fresh(tmp_path)
    wb = load_workbook(p)
    wb["PATIENTS"].append([
        1, "A01", diag.TEST_PATIENT, None, "Παρόν",
        "Εσωτερικός", "SYNTH-MRN-01", diag.TEST_DOCTOR,
    ])
    wb.save(p)
    wb.close()
    with pytest.raises(assembly.SyntheticAssemblyStop, match="registered_planner_formula_missing"):
        diag.assert_fictional_registered(p)


def test_no_source_workbook_parameter_and_no_existing_output_overwrite(tmp_path, monkeypatch):
    monkeypatch.setattr(assembly, "ALLOWED_ROOT", tmp_path.resolve())
    p = tmp_path / "DIOMIL_SYNTHETIC_PATIENT_ENTRY_TEST.xlsm"
    p.write_bytes(b"do not touch")
    with pytest.raises(assembly.SyntheticAssemblyStop, match="unsafe_or_existing_synthetic_output"):
        diag.run(p, build_factory=lambda _: (_ for _ in ()).throw(AssertionError("built")))
    assert p.read_bytes() == b"do not touch"
