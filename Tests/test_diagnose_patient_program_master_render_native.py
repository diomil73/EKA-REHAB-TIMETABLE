from pathlib import Path

import pytest

from rehab_excel.patient_program_master_render_vba import (
    MASTER_RENDER_MODULE_CODE,
    MASTER_RENDER_MODULE_NAME,
)
from tools import diagnose_patient_program_master_render_native as diagnostic


def test_native_master_diagnostic_uses_disposable_copy_and_never_enables_macros():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "create_probe_copy(source, output)" in source
    assert "_configure_excel(app)" in source
    assert "ReadOnly=True" in source
    assert "workbook.Save()" in source
    assert "Source workbook changed during diagnostic" in source
    assert "Macros enabled during provisioning: NO" in source
    assert "Patient data written: NO" in source
    assert "MASTER renderer invoked: NO" in source


def test_native_master_diagnostic_installs_and_reads_back_exact_module_source():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "install_patient_program_master_render_module(workbook.VBProject)" in source
    assert "MASTER_RENDER_MODULE_CODE" in source
    assert "Unrelated VBA component inventory/source changed" in source
    assert "Unrelated VBA source changed after saved workbook reopen" in source
    assert MASTER_RENDER_MODULE_NAME
    assert MASTER_RENDER_MODULE_CODE


def test_native_master_diagnostic_rejects_source_output_identity_before_copy(tmp_path):
    source = tmp_path / "source.xlsm"
    source.write_bytes(b"not-used")
    with pytest.raises(diagnostic.PatientProgramMasterNativeDiagnosticError, match="different"):
        diagnostic.diagnose_patient_program_master_render(source, source)


def test_native_master_diagnostic_rejects_missing_source_before_creating_output(tmp_path):
    source = tmp_path / "missing.xlsm"
    output = tmp_path / "preview.xlsm"
    with pytest.raises(diagnostic.PatientProgramMasterNativeDiagnosticError, match="not found"):
        diagnostic.diagnose_patient_program_master_render(source, output)
    assert not output.exists()


def test_native_master_diagnostic_uses_strict_source_readback_after_reopen():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "_canonical_source(module) != MASTER_RENDER_MODULE_CODE.rstrip(\"\\n\")" in source
    assert "MASTER renderer source changed after saved workbook reopen" in source


def test_native_master_diagnostic_reports_only_component_names_for_inventory_drift():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "added_names = sorted(after_names - before_names)" in source
    assert "missing_names = sorted(before_names - after_names)" in source
    assert "changed_names = sorted(" in source
    assert 'f"added={added_names}; missing={missing_names}; "' in source
    assert 'f"source_changed={changed_names}"' in source
    # Diagnostic output must never include VBA module source or patient-cell values.
    assert "before_other[name]" not in source
    assert "after_other[name]" not in source
