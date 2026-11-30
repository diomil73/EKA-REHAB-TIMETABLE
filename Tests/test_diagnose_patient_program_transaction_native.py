from pathlib import Path

import pytest

from rehab_excel.patient_program_transaction_vba import (
    PATIENT_PROGRAM_TRANSACTION_MODULE_CODE,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
)
from tools import diagnose_patient_program_transaction_native as diagnostic


def test_transaction_native_diagnostic_uses_disposable_copy_and_keeps_macros_disabled():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "create_probe_copy(source, output)" in source
    assert "_configure_excel(app)" in source
    assert "ReadOnly=True" in source
    assert "workbook.Save()" in source
    assert "Source workbook changed during diagnostic" in source
    assert "Macros enabled during provisioning: NO" in source
    assert "Patient data written: NO" in source
    assert "Grouped transaction invoked: NO" in source


def test_transaction_native_diagnostic_installs_only_the_transaction_module():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "install_patient_program_transaction_module(workbook.VBProject)" in source
    assert "Unrelated VBA component inventory/source changed" in source
    assert "Unrelated VBA source changed after saved workbook reopen" in source
    assert "PatientProgramTransaction source changed after saved workbook reopen" in source
    assert "_vba_source_equal_ignoring_code_case(" in source
    assert "source_drift_details=" in source
    assert "string literals and comments preserved exactly" in source
    assert PATIENT_PROGRAM_TRANSACTION_MODULE_NAME
    assert PATIENT_PROGRAM_TRANSACTION_MODULE_CODE


def test_transaction_native_diagnostic_reports_component_names_not_source_text():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def _component_delta(" in source
    assert "added={added}; missing={missing}; source_changed={changed}" in source
    assert "_source_mismatch_summary(" in source


def test_transaction_native_diagnostic_uses_lexical_vba_case_comparison():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "from tools.diagnose_patient_program_master_render_native import" in source
    assert "_vba_source_equal_ignoring_code_case(" in source
    assert "expected_transaction_source" in source
    assert "observed_transaction_source" in source


def test_transaction_native_diagnostic_rejects_source_output_identity_before_copy(tmp_path):
    source = tmp_path / "source.xlsm"
    source.write_bytes(b"not-used")
    with pytest.raises(
        diagnostic.PatientProgramTransactionNativeDiagnosticError,
        match="different",
    ):
        diagnostic.diagnose_patient_program_transaction_native(source, source)


def test_transaction_native_diagnostic_rejects_missing_source_before_creating_output(tmp_path):
    source = tmp_path / "missing.xlsm"
    output = tmp_path / "preview.xlsm"
    with pytest.raises(
        diagnostic.PatientProgramTransactionNativeDiagnosticError,
        match="not found",
    ):
        diagnostic.diagnose_patient_program_transaction_native(source, output)
    assert not output.exists()




def test_transaction_native_diagnostic_preserves_failed_disposable_copy_and_reports_hash(tmp_path, monkeypatch):
    source = tmp_path / "source.xlsm"
    output = tmp_path / "failed-preview.xlsm"
    source.write_bytes(b"synthetic-source-bytes")

    def copy_source(src, dest):
        dest.write_bytes(Path(src).read_bytes())
        return {"byte_exact": True}

    def fail_install(path, *, excel_factory):
        raise diagnostic.PatientProgramTransactionNativeDiagnosticError(
            "Unrelated VBA component inventory/source changed"
        )

    monkeypatch.setattr(diagnostic, "create_probe_copy", copy_source)
    monkeypatch.setattr(diagnostic, "_install_and_save", fail_install)

    with pytest.raises(
        diagnostic.PatientProgramTransactionNativeDiagnosticError,
        match="disposable output preserved",
    ) as exc:
        diagnostic.diagnose_patient_program_transaction_native(source, output)

    assert output.exists()
    assert output.read_bytes() == source.read_bytes()
    assert "source_unchanged=YES" in str(exc.value)
    assert "output_sha256=" in str(exc.value)


def test_transaction_native_diagnostic_never_deletes_failed_output_in_cleanup_path():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "output.unlink" not in source
    assert "disposable output preserved:" in source
    assert "output_sha256=" in source


def test_transaction_native_diagnostic_reads_back_exact_module_source_after_reopen():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'PATIENT_PROGRAM_TRANSACTION_MODULE_CODE.rstrip("\\n")' in source
