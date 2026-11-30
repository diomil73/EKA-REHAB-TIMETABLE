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


def test_native_master_diagnostic_uses_lexical_source_readback_after_reopen():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "_vba_source_equal_ignoring_code_case(" in source
    assert "MASTER renderer source changed after saved workbook reopen;" in source
    assert "_source_mismatch_summary(expected_master_source, observed_master_source)" in source
    assert "MASTER renderer VBA code-case normalization accepted after reopen" in source




def test_native_master_diagnostic_preserves_failed_disposable_copy_and_reports_hash(tmp_path, monkeypatch):
    source = tmp_path / "source.xlsm"
    output = tmp_path / "failed-preview.xlsm"
    source.write_bytes(b"synthetic-source-bytes")

    def copy_source(src, dest):
        dest.write_bytes(Path(src).read_bytes())
        return {"byte_exact": True}

    def fail_install(path, *, excel_factory):
        raise diagnostic.PatientProgramMasterNativeDiagnosticError(
            "Unrelated VBA component inventory/source changed"
        )

    monkeypatch.setattr(diagnostic, "create_probe_copy", copy_source)
    monkeypatch.setattr(diagnostic, "_install_and_save", fail_install)

    with pytest.raises(
        diagnostic.PatientProgramMasterNativeDiagnosticError,
        match="disposable output preserved",
    ) as exc:
        diagnostic.diagnose_patient_program_master_render(source, output)

    assert output.exists()
    assert output.read_bytes() == source.read_bytes()
    assert "source_unchanged=YES" in str(exc.value)
    assert "output_sha256=" in str(exc.value)


def test_native_master_diagnostic_never_deletes_failed_output_in_cleanup_path():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "output.unlink" not in source
    assert "disposable output preserved:" in source
    assert "output_sha256=" in source


def test_native_master_diagnostic_reports_only_component_names_for_inventory_drift():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "added_names = sorted(after_names - before_names)" in source
    assert "missing_names = sorted(before_names - after_names)" in source
    assert "changed_names = sorted(" in source
    assert 'f"added={added_names}; missing={missing_names}; "' in source
    assert 'f"source_changed={changed_names}; "' in source
    assert "_source_mismatch_summary" in source
    assert "source_drift_details=" in source
    assert "casefold_equivalent=" in source
    assert "Never emit VBA source text or line contents" in source
    assert "Unrelated VBA component inventory/source changed" in source



def test_vba_code_case_normalization_preserves_string_literals_and_comments():
    expected = (
        'Private Sub UpdatePatient()\n'
        '    Dim patientName As String \' Keep COMMENT\n'
        '    patientName = "Mixed Case"\n'
        'End Sub'
    )
    case_changed_code = (
        'PRIVATE SUB UPDATEPATIENT()\n'
        '    DIM PATIENTNAME AS STRING \' Keep COMMENT\n'
        '    PATIENTNAME = "Mixed Case"\n'
        'END SUB'
    )
    changed_string_literal = case_changed_code.replace('"Mixed Case"', '"mixed case"')
    changed_comment = case_changed_code.replace("Keep COMMENT", "keep COMMENT")

    assert diagnostic._vba_source_equal_ignoring_code_case(expected, case_changed_code)
    assert not diagnostic._vba_source_equal_ignoring_code_case(expected, changed_string_literal)
    assert not diagnostic._vba_source_equal_ignoring_code_case(expected, changed_comment)


def test_vba_rem_comment_is_preserved_exactly_during_code_case_normalization():
    expected = "Private Sub Work()\n    Rem Preserve This Comment\nEnd Sub"
    changed_code = "PRIVATE SUB WORK()\n    Rem Preserve This Comment\nEND SUB"
    changed_comment = "PRIVATE SUB WORK()\n    Rem preserve This Comment\nEND SUB"

    assert diagnostic._vba_source_equal_ignoring_code_case(expected, changed_code)
    assert not diagnostic._vba_source_equal_ignoring_code_case(expected, changed_comment)



def test_master_renderer_readback_mismatch_reports_safe_source_signature():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "MASTER renderer VBA source mismatch before save;" in source
    assert "code_case_only=False;" in source
    assert "casefold_equivalent=" in source
    assert "_source_mismatch_summary(expected_master_source, observed_master_source)" in source
    assert "MASTER renderer source changed after saved workbook reopen;" in source
