from pathlib import Path

import pytest

from rehab_excel.patient_program_form_vba import (
    PATIENT_PROGRAM_FORM_CODE,
    PATIENT_PROGRAM_FORM_NAME,
    PATIENT_PROGRAM_MODULE_CODE,
    PATIENT_PROGRAM_MODULE_NAME,
)
from tools import diagnose_patient_program_form_native as diagnostic


def test_native_diagnostic_uses_disposable_copy_and_never_enables_macros():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "create_probe_copy(source, output)" in source
    assert "app.AutomationSecurity = 3" in source
    assert "ReadOnly=True" in source
    assert "workbook.Save()" in source
    assert "Source workbook changed during diagnostic" in source
    assert "Form instantiated or invoked: NO" in source
    assert "Patient data written: NO" in source


def test_native_diagnostic_installs_and_checks_exact_patient_program_sources():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "install_patient_program_ui(workbook.VBProject" in source
    assert "PATIENT_PROGRAM_MODULE_CODE" in source
    assert "PATIENT_PROGRAM_FORM_CODE" in source
    assert "Unrelated VBA component inventory/source changed" in source
    assert "Unrelated UserForm designer changed" in source
    assert "Saved UserForm control inventory mismatch" in source
    assert "PATIENT_PROGRAM_FORM_NAME" in source
    assert "PATIENT_PROGRAM_MODULE_NAME" in source
    assert PATIENT_PROGRAM_FORM_CODE
    assert PATIENT_PROGRAM_MODULE_CODE


def test_native_diagnostic_requires_exact_grouped_form_control_inventory():
    expected = diagnostic._EXPECTED_CONTROLS
    assert "cmdValidateGroups" in expected
    assert "lstGroups" in expected
    assert "cmdGroupNew" in expected
    assert "cmdGroupAdd" in expected
    assert "cmdGroupUpdate" in expected
    assert "cmdGroupRemove" in expected
    assert "cmdSaveProgram" in expected
    assert len(expected) == 27


def test_native_diagnostic_rejects_source_output_identity_before_copy(tmp_path):
    source = tmp_path / "source.xlsm"
    source.write_bytes(b"not-used")
    with pytest.raises(diagnostic.PatientProgramNativeDiagnosticError, match="different"):
        diagnostic.diagnose_patient_program_form(source, source)


def test_native_diagnostic_rejects_missing_source_before_creating_output(tmp_path):
    source = tmp_path / "missing.xlsm"
    output = tmp_path / "preview.xlsm"
    with pytest.raises(diagnostic.PatientProgramNativeDiagnosticError, match="not found"):
        diagnostic.diagnose_patient_program_form(source, output)
    assert not output.exists()


def test_native_diagnostic_control_inventory_has_no_duplicate_names():
    class Item:
        def __init__(self, name):
            self.Name = name

    class Controls:
        def __init__(self, names):
            self._items = [Item(name) for name in names]
            self.Count = len(self._items)

        def Item(self, index):
            return self._items[index]

    class Designer:
        def __init__(self, names):
            self.Controls = Controls(names)

    class Form:
        def __init__(self, names):
            self.Designer = Designer(names)

    assert diagnostic._control_names(
        Form(sorted(diagnostic._EXPECTED_CONTROLS))
    ) == diagnostic._EXPECTED_CONTROLS
    with pytest.raises(
        diagnostic.PatientProgramNativeDiagnosticError,
        match="Duplicate UserForm control names",
    ):
        diagnostic._control_names(Form(["lstGroups", "lstGroups"]))



def test_native_diagnostic_compares_unrelated_vba_sources_and_designers_after_reopen():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "expected_code=preserved_code" in source
    assert "expected_designers=saved_designers" in source
    assert "Unrelated VBA source changed after saved workbook reopen" in source
    assert "UserForm designer evidence changed after saved workbook reopen" in source


def test_native_diagnostic_canonicalizes_only_vba_line_endings():
    class Module:
        CountOfLines = 2

        def Lines(self, start, count):
            return "Option Explicit\r\nSub Keep()\r\nEnd Sub"

    class Component:
        CodeModule = Module()

    assert diagnostic._canonical_source(Component()) == (
        "Option Explicit\nSub Keep()\nEnd Sub"
    )



def test_native_diagnostic_reports_stage_and_numeric_com_error_without_private_text():
    class FakeComError(Exception):
        hresult = -2147352567
        excepinfo = (None, None, None, None, None, -2146827284)

    signature = diagnostic._failure_signature(FakeComError("private workbook path"))
    assert "exception_type=FakeComError" in signature
    assert "HRESULT=0x80020009" in signature
    assert "SCODE=0x800A03EC" in signature
    assert "private workbook path" not in signature


def test_native_diagnostic_prints_actionable_safety_stop_detail():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "Native Excel installation failed at stage:" in source
    assert "Read-only Excel verification failed at stage:" in source
    assert "FAILED ({type(exc).__name__}): {exc}" in source



def test_auto_open_detector_regex_compiles_and_matches_only_procedure_declaration():
    import re

    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    line = next(
        line for line in source.splitlines()
        if 'r"(?im)^' in line and "Auto_Open" in line
    )
    pattern = line.strip().split('r"', 1)[1].rsplit('"', 1)[0]
    compiled = re.compile(pattern)
    assert compiled.search("Private Sub Auto_Open()")
    assert compiled.search("Sub Auto_Open")
    assert not compiled.search("Private Sub Auto_Open_Helper()")
    assert not compiled.search("' Sub Auto_Open()")



def test_source_mismatch_summary_reports_only_safe_structural_details():
    expected = "Option Explicit\\nSub A()\\nEnd Sub"
    actual = "Option Explicit\\nSub B()\\nEnd Sub"
    summary = diagnostic._source_mismatch_summary(expected, actual)
    assert "expected_lines=3" in summary
    assert "actual_lines=3" in summary
    assert "first_difference_line=2" in summary
    assert "first_difference_column=5" in summary
    assert "expected_character=U+0041" in summary
    assert "actual_character=U+0042" in summary
    assert "expected_sha256=" in summary
    assert "actual_sha256=" in summary
    assert "Sub A" not in summary
    assert "Sub B" not in summary


def test_source_mismatch_summary_detects_extra_or_missing_trailing_lines():
    summary = diagnostic._source_mismatch_summary("A\\nB", "A\\nB\\n")
    assert "expected_lines=2" in summary
    assert "actual_lines=3" in summary
    assert "first_difference_line=3" in summary
    assert "expected_character=NONE" in summary
    assert "actual_character=NONE" in summary
