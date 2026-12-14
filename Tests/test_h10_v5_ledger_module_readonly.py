from __future__ import annotations

import inspect

from tools import diagnose_h10_v5_ledger_module_readonly as diagnostic


def test_v5_ledger_diagnostic_disables_macros_before_open():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open(")
    assert "excel.EnableEvents = False" in source
    assert "ReadOnly=True" in source
    assert "UpdateLinks=0" in source


def test_v5_ledger_diagnostic_requires_exact_modern_headers_and_module_source():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "from rehab_excel.daily_change_ledger_in_place_vba" in inspect.getsource(diagnostic)
    assert 'workbook.Worksheets("DAILY_CHANGE_LEDGER")' in source
    assert "actual_headers == HEADERS" in source
    assert "components.Item(MODULE_NAME)" in source
    assert "comparison = compare_source(expected_source, actual_canonical)" in source
    assert 'source_match = bool(comparison["matches"])' in source
    assert "MODULE_SOURCE_CASE_INSENSITIVE_MATCH" in source
    assert "line.casefold()" in source
    assert '"first_difference_line"' in source


def test_v5_ledger_diagnostic_is_read_only_and_never_saves():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "workbook.Close(SaveChanges=False)" in source
    assert "workbook.Save(" not in source
    assert "workbook.SaveAs(" not in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source


def test_v5_ledger_diagnostic_fails_closed_on_schema_or_module_mismatch():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "result = 0 if headers_match and source_match else 3" in source
    assert "SAFETY_STOP" in source



def test_v5_ledger_diagnostic_redacts_exception_messages():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert 'print(f"ERROR_CLASS={type(exc).__name__}")' in source
    assert 'print(f"ERROR={exc}")' not in source
    assert "print(str(exc))" not in source
    assert "WORKBOOK_SAVED=NO" in source


def test_v5_ledger_diagnostic_rejects_repo_workbooks_and_symlinks(tmp_path, capsys):
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "workbook_path.is_symlink()" in source
    assert "REPO_ROOT in path.parents" in source
    candidate = tmp_path / "synthetic.xlsm"
    candidate.write_bytes(b"synthetic-not-an-excel-workbook")
    link = tmp_path / "synthetic-link.xlsm"
    try:
        link.symlink_to(candidate)
    except (OSError, NotImplementedError):
        return
    assert diagnostic.inspect_candidate(link) == 2
    assert "SAFETY STOP" in capsys.readouterr().out


def test_vba_literal_audit_treats_identifier_casing_as_nonliteral():
    original = 'lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row'
    updated = 'lastRow = ws.Cells(ws.rows.count, 1).End(xlUp).row'
    assert diagnostic._module_literal_audit(original, updated) == (1, 0, True)


def test_vba_literal_audit_detects_changed_case_in_quoted_value():
    original = 'If marker = "ACTIVE" Then Exit Sub'
    updated = 'If marker = "active" Then Exit Sub'
    assert diagnostic._module_literal_audit(original, updated) == (1, 1, False)


def test_vba_quoted_literal_parser_supports_escaped_quotes_and_comments():
    source = 'value = "A""B" & "X"  \' comment "ignored"'
    assert diagnostic._vba_quoted_literals(source) == ('"A""B"', '"X"')


def test_diagnostic_reports_aggregate_literal_changes_without_approving_mismatch():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "MODULE_QUOTED_LITERAL_CHANGED_LINES" in source
    assert "MODULE_QUOTED_LITERALS_EXACT" in source
    assert "result = 0 if headers_match and source_match else 3" in source


def test_v5_ledger_diagnostic_matches_the_actual_in_session_installer_payload():
    from rehab_excel.daily_change_ledger_in_place_vba import VBA_CODE
    from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba
    from tools.inspect_patient_program_vba_readback import canonical_source

    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "expected_source = canonical_source(build_in_session_modern_ledger_vba(VBA_CODE))" in source
    assert "expected_source = canonical_source(VBA_CODE)" not in source

    actual_installed = canonical_source(build_in_session_modern_ledger_vba(VBA_CODE))
    assert actual_installed != canonical_source(VBA_CODE)
    assert 'DailyChangeLedgerSchemaVersion = "MODERN_A_L"' in actual_installed
    assert "DailyRestoreNativeAccepted = False" in actual_installed
    assert "vbObjectError + 2912" in actual_installed
