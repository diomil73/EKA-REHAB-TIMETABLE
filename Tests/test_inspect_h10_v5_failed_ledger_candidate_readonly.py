from __future__ import annotations

import inspect
from pathlib import Path

import pytest

from tools import inspect_h10_v5_failed_ledger_candidate_readonly as diagnostic


def test_rejects_nonexistent_and_nonprivate_paths(tmp_path):
    source = tmp_path / diagnostic.V5_BASENAME
    candidate = tmp_path / "DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_000305_116.xlsm"
    with pytest.raises(RuntimeError):
        diagnostic._paths(source, candidate)
    folder = tmp_path / "DIOMIL_PRIVATE"
    folder.mkdir()
    source = folder / diagnostic.V5_BASENAME
    candidate = folder / candidate.name
    source.write_bytes(b"synthetic-only")
    candidate.write_bytes(b"synthetic-only")
    assert diagnostic._paths(source, candidate) == (source, candidate)
    with pytest.raises(RuntimeError):
        diagnostic._paths(source, source)
    with pytest.raises(RuntimeError):
        diagnostic._paths(source, folder / "unrelated.xlsm")


def test_symlink_candidate_rejected(tmp_path):
    folder = tmp_path / "DIOMIL_PRIVATE"
    folder.mkdir()
    source = folder / diagnostic.V5_BASENAME
    candidate = folder / "DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_000305_116.xlsm"
    linked = folder / "DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_LINK.xlsm"
    source.write_bytes(b"synthetic-only")
    candidate.write_bytes(b"synthetic-only")
    try:
        linked.symlink_to(candidate)
    except (OSError, NotImplementedError):
        return
    with pytest.raises(RuntimeError):
        diagnostic._paths(source, linked)


def test_forensic_diagnostic_forces_readonly_and_disables_macros_before_open():
    source = inspect.getsource(diagnostic.inspect)
    assert source.index("excel.AutomationSecurity = 3") < source.index(
        "excel.Workbooks.Open("
    )
    assert 'original = excel.Workbooks.Open(' in source
    assert 'preserved = excel.Workbooks.Open(' in source
    assert source.count("ReadOnly=True") == 2
    assert "excel.EnableEvents = False" in source
    assert "wb.Close(SaveChanges=False)" in source
    assert ".Save(" not in source
    assert ".SaveAs(" not in source
    assert "excel.Run(" not in source


def test_forensic_diagnostic_captures_independent_source_and_candidate_components():
    source = inspect.getsource(diagnostic.inspect)
    assert "_snapshot_components(original)" in source
    assert "_snapshot_components(preserved)" in source
    assert "build_in_session_modern_ledger_vba(VBA_CODE)" in source
    assert "CANDIDATE_LEDGER_EXPECTED_MATCH" in source
    assert "NON_LEDGER_COMPONENTS_UNCHANGED" in source
    assert "CANDIDATE_EMPTY_SHELL_PREFLIGHT" in source
    assert 'values["SOURCE_SHA256_UNCHANGED"]' in source
    assert "PRESERVED_LEDGER_CANDIDATE_FORENSIC=COMPLETE" in source


def test_forensic_diagnostic_never_logs_private_sources_or_exception_text():
    source = inspect.getsource(diagnostic.inspect)
    assert 'print("ERROR_CLASS=" + type(exc).__name__)' in source
    assert 'print("FAILURE_STAGE=" + stage)' in source
    assert "print(str(exc))" not in source
    assert "print(source)" not in source
    assert "print(candidate)" not in source
    assert "print(original)" not in source
    assert "WORKBOOKS_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source


def test_missing_private_paths_fail_without_creating_any_output(tmp_path, capsys):
    source = tmp_path / "DIOMIL_PRIVATE" / diagnostic.V5_BASENAME
    candidate = tmp_path / "DIOMIL_PRIVATE" / "DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_TEST.xlsm"
    assert diagnostic.inspect(source, candidate, "0" * 64) == 2
    assert not candidate.exists()
    assert "SAFETY_STOP" in capsys.readouterr().out


def test_preserved_ledger_forensic_reports_safe_line_and_literal_differences():
    source = inspect.getsource(diagnostic.inspect)
    assert "actual_code = canonical_source(_component_source(ledger_component))" in source
    assert "expected_code = canonical_source(build_in_session_modern_ledger_vba(VBA_CODE))" in source
    assert "_module_literal_audit(" in source
    assert "line.casefold()" in source
    assert 'values["CANDIDATE_LEDGER_EXPECTED_LINES"]' in source
    assert 'values["CANDIDATE_LEDGER_ACTUAL_LINES"]' in source
    assert 'values["CANDIDATE_LEDGER_CHANGED_LINES"]' in source
    assert 'values["CANDIDATE_LEDGER_CHANGED_LITERAL_LINES"]' in source
    assert 'values["CANDIDATE_LEDGER_LITERALS_EXACT"]' in source
    assert 'values["CANDIDATE_LEDGER_FIRST_DIFFERENCE_LINE"]' in source
    assert "print(actual_code)" not in source
    assert "print(expected_code)" not in source


def test_vba_literal_audit_preserves_string_semantics():
    from tools.diagnose_h10_v5_ledger_module_readonly import _module_literal_audit
    assert _module_literal_audit("name = \"ACTIVE\"", "NAME = \"ACTIVE\"") == (1, 0, True)
    assert _module_literal_audit("name = \"ACTIVE\"", "name = \"RESTORED\"") == (1, 1, False)
    assert _module_literal_audit("A\nB", "A\nB\nC") == (3, -1, False)
