from __future__ import annotations

import inspect
from pathlib import Path

from tools import diagnose_h10_v5_daily_input_ledger_patch_readonly as diagnostic


def test_v5_daily_input_preflight_disables_macros_and_never_writes_workbook():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open(")
    assert "excel.EnableEvents = False" in source
    assert "ReadOnly=True" in source
    assert "UpdateLinks=0" in source
    assert "workbook.Close(SaveChanges=False)" in source
    assert "workbook.Save(" not in source
    assert "workbook.SaveAs(" not in source


def test_v5_daily_input_preflight_checks_real_installer_patch_without_invoking_installer():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "patch_daily_input_for_ledger(source)" in source
    assert "install_daily_change_ledger(" not in source
    assert 'components.Item(DAILY_INPUT_MODULE)' in source
    assert "int(module.Type) != 1" in source
    assert "ledger.Cells(1, col).Value2 == expected" in source
    assert "ledger.Cells(1, len(HEADERS) + 1).Value2 in (None, \"\")" in source
    assert "int(ledger.Visible) == 2" in source
    assert "ok = headers_match and patchable and changed" in source
    assert "result = 0 if ok else 3" in source


def test_v5_daily_input_preflight_does_not_log_private_module_text_or_exception():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert 'print("ERROR_CLASS=" + type(exc).__name__)' in source
    assert "print(str(exc))" not in source
    assert "print(source)" not in source
    assert "print(patched)" not in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source


def test_v5_daily_input_preflight_rejects_nonexistent_candidate(tmp_path, capsys):
    candidate = tmp_path / "does_not_exist.xlsm"
    assert diagnostic.inspect_candidate(candidate) == 2
    assert "SAFETY STOP" in capsys.readouterr().out


def test_v5_daily_input_preflight_rejects_repo_paths_and_symlinks(tmp_path, capsys):
    repo_candidate = Path(diagnostic.REPO_ROOT) / "fake_private.xlsm"
    assert diagnostic.inspect_candidate(repo_candidate) == 2
    candidate = tmp_path / "synthetic.xlsm"
    candidate.write_bytes(b"synthetic-only")
    link = tmp_path / "linked.xlsm"
    try:
        link.symlink_to(candidate)
    except (OSError, NotImplementedError):
        return
    assert diagnostic.inspect_candidate(link) == 2
    assert "SAFETY STOP" in capsys.readouterr().out


def test_installer_patch_requires_unmodified_markers_and_refuses_incomplete_sources():
    from rehab_excel.daily_change_ledger_in_place_vba import patch_daily_input_for_ledger
    import pytest

    with pytest.raises(RuntimeError, match="preflight marker"):
        patch_daily_input_for_ledger("Option Explicit\nPublic Sub NotTheExpectedModule()\nEnd Sub")


def test_v5_daily_input_marker_classifier_tracks_exact_canonical_installer_source():
    markers = diagnostic._installer_marker_literals()
    assert len(markers) == 12
    old_source = "\n".join(
        markers[key] for key in (
            "old_preflight", "old_apply", "rollback_marker",
            "error_marker", "base_refresh_marker",
        )
    )
    old_status = diagnostic.classify_installer_markers(old_source)
    assert old_status == {
        "PREFLIGHT": "OLD",
        "APPLY": "OLD",
        "ROLLBACK_FILTER": "OLD",
        "ROLLBACK_RECOVERY": "OLD",
        "REFRESH": "OLD",
    }
    new_source = "\n".join(
        markers[key] for key in (
            "new_preflight", "new_apply", "rollback_replacement",
            "error_replacement", "normalized_refresh_replacement",
        )
    )
    assert diagnostic.classify_installer_markers(new_source) == {
        stage: "PATCHED" for stage in old_status
    }
    assert diagnostic.classify_installer_markers("Option Explicit") == {
        stage: "ABSENT" for stage in old_status
    }
    mixed_source = old_source + "\n" + new_source
    assert diagnostic.classify_installer_markers(mixed_source) == {
        stage: "BOTH" for stage in old_status
    }


def test_v5_daily_input_diagnostic_reports_marker_states_without_vba_text():
    source = inspect.getsource(diagnostic.inspect_candidate)
    assert "classify_installer_markers(source)" in source
    assert 'print("DAILY_INPUT_MARKER_" + stage + "=" + state)' in source
    assert "print(source)" not in source
    assert "print(patched)" not in source


def test_v5_daily_input_marker_classifier_handles_real_windows_crlf_and_cr():
    markers = diagnostic._installer_marker_literals()
    old_lf = "\n".join(
        markers[key] for key in (
            "old_preflight", "old_apply", "rollback_marker",
            "error_marker", "base_refresh_marker",
        )
    )
    expected = {
        "PREFLIGHT": "OLD",
        "APPLY": "OLD",
        "ROLLBACK_FILTER": "OLD",
        "ROLLBACK_RECOVERY": "OLD",
        "REFRESH": "OLD",
    }
    assert diagnostic.classify_installer_markers(old_lf) == expected
    assert diagnostic.classify_installer_markers(old_lf.replace("\n", "\r\n")) == expected
    assert diagnostic.classify_installer_markers(old_lf.replace("\n", "\r")) == expected


def test_v5_marker_classifier_normalizes_real_line_endings_not_literal_escapes():
    source = inspect.getsource(diagnostic.classify_installer_markers)
    assert 'source.replace("\\r\\n", "\\n").replace("\\r", "\\n")' in source
    assert 'source.replace("\\\\r\\\\n", "\\\\n")' not in source
