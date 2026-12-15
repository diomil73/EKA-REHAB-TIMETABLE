"""Synthetic tests for private V5 history navigation in read-only Excel."""
from __future__ import annotations

import inspect
from types import SimpleNamespace

import pytest

from tools import audit_private_v5_ui_navigation_readonly as d


class Shapes:
    def __init__(self, data):
        self.data = data

    def __call__(self, name):
        return self.data[name]


def sheet(back="ToolbarTherapistDaily", master="GoToMaster", visible=-1):
    return SimpleNamespace(Shapes=Shapes({
        "ekaHistory_Back": SimpleNamespace(OnAction=back, Visible=visible),
        "ekaHistory_Master": SimpleNamespace(OnAction=master, Visible=visible),
    }))


def test_history_navigation_matches_known_buttons_with_qualified_macro_names():
    result = d.inspect_navigation_shapes(sheet("'Demo.xlsm'!ToolbarTherapistDaily", "GoToMaster"))
    assert result == {"ekaHistory_Back": True, "ekaHistory_Master": True}


def test_missing_hidden_and_miswired_buttons_are_rejected():
    assert not all(d.inspect_navigation_shapes(sheet(master="Different")).values())
    assert not all(d.inspect_navigation_shapes(sheet(visible=0)).values())
    assert not all(d.inspect_navigation_shapes(SimpleNamespace(Shapes=Shapes({}))).values())


def test_readonly_navigation_audit_uses_verified_2026_12_15_private_candidate_hash():
    assert d.EXPECTED_LEDGER_CANDIDATE_SHA == (
        "af92ddd0ac10118385c48e8ab40d9241c3a664f35d269040b10c7edc17b04b44"
    )


def test_private_candidate_guard_rejects_nonmatching_source(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    source = root / "example.xlsm"
    source.write_bytes(b"synthetic fake workbook")
    with pytest.raises(d.NavigationSafetyStop, match="ledger_candidate_hash_mismatch"):
        d.validate_private_candidate(source, root)
    with pytest.raises(d.NavigationSafetyStop, match="private_candidate_path_invalid"):
        d.validate_private_candidate(source, tmp_path)


def test_native_readonly_does_not_run_ui_or_save():
    source = inspect.getsource(d.audit)
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open(")
    assert "ReadOnly=True" in source
    assert "SaveChanges=False" in source
    assert "sha(candidate) != original_hash" in source
    assert "JOURNAL_INTEGRATION_ATTEMPTED=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
    assert "workbook.Save(" not in source
    assert "Application.Run" not in source
