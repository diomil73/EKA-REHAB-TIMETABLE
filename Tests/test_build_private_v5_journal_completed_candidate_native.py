"""Synthetic-only journal completion candidate safety tests."""
from __future__ import annotations

import inspect
from pathlib import Path

import pytest

from tools import build_private_v5_journal_completed_candidate_native as d


def test_rejects_external_and_occupied_destination(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    source = root / "V5.xlsm"
    output = root / "V6.xlsm"
    source.write_bytes(b"synthetic only")
    with pytest.raises(d.CandidateSafetyStop, match="ledger_candidate_input_hash_mismatch"):
        d.validate_paths(source, output, root)
    output.write_bytes(b"do not replace")
    with pytest.raises(d.CandidateSafetyStop, match="private_source_or_destination_invalid"):
        d.validate_paths(source, output, root)


def test_other_vba_components_cannot_disappear_or_change():
    previous = {"modDailyInputAction": "Option Explicit\nSub Unchanged()\nEnd Sub"}
    observed = {
        "modDailyInputAction": "option explicit\nSub unchanged()\nEnd Sub",
        d.JOURNAL_MODULE_NAME: d.JOURNAL_MODULE_CODE,
    }
    d.verify_existing_modules(previous, observed)
    with pytest.raises(d.CandidateSafetyStop, match="preexisting_vba_source_changed"):
        d.verify_existing_modules(previous, {
            **observed, "modDailyInputAction": 'Option Explicit\nMsgBox "CHANGED"'
        })
    with pytest.raises(d.CandidateSafetyStop, match="unexpected_vba_component_set"):
        d.verify_existing_modules(previous, {"modDailyInputAction": previous["modDailyInputAction"]})


def test_fake_journal_sheet_has_no_record_writes():
    source = inspect.getsource(d.build)
    assert "provision_daily_input_journal(src, staged)" in source
    assert "verify_journal_sheet(workbook)" in source
    assert "verify_journal_sheet(reopen)" in source
    assert "DailyInputJournalApplyEnabled = False" in source
    assert "JOURNAL_MODULE_CODE" in source
    assert "assert_application_contract(staged)" in source
    assert "assert_clean_native_demo_shell(staged)" in source
    assert "excel.AutomationSecurity = 3" in source
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open(")
    assert "ReadOnly=True" in source
    assert 'dst.open("xb")' in source
    assert "if not success and published and dst.exists()" in source
    assert "APPLY_RESTORE_INVOKED=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
