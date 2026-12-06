"""Source-only safeguards for the isolated fictional Excel copy probe."""
from pathlib import Path
import inspect

import pytest

from tools import diagnose_restore_trailing_cell_copy_native as probe


def test_native_probe_is_disposable_only_and_cannot_target_existing_dir(tmp_path):
    with pytest.raises(ValueError, match="already exists"):
        probe._require_fresh_output(tmp_path)
    new = tmp_path / "NEW_FICTIONAL_ONLY"
    assert probe._require_fresh_output(new) == new.resolve()
    with pytest.raises(ValueError, match="parent must already exist"):
        probe._require_fresh_output(tmp_path / "absent-parent" / "new")


def test_probe_has_five_matching_sheets_and_no_existing_workbook_open():
    assert probe.SHEETS == (
        "DAILY_REPLACEMENT_FACTS",
        "DAILY_CHANGE_LEDGER",
        "THERAPIST_DAILY",
        "MASTER_SCHEDULE",
        "DAILY_STATISTICS",
    )
    source = inspect.getsource(probe.native_probe)
    assert 'excel.Workbooks.Add()' in source
    assert "Workbooks.Open(" not in source
    assert "Application.Run" not in source
    assert "FileFormat=51" in source
    assert 'source_ws.Range("A1:A2").Copy(' in source
    assert 'target_ws.Range("A20").Value2 = "STALE FICTIONAL CELL"' in source
    assert 'target.Close(SaveChanges=False)' in source
    assert 'source.Close(SaveChanges=False)' in source


def test_nonwindows_exits_without_writing_anything(tmp_path, monkeypatch):
    monkeypatch.setattr(probe.sys, "platform", "linux")
    out = tmp_path / "fictional"
    with pytest.raises(RuntimeError, match="Windows"):
        probe.native_probe(out)
    assert not out.exists()


def test_source_contract_is_not_claimed_as_full_vba_restore():
    source = Path(probe.__file__).read_text(encoding="utf-8")
    assert '"NATIVE_EXCEL_RANGE_COPY_ONLY_NO_VBA_RESTORE"' in source
    assert "NATIVE_VBA_TRANSACTION_ACCEPTANCE=NO" in source
    assert "EXISTING_WORKBOOKS_OPENED=NO" in source
