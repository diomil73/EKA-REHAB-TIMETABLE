"""Safety contracts for the disposable native protected-sheet copy probe."""
import inspect
from pathlib import Path

import pytest

from tools import diagnose_restore_protected_copy_native as probe


def test_output_directory_must_be_new(tmp_path):
    with pytest.raises(ValueError, match="already exists"):
        probe._require_fresh_output(tmp_path)
    assert probe._require_fresh_output(tmp_path / "NEW_ONLY") == (
        tmp_path / "NEW_ONLY"
    ).resolve()
    with pytest.raises(ValueError, match="parent must already exist"):
        probe._require_fresh_output(tmp_path / "missing" / "new")


def test_protected_probe_stays_on_new_fictional_excel_files():
    body = inspect.getsource(probe.native_probe)
    assert "excel.Workbooks.Add()" in body
    assert "Workbooks.Open(" not in body
    assert "Application.Run" not in body
    assert "FileFormat=51" in body
    assert 'dst.Range("A1:A20").ClearContents()' in body
    assert "dst.Protect()" in body
    assert "dst.Unprotect()" in body
    assert "untouched_after_reject" in body
    assert "protection_restored" in body
    assert "shape_preserved" in body
    assert "number_format_preserved" in body
    assert "SaveChanges=False" in body
    assert "dst.Cells.Clear()" not in body


def test_nonwindows_fails_without_creating_output(tmp_path, monkeypatch):
    monkeypatch.setattr(probe.sys, "platform", "linux")
    out = tmp_path / "not_created"
    with pytest.raises(RuntimeError, match="Windows"):
        probe.native_probe(out)
    assert not out.exists()


def test_explicit_native_probe_nonacceptance_and_five_sheet_scope():
    assert len(probe.SHEETS) == 5
    contents = Path(probe.__file__).read_text(encoding="utf-8")
    assert '"SYNTHETIC_PROTECTED_EXCEL_COPY_NO_VBA_RESTORE"' in contents
    assert "VBA_RESTORE_ACCEPTANCE=NO" in contents
    assert "EXISTING_WORKBOOKS_OPENED=NO" in contents
