"""Guardrails for the disposable bounded-clear Excel experiment."""
import inspect
from pathlib import Path

import pytest

from tools import diagnose_restore_bounded_clear_native as probe


def test_output_must_be_fresh_and_parent_must_exist(tmp_path):
    with pytest.raises(ValueError, match="already exists"):
        probe._require_fresh_output(tmp_path)
    assert probe._require_fresh_output(tmp_path / "NEW_ONLY") == (
        tmp_path / "NEW_ONLY"
    ).resolve()
    with pytest.raises(ValueError, match="parent must already exist"):
        probe._require_fresh_output(tmp_path / "missing" / "new")


def test_probe_is_only_new_workbooks_and_bounded_content_clear():
    body = inspect.getsource(probe.native_probe)
    assert 'excel.Workbooks.Add()' in body
    assert "Workbooks.Open(" not in body
    assert "Application.Run" not in body
    assert 'dst.Range("A1:A20").ClearContents()' in body
    assert "dst.Cells.Clear()" not in body
    assert 'src.Range("A1:A2").Copy(Destination=dst.Range("A1:A2"))' in body
    assert 'dst.Shapes.AddShape(' in body
    assert 'dst.Range("A20").NumberFormat = "0.00"' in body
    assert 'format_before = str(dst.Range("A20").NumberFormat)' in body
    assert '"format_retained": str(dst.Range("A20").NumberFormat) == format_before' in body
    assert '"format_details": format_details' in body
    assert 'dst.Range("A20").Interior.Color = 65535' in body
    assert "FileFormat=51" in body
    assert "SaveChanges=False" in body


def test_nonwindows_fails_before_output_directory_creation(tmp_path, monkeypatch):
    monkeypatch.setattr(probe.sys, "platform", "linux")
    out = tmp_path / "not_created"
    with pytest.raises(RuntimeError, match="Windows"):
        probe.native_probe(out)
    assert not out.exists()


def test_explicit_nonacceptance_and_five_sheet_scope():
    assert len(probe.SHEETS) == 5
    contents = Path(probe.__file__).read_text(encoding="utf-8")
    assert '"CANDIDATE_NATIVE_EXCEL_CLEARCONTENTS_NO_VBA_RESTORE"' in contents
    assert "VBA_RESTORE_ACCEPTANCE=NO" in contents
    assert "EXISTING_WORKBOOKS_OPENED=NO" in contents
