"""Synthetic-only tests for safe V5 ledger candidate construction."""
from __future__ import annotations

import inspect
from pathlib import Path

import pytest

from tools import build_private_v5_ledger_candidate_native as d


class FakeCode:
    def __init__(self, source):
        self.text = source
        self.CountOfLines = len(source.splitlines())

    def Lines(self, start, count):
        assert start == 1
        assert count == self.CountOfLines
        return self.text

    def DeleteLines(self, start, count):
        assert start == 1
        self.text = ""
        self.CountOfLines = 0

    def AddFromString(self, source):
        self.text = source
        self.CountOfLines = len(source.splitlines())


class FakeComponent:
    def __init__(self, name, source):
        self.Name = name
        self.CodeModule = FakeCode(source)


class FakeComponents:
    def __init__(self, components):
        self.items = components
        self.Count = len(components)

    def Item(self, name):
        if isinstance(name, int):
            return self.items[name - 1]
        return next(v for v in self.items if v.Name == name)


class FakeProject:
    def __init__(self, components):
        self.VBComponents = FakeComponents(components)


class FakeBook:
    def __init__(self, components):
        self.VBProject = FakeProject(components)


def test_approved_module_replacement_preserves_every_other_component():
    other = FakeComponent("modDailyInputAction", "Option Explicit\nSub Unchanged()\nEnd Sub")
    ledger = FakeComponent("modDailyChangeLedger", "Option Explicit")
    book = FakeBook([other, ledger])
    saved = {"modDailyInputAction": d.source_digest(other.CodeModule.text)}
    d.install_only_ledger_source(ledger)
    d.verify_others(book, saved)
    assert ledger.CodeModule.text == d.VBA_CODE
    assert other.CodeModule.text == "Option Explicit\nSub Unchanged()\nEnd Sub"


def test_replacement_does_not_accept_changed_other_components():
    other = FakeComponent("modDailyInputAction", "Sub Old()\nEnd Sub")
    ledger = FakeComponent("modDailyChangeLedger", d.VBA_CODE)
    book = FakeBook([other, ledger])
    other.CodeModule.text = "Sub Different()\nEnd Sub"
    with pytest.raises(d.SafetyStop, match="other_vba_module_source_changed"):
        d.verify_others(book, {"modDailyInputAction": d.source_digest("Sub Old()\nEnd Sub")})


def test_candidate_rejects_non_private_paths_and_existing_destinations(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    src = root / "V5.xlsm"
    src.write_bytes(b"synthetic workbook")
    dst = root / "out.xlsm"
    with pytest.raises(d.SafetyStop, match="v5_file_sha_mismatch"):
        d.validate_private_paths(src, dst, root)
    dst.write_bytes(b"occupied")
    with pytest.raises(d.SafetyStop, match="private_source_or_destination_invalid"):
        d.validate_private_paths(src, dst, root)


def test_build_guards_protect_source_and_prevent_macro_execution():
    source = inspect.getsource(d.build)
    assert source.index("excel.AutomationSecurity = 3") < source.index(
        "excel.Workbooks.Open("
    )
    assert "assert_clean_native_demo_shell(src)" in source
    assert "dst.open(\"xb\")" in source
    assert "workbook.Close(SaveChanges=False)" in source
    assert "if not success and published_by_this_run and dst.exists()" in source
    assert "APPLY_RESTORE_INVOKED=NO" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source


def test_readback_mismatch_metadata_never_reveals_vba_source(capsys):
    sentinel = "PRIVATE_SYNTHETIC_CLINICAL_MARKER_701"
    data = d.mismatch_metadata("Option Explicit\n" + sentinel, "Option Explicit\n" + sentinel[:-1])
    assert data["changed_line_count"] == 1
    assert data["changed_line_indexes_first_12"] == "2"
    assert sentinel not in repr(data)
    d.emit_mismatch_metadata("Option Explicit\n" + sentinel, "Option Explicit\nDifferent")
    output = capsys.readouterr().out
    assert sentinel not in output
    assert "VBA_READBACK_CHANGED_LINE_COUNT=1" in output


def test_readback_metadata_distinguishes_case_whitespace_and_character_loss():
    data = d.mismatch_metadata("Option Explicit\nSub Φ()", "option explicit\nSub ?( )")
    assert data["casefold_equal"] is False
    assert data["whitespace_and_case_equal"] is False
    assert data["actual_question_marks"] == 1
    assert data["expected_nonascii"] > data["actual_nonascii"]
