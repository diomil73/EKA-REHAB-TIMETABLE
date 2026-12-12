"""Synthetic-only tests for ancestry-aware worksheet privacy triage."""
from __future__ import annotations

import inspect
from zipfile import ZipFile

import pytest

from tools import classify_private_v5_worksheet_xml_fields_readonly as d
from tools.classify_private_v5_xml_field_context_readonly import _DETECTORS
from tools.inspect_h10_v5_deep_package_readonly import SafetyStop


def test_actual_cell_fields_have_precise_roles_and_preserve_detector_totals():
    xml = (
        '<worksheet><sheetData><row r="123456789">'
        '<c r="A1" s="1"><v>123456789</v><f>12345678901</f></c>'
        '</row></sheetData><some><v>123456789</v></some></worksheet>'
    ).encode()
    got = d.classify_worksheet_xml(xml)
    assert got[("CELL_VALUE", "TEXT", "identifier_like")] == 1
    assert got[("CELL_FORMULA", "TEXT", "identifier_like")] == 1
    assert got[("ROW_COLUMN_ATTRIBUTE", "ATTRIBUTE", "identifier_like")] == 1
    assert got[("WORKSHEET_STRUCTURE", "TEXT", "identifier_like")] == 1
    assert all("123456789" not in repr(x) for x in got)


def test_attributes_are_not_conflated_with_cell_text():
    xml = (
        '<worksheet><sheetData><row><c weird="123456789">'
        '<is><t>12345678901</t></is></c></row></sheetData>'
        '<extLst><extension strange="123456789"/></extLst></worksheet>'
    ).encode()
    got = d.classify_worksheet_xml(xml)
    assert got[("CELL_ATTRIBUTE", "ATTRIBUTE", "identifier_like")] == 1
    assert got[("CELL_TEXT", "TEXT", "identifier_like")] == 1
    assert got[("WORKSHEET_STRUCTURE", "ATTRIBUTE", "identifier_like")] == 1


def test_xml_text_tail_and_attributes_are_all_counted():
    xml = b'<worksheet><sheetData><row><c><v>123456789</v>12345678901</c></row></sheetData></worksheet>'
    got = d.classify_worksheet_xml(xml)
    assert sum(count for (_, _, kind), count in got.items() if kind == "identifier_like") == 2


def test_rejects_source_not_matching_hash_without_opening_package(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    with ZipFile(target, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(SafetyStop, match="candidate_hash_mismatch"):
        d.audit(target, root)
    with pytest.raises(SafetyStop, match="private_path_rejected"):
        d.audit(target, tmp_path)


def test_source_retains_strict_audit_and_no_save_or_value_display():
    source = inspect.getsource(d.audit)
    cli = inspect.getsource(d.main)
    assert "prior_audit(source, private_root)" in source
    assert "worksheet_context_counts_inconsistent" in source
    assert "SOURCE_HASH_UNCHANGED=YES" in cli
    assert "PRIVACY_ACCEPTANCE=NO" in cli
    assert "print(member.filename)" not in cli
    assert "workbook.Save" not in source + cli
