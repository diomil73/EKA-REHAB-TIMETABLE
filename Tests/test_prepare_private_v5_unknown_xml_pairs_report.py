"""Synthetic-only tests for strictly local private XML pair review artifact."""
from __future__ import annotations

import csv
from collections import Counter
import inspect
from zipfile import ZipFile

import pytest

from tools import prepare_private_v5_unknown_xml_pairs_report as d
from tools.inspect_h10_v5_deep_package_readonly import SafetyStop


def test_unknown_pairs_grouped_by_element_and_attribute_without_values():
    xml = (
        '<worksheet><custom key="123456789" another="not-matched"/>'
        '<sheetProtection unexpected="12345678901"/>'
        '<sheetProtection password="123456789"/>'
        '</worksheet>'
    ).encode()
    got = d.unknown_pairs(xml)
    assert got[("custom", "key", "identifier_like")] == 1
    assert got[("sheetProtection", "unexpected", "identifier_like")] == 1
    assert not any(attr == "password" for _, attr, _ in got)
    assert "123456789" not in repr(got)


def test_private_report_has_no_values_and_cannot_overwrite(tmp_path, monkeypatch):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    with ZipFile(target, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("xl/worksheets/sheet1.xml", '<worksheet><custom key="123456789"/></worksheet>')
    output = root / d.REPORT_BASENAME
    monkeypatch.setattr(d, "sha", lambda _: d.EXPECTED_SHA256)
    monkeypatch.setattr(d, "prior_audit", lambda *_: Counter({(d.UNKNOWN, "identifier_like"): 1}))
    count, fields = d.produce(target, root, output)
    assert count == fields == 1
    data = output.read_text(encoding="utf-8")
    assert "123456789" not in data
    assert "sheet1.xml" not in data
    assert "NOT_CLEARED" in data
    assert "custom,key,identifier_like,1" in data
    with pytest.raises(SafetyStop, match="review_report_already_exists"):
        d.produce(target, root, output)


def test_refuse_wrong_root_and_hash(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    target.write_bytes(b"synthetic data")
    output = root / d.REPORT_BASENAME
    with pytest.raises(SafetyStop, match="candidate_hash_mismatch"):
        d.produce(target, root, output)
    with pytest.raises(SafetyStop, match="private_path_rejected"):
        d.produce(target, tmp_path, output)


def test_cli_is_local_only_no_raw_data_or_acceptance():
    cli = inspect.getsource(d.main)
    body = inspect.getsource(d.produce)
    assert "REPORT_MUST_NOT_BE_UPLOADED_OR_PASTED=YES" in cli
    assert "PRIVACY_ACCEPTANCE=NO" in cli
    assert 'output.open("x"' in body
    assert "prior_audit(source, private_root)" in body
    assert "SOURCE_HASH_UNCHANGED=YES" in cli
    assert "workbook.Save" not in cli + body
    assert "print(element)" not in cli
