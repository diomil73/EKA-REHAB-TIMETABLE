"""Synthetic tests for four-group local-only privacy review."""
from __future__ import annotations

import csv
from pathlib import Path

import pytest

from tools import review_private_v5_unknown_xml_pairs_local as d
from tools.prepare_private_v5_unknown_xml_pairs_report import SafetyStop


def report(root):
    p = root / d.REPORT_BASENAME
    with p.open("w", encoding="utf-8", newline="") as out:
        writer = csv.DictWriter(out, fieldnames=d.INPUT_COLUMNS)
        writer.writeheader()
        for i, count in enumerate((8, 7, 5, 1)):
            writer.writerow({
                "xml_element_name_private": "fictionalElement" + str(i),
                "xml_attribute_name_private": "fictionalAttr" + str(i),
                "detector": "phone_like" if i < 3 else "identifier_like",
                "matching_field_count": count,
                "review_status": "NOT_CLEARED",
            })


def test_read_private_report_and_record_review_without_clearance(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    report(root)
    rows = d.load_report(root)
    assert len(rows) == 4
    local_screen = []
    answers = iter(("1", "", "3", "2"))
    results = d.review(rows, input_fn=lambda _: next(answers), print_fn=local_screen.append)
    assert [r["local_reviewer_classification"] for r in results] == [
        d.DECISIONS["1"], d.DECISIONS["2"], d.DECISIONS["3"], d.DECISIONS["2"],
    ]
    assert all(r["clearance"] == "NOT_CLEARED" for r in results)
    d.save_decisions(root, results)
    text = (root / d.OUTPUT_NAME).read_text(encoding="utf-8")
    assert "NOT_CLEARED" in text
    with pytest.raises(SafetyStop, match="decisions_report_already_exists_or_unsafe"):
        d.save_decisions(root, results)


def test_refuse_malformed_input_and_untrusted_root(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    report(root)
    with pytest.raises(SafetyStop, match="invalid_private_root"):
        d.load_report(tmp_path)
    path = root / d.REPORT_BASENAME
    text = path.read_text(encoding="utf-8")
    path.write_text(text.replace("NOT_CLEARED", "CLEARED"), encoding="utf-8")
    with pytest.raises(SafetyStop, match="invalid_group_fields"):
        d.load_report(root)


def test_invalid_choice_never_saves(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    report(root)
    rows = d.load_report(root)
    with pytest.raises(SafetyStop, match="invalid_review_choice"):
        d.review(rows, input_fn=lambda _: "4", print_fn=lambda _: None)
    assert not (root / d.OUTPUT_NAME).exists()
