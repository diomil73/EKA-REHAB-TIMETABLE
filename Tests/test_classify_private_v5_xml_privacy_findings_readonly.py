"""Synthetic-only tests for safe private XML privacy-count breakdown."""
from __future__ import annotations

import inspect as pyinspect
from pathlib import Path
from zipfile import ZipFile

import pytest

from tools import classify_private_v5_xml_privacy_findings_readonly as d
from tools.inspect_h10_v5_deep_package_readonly import SafetyStop


def test_xml_aggregate_counts_rules_without_exposing_values():
    xml = (
        '<root note="fictional.person@example.invalid">'
        '<x>+30 210 555 0199</x>'
        '<y>123456789</y>'
        '<z>not a contact</z>'
        '</root>'
    ).encode("utf-8")
    counts = d.classify_xml(xml)
    assert counts["email"] == 1
    assert counts["phone_like"] >= 1
    assert counts["identifier_like"] >= 1
    assert "fictional.person" not in repr(counts)


def test_xml_category_output_never_exposes_file_names_or_cell_values():
    source = pyinspect.getsource(d.main)
    assert "CATEGORY_" in source
    assert "ORIGINAL_SCANNER_FLAGGED_FIELDS=" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "print(info.filename)" not in source
    assert "print(args.workbook)" not in source


def test_rejects_mismatched_hash_before_opening_candidate(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    with ZipFile(target, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(SafetyStop, match="candidate_hash_mismatch"):
        d.summarize(target, root)


def test_rejects_non_private_root_before_content_read(tmp_path):
    root = tmp_path / "wrong_private_root"
    root.mkdir()
    target = root / "synthetic.xlsm"
    target.write_bytes(b"synthetic")
    with pytest.raises(SafetyStop, match="private_path_rejected"):
        d.summarize(target, root)


def test_reuses_full_existing_package_validation_and_hash_guard():
    source = pyinspect.getsource(d.summarize)
    assert "inspect(path, private_root=private_root)" in source
    assert "sha(path) != EXPECTED_SHA256" in source
    assert "privacy_breakdown_inconsistent" in source
