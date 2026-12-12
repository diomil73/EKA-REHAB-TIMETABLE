"""Synthetic tests for exact-pair private V5 worksheet XML privacy triage."""
from __future__ import annotations

import inspect
from zipfile import ZipFile

import pytest

from tools import classify_private_v5_worksheet_xml_exact_pairs_readonly as d
from tools.classify_private_v5_worksheet_xml_attribute_roles_readonly import classify_xml_attributes
from tools.inspect_h10_v5_deep_package_readonly import SafetyStop


def test_standard_roles_require_exact_pair_not_merely_known_element():
    assert d.exact_role("sheetProtection", "password") == "STANDARD_PROTECTION_HASH_OR_FLAGS"
    assert d.exact_role("sheetProtection", "privateUnknown") == "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW"
    assert d.exact_role("dataValidation", "sqref") == "STANDARD_VALIDATION_SETTINGS"
    assert d.exact_role("sheetView", "zoomScale") == "STANDARD_SELECTION_AND_VIEW"
    assert d.exact_role("sheetView", "randomUnknown") == "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW"
    assert d.exact_role("worksheet", "customName") == "UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW"


def test_reconcile_counts_without_printing_private_xml_values():
    xml = (
        '<worksheet><sheetProtection password="123456789" unknown="12345678901"/>'
        '<sheetViews><sheetView zoomScale="123456789"/></sheetViews>'
        '<extLst><private value="123456789"/></extLst></worksheet>'
    ).encode()
    got = d.classify(xml)
    old = classify_xml_attributes(xml)
    for rule in d.RULES:
        assert sum(count for (_, name), count in got.items() if name == rule) == (
            sum(count for (_, name), count in old.items() if name == rule)
        )
    assert got[("STANDARD_PROTECTION_HASH_OR_FLAGS", "identifier_like")] == 1
    assert got[("UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW", "identifier_like")] == 2
    assert "123456789" not in repr(got)


def test_wrong_private_hash_and_root_fail_closed(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    with ZipFile(target, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(SafetyStop, match="candidate_hash_mismatch"):
        d.audit(target, root)
    with pytest.raises(SafetyStop, match="private_path_rejected"):
        d.audit(target, tmp_path)


def test_strict_prior_gate_no_private_output_or_acceptance():
    source = inspect.getsource(d.audit)
    cli = inspect.getsource(d.main)
    assert "previous_audit(source, private_root)" in source
    assert "exact_pair_count_mismatch" in source
    assert "KNOWN_PAIR_IS_NOT_PRIVACY_CLEARANCE=YES" in cli
    assert "PRIVACY_ACCEPTANCE=NO" in cli
    assert "SOURCE_HASH_UNCHANGED=YES" in cli
    assert "print(member.filename)" not in cli
    assert "workbook.Save" not in source + cli
