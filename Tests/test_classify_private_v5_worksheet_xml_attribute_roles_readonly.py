"""Synthetic tests for value-free V5 worksheet attribute role classification."""
from __future__ import annotations

import inspect
from zipfile import ZipFile

import pytest

from tools import classify_private_v5_worksheet_xml_attribute_roles_readonly as d
from tools.classify_private_v5_worksheet_xml_fields_readonly import classify_worksheet_xml
from tools.inspect_h10_v5_deep_package_readonly import SafetyStop


def test_known_schema_field_roles_and_unknown_values_fail_review():
    assert d.attribute_role("mergeCell", "ref") == "RANGE_REFERENCE"
    assert d.attribute_role("pageMargins", "left") == "LAYOUT_GEOMETRY"
    assert d.attribute_role("sheetView", "zoomScale") == "PRINT_OR_VIEW_SETTING"
    assert d.attribute_role("sheetProtection", "algorithmName") == "PROTECTION_OR_VALIDATION"
    assert d.attribute_role("drawing", "id") == "RANGE_REFERENCE"
    assert d.attribute_role("extLst", "something") == "STYLE_OR_FORMATTING"
    assert d.attribute_role("customPatient", "privateValue") == "UNKNOWN_REVIEW"


def test_reconcile_phone_and_identifier_like_attribute_counts_without_values():
    xml = (
        '<worksheet><sheetViews><sheetView zoomScale="123456789">'
        '</sheetView></sheetViews>'
        '<pageMargins left="12345678901"/>'
        '<extLst><private data="123456789"/></extLst>'
        '</worksheet>'
    ).encode()
    got = d.classify_xml_attributes(xml)
    prior = classify_worksheet_xml(xml)
    for rule in d.RULES:
        assert sum(value for (_, name), value in got.items() if name == rule) == (
            sum(value for (_, kind, name), value in prior.items()
                if kind == "ATTRIBUTE" and name == rule)
        )
    assert got[("UNKNOWN_REVIEW", "identifier_like")] == 1
    assert "private" not in repr(got)
    assert "123456789" not in repr(got)


def test_refuse_untrusted_private_candidate_before_zip_read(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    with ZipFile(target, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(SafetyStop, match="candidate_hash_mismatch"):
        d.audit(target, root)
    with pytest.raises(SafetyStop, match="private_path_rejected"):
        d.audit(target, tmp_path)


def test_never_waives_prior_xml_privacy_gate_or_prints_values():
    source = inspect.getsource(d.audit)
    cli = inspect.getsource(d.main)
    assert "previous_audit(source, private_root)" in source
    assert "attribute_role_count_mismatch" in source
    assert "unexpected_nonattribute_worksheet_finding" in source
    assert "SOURCE_HASH_UNCHANGED=YES" in cli
    assert "PRIVACY_ACCEPTANCE=NO" in cli
    assert "KNOWN_SCHEMA_DOES_NOT_MEAN_PRIVACY_CLEARED=YES" in cli
    assert "print(member.filename)" not in cli
    assert "print(value)" not in cli
    assert "workbook.Save" not in source + cli
