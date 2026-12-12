"""Synthetic-only tests for safe XML field-context triage."""
from __future__ import annotations

import inspect
from pathlib import Path
from zipfile import ZipFile

import pytest

from tools import classify_private_v5_xml_field_context_readonly as d
from tools.classify_private_v5_xml_privacy_findings_readonly import classify_xml
from tools.inspect_h10_v5_deep_package_readonly import SafetyStop


def test_context_rules_are_strict_fixed_labels_not_private_elements():
    assert d.context_for("worksheets", "{urn:test}v", None) == "CELL_VALUE"
    assert d.context_for("worksheets", "f", None) == "CELL_FORMULA"
    assert d.context_for("charts", "numCache", None) == "CHART_DATA_OR_REFERENCE"
    assert d.context_for("drawings", "off", "x") == "DRAWING_GEOMETRY"
    assert d.context_for("drawings", "sp", "descr") == "DRAWING_TEXT_OR_PROPERTY"
    assert d.context_for("names_and_properties", "creator", None) == "WORKBOOK_METADATA"
    assert d.context_for("worksheets", "PRIVATE_PATIENT_NAME", None) == "OTHER_XML_FIELD"


def test_reconcile_detector_counts_with_existing_xml_scan():
    xml = (
        '<root confidential="fictional.person@example.invalid">'
        '<v>123456789</v><f>12345678901</f>'
        '<x x="+30 210 555 0199">FICTIONAL_PRIVATE</x>'
        '</root>'
    ).encode()
    classified = d.classify_field_contexts(xml, "worksheets")
    old = classify_xml(xml)
    for rule in d.RULES:
        assert sum(count for (context, name), count in classified.items() if name == rule) == old[rule]
    assert classified[("CELL_VALUE", "identifier_like")] == 1
    assert classified[("CELL_FORMULA", "identifier_like")] == 1
    assert classified[("OTHER_XML_FIELD", "email")] == 1
    assert all("fictional.person" not in repr(x) for x in classified)


def test_drawing_geometric_and_textual_hits_separated():
    xml = '<drawing><off x="123456789" y="12"/><sp descr="12345678901"/></drawing>'.encode()
    data = d.classify_field_contexts(xml, "drawings")
    assert data[("DRAWING_GEOMETRY", "identifier_like")] == 1
    assert data[("DRAWING_TEXT_OR_PROPERTY", "identifier_like")] == 1


def test_unknown_candidate_hash_and_root_fail_closed(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    target = root / "synthetic.xlsm"
    with ZipFile(target, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(SafetyStop, match="candidate_hash_mismatch"):
        d.audit(target, root)
    with pytest.raises(SafetyStop, match="private_path_rejected"):
        d.audit(target, tmp_path)


def test_readonly_and_redaction_guards():
    source = inspect.getsource(d.audit)
    cli = inspect.getsource(d.main)
    assert "summarize(target, private_root)" in source
    assert "context_breakdown_inconsistent" in source
    assert "sha(target) != EXPECTED_SHA256" in source
    assert "PRIVACY_ACCEPTANCE=NO" in cli
    assert "OPAQUE_VBA_BINARY_REVIEW_REQUIRED=YES" in cli
    assert "print(member.filename)" not in cli
    assert "print(source)" not in cli
    assert "workbook.Save" not in source + cli
