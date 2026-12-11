"""Synthetic-only safety tests for the conservative private V5 OPC inventory."""
from __future__ import annotations

import hashlib
from pathlib import Path
import sys
import zipfile

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Python"))
from tools.inspect_h10_v5_deep_package_readonly import (  # noqa: E402
    SafetyStop, _category, _safe_member, _scan_xml_text, inspect, main,
)


def _package(path: Path, extra: dict[str, bytes] | None = None) -> None:
    entries = {
        "[Content_Types].xml": b"<Types/>",
        "_rels/.rels": b"<Relationships/>",
        "xl/workbook.xml": b"<workbook><definedNames><definedName>FICTIONAL_A</definedName></definedNames></workbook>",
        "xl/worksheets/sheet1.xml": b"<worksheet><sheetData/></worksheet>",
        "xl/sharedStrings.xml": b"<sst><si><t>FICTIONAL_B</t></si></sst>",
        "xl/vbaProject.bin": b"FICTIONAL_VBA",
    }
    entries.update(extra or {})
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for name, body in entries.items():
            z.writestr(name, body)


def test_synthetic_inventory_is_read_only_and_never_approves_privacy(tmp_path, capsys):
    candidate = tmp_path / "fictional.xlsm"
    _package(candidate, {
        "xl/charts/chart1.xml": b"<chart><cache>FICTIONAL_C</cache></chart>",
        "xl/drawings/drawing1.xml": b"<drawing>FICTIONAL_D</drawing>",
        "xl/comments/comment1.xml": b"<comments>FICTIONAL_E</comments>",
        "docProps/core.xml": b"<properties>FICTIONAL_F</properties>",
        "xl/embeddings/oleObject1.bin": b"FICTIONAL_G",
    })
    before = hashlib.sha256(candidate.read_bytes()).hexdigest()
    assert main(["--workbook", str(candidate), "--private-root", str(tmp_path)]) == 0
    stdout = capsys.readouterr().out
    assert "H10_V5_DEEP_PACKAGE_AUDIT=REVIEW_REQUIRED" in stdout
    assert "PRIVACY_ACCEPTANCE=NO" in stdout
    assert "COUNT_CHARTS=1" in stdout
    assert "COUNT_COMMENTS=1" in stdout
    assert "COUNT_EMBEDDINGS=1" in stdout
    assert "MACROS_EXECUTED=NO" in stdout
    assert "FICTIONAL_" not in stdout
    assert hashlib.sha256(candidate.read_bytes()).hexdigest() == before


@pytest.mark.parametrize("bad_name", [
    "../private.xml", "/absolute.xml", "xl/../private.xml"
])
def test_unsafe_member_rejected(tmp_path, bad_name):
    candidate = tmp_path / "unsafe.xlsm"
    _package(candidate, {bad_name: b"<secret/>"})
    with pytest.raises(SafetyStop, match="unsafe_member"):
        inspect(candidate)


def test_backslash_member_is_explicitly_rejected_before_zip_normalization():
    # On Windows zipfile.ZipInfo normalizes backslashes to '/', so creating
    # an archive with writestr would test a *different* member name.
    # Exercise the exact raw-name validation rule independently instead.
    assert _safe_member("xl\\\\private.xml") is False
    assert _safe_member("xl/private.xml") is True


def test_casefold_duplicate_zip_names_rejected(tmp_path):
    candidate = tmp_path / "duplicate.xlsm"
    _package(candidate, {"XL/WORKBOOK.XML": b"<workbook/>"})
    with pytest.raises(SafetyStop, match="duplicate_member"):
        inspect(candidate)


def test_invalid_xml_rejected_without_printing_contents(tmp_path, capsys):
    candidate = tmp_path / "invalid.xlsm"
    _package(candidate, {"xl/comments/comment1.xml": b"<FICTIONAL_SECRET"})
    assert main(["--workbook", str(candidate), "--private-root", str(tmp_path)]) == 2
    stdout = capsys.readouterr().out
    assert "SAFETY_STOP" in stdout
    assert "FICTIONAL_SECRET" not in stdout
    assert "PRIVACY_ACCEPTANCE=NO" in stdout


def test_corrupt_zip_rejected(tmp_path):
    candidate = tmp_path / "corrupt.xlsm"
    candidate.write_bytes(b"not-a-valid-zip")
    with pytest.raises(SafetyStop, match="unreadable_package"):
        inspect(candidate)


def test_rejects_non_xlsm_and_symlink(tmp_path):
    candidate = tmp_path / "input.xlsx"
    candidate.write_bytes(b"")
    with pytest.raises(SafetyStop, match="invalid_input"):
        inspect(candidate)
    target = tmp_path / "actual.xlsm"
    _package(target)
    link = tmp_path / "alias.xlsm"
    try:
        link.symlink_to(target)
    except (OSError, NotImplementedError):
        pytest.skip("Symlinks not available on this platform")
    with pytest.raises(SafetyStop, match="invalid_input"):
        inspect(link)


def test_category_contract_contains_all_known_risk_surfaces():
    examples = {
        "xl/worksheets/sheet1.xml": "worksheets",
        "xl/sharedStrings.xml": "shared_strings",
        "xl/charts/chart1.xml": "charts",
        "xl/drawings/drawing1.xml": "drawings",
        "xl/threadedComments/threadedComment1.xml": "comments",
        "xl/pivotCache/pivotCacheDefinition1.xml": "pivot",
        "docProps/app.xml": "names_and_properties",
        "xl/externalLinks/externalLink1.xml": "external_and_connections",
        "customXml/item1.xml": "custom_xml",
        "xl/vbaProject.bin": "vba",
        "xl/activeX/activeX1.bin": "embeddings",
        "xl/media/image1.png": "media",
        "xl/_rels/workbook.xml.rels": "relationships",
    }
    for member, category in examples.items():
        assert _category(member) == category


def test_cli_rejects_candidate_outside_explicit_private_root(tmp_path, capsys):
    private_root = tmp_path / "private"
    private_root.mkdir()
    elsewhere = tmp_path / "outside"
    elsewhere.mkdir()
    candidate = elsewhere / "fictional.xlsm"
    _package(candidate)
    assert main(["--workbook", str(candidate), "--private-root", str(private_root)]) == 2
    output = capsys.readouterr().out
    assert "REASON_CODE=outside_private_root" in output
    assert "PRIVACY_ACCEPTANCE=NO" in output
    assert str(candidate) not in output


def test_cli_rejects_invalid_private_root(tmp_path, capsys):
    candidate = tmp_path / "fictional.xlsm"
    _package(candidate)
    assert main(["--workbook", str(candidate), "--private-root", str(tmp_path / "missing")]) == 2
    output = capsys.readouterr().out
    assert "REASON_CODE=invalid_private_root" in output
    assert str(candidate) not in output


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _rels(target: str, *, external: bool = False) -> bytes:
    mode = ' TargetMode="External"' if external else ""
    return (
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId1" Type="urn:fictional" Target="{target}"{mode}/>'
        '</Relationships>'
    ).encode("utf-8")


def test_internal_opc_relationship_target_resolves(tmp_path):
    candidate = tmp_path / "linked.xlsm"
    _package(candidate, {
        "_rels/.rels": _rels("xl/workbook.xml"),
        "xl/_rels/workbook.xml.rels": _rels("worksheets/sheet1.xml"),
    })
    status, _, _, _, _ = inspect(candidate, private_root=tmp_path)
    assert status == "REVIEW_REQUIRED"


@pytest.mark.parametrize("target, reason", [
    ("xl/missing.xml", "missing_relationship_target"),
    ("../../outside.xml", "unsafe_relationship_target"),
    ("https://example.invalid/path", "invalid_relationship_target"),
])
def test_internal_opc_relationship_bad_target_fails_closed(tmp_path, target, reason):
    candidate = tmp_path / "untrusted.xlsm"
    _package(candidate, {"_rels/.rels": _rels(target)})
    with pytest.raises(SafetyStop, match=reason):
        inspect(candidate, private_root=tmp_path)


def test_external_relationship_is_not_treated_as_private_clearance(tmp_path):
    candidate = tmp_path / "external.xlsm"
    _package(candidate, {
        "_rels/.rels": _rels("https://example.invalid/fictional", external=True),
    })
    status, counts, _, _, _ = inspect(candidate, private_root=tmp_path)
    assert status == "REVIEW_REQUIRED"
    assert counts["relationships"] == 1


def test_relationship_for_nonexistent_source_part_rejected(tmp_path):
    candidate = tmp_path / "orphan-rels.xlsm"
    _package(candidate, {
        "xl/_rels/missing.xml.rels": _rels("../worksheets/sheet1.xml"),
    })
    with pytest.raises(SafetyStop, match="missing_relationship_source"):
        inspect(candidate, private_root=tmp_path)


def test_xml_text_scanner_detects_fictional_probes_and_contact_patterns_without_returning_values():
    payload = (
        b'<root><cell>FICTIONAL_PATIENT_731</cell>'
        b'<contact>demo.person@example.invalid</contact>'
        b'<phone>+30 210 555 0199</phone></root>'
    )
    assert _scan_xml_text(payload, probe_tokens=("FICTIONAL_PATIENT_731",)) == 3


def test_xml_text_scanner_counts_only_and_never_exposes_matched_values(tmp_path, capsys):
    candidate = tmp_path / "fictional-sensitive.xlsm"
    _package(candidate, {
        "xl/comments/comment1.xml": (
            b'<comments><text>fictional.contact@example.invalid</text>'
            b'<text>FICTIONAL_PATIENT_992</text></comments>'
        )
    })
    assert main(["--workbook", str(candidate), "--private-root", str(tmp_path)]) == 0
    output = capsys.readouterr().out
    assert "TEXTUAL_SENSITIVE_FINDINGS=1" in output
    assert "fictional.contact@example.invalid" not in output
    assert "FICTIONAL_PATIENT_992" not in output


def test_xml_text_scanner_rejects_malformed_xml():
    with pytest.raises(Exception):
        _scan_xml_text(b"<broken>")


def test_xml_text_scanner_checks_attribute_values_and_phone_like_values():
    payload = (
        b'<root contact="attribute.person@example.invalid">'
        b'<phone>+30 210 555 0199</phone></root>'
    )
    assert _scan_xml_text(payload) == 2


def test_xml_relationship_targets_are_included_in_redacted_text_scan():
    payload = (
        f'<Relationships xmlns="{REL_NS}">'
        '<Relationship Id="rId1" Type="urn:test" '
        'Target="https://fictional.example.invalid/contact@example.invalid" '
        'TargetMode="External"/>'
        '</Relationships>'
    ).encode("utf-8")
    assert _scan_xml_text(payload) == 1


@pytest.mark.parametrize("candidate", ["123456789", "12345678901"])
def test_xml_text_scanner_flags_possible_national_identifier_shapes(candidate):
    payload = f"<root><identifier>{candidate}</identifier></root>".encode("ascii")
    assert _scan_xml_text(payload) == 1


@pytest.mark.parametrize("candidate", ["0123456789", "123456789012"])
def test_xml_text_scanner_does_not_match_identifier_shapes_inside_longer_numbers(candidate):
    payload = f"<root><identifier>{candidate}</identifier></root>".encode("ascii")
    assert _scan_xml_text(payload) == 0


def test_package_inspection_applies_synthetic_probes_across_textual_surfaces(tmp_path):
    candidate = tmp_path / "fictional-probe-surfaces.xlsm"
    _package(candidate, {
        "xl/worksheets/sheet1.xml": (
            b'<worksheet><c><f>1+1</f><v>FICTIONAL_CACHED_VALUE</v></c></worksheet>'
        ),
        "xl/charts/chart1.xml": b"<chart><cache>FICTIONAL_CHART_CACHE</cache></chart>",
        "xl/drawings/drawing1.xml": (
            b'<drawing><shape descr="FICTIONAL_SHAPE_TEXT"/></drawing>'
        ),
        "xl/comments/comment1.xml": b"<comments><text>FICTIONAL_COMMENT</text></comments>",
        "docProps/core.xml": b"<properties><title>FICTIONAL_PROPERTY</title></properties>",
        "customXml/item1.xml": b"<root>FICTIONAL_CUSTOM_XML</root>",
        "_rels/.rels": _rels(
            "https://example.invalid/FICTIONAL_EXTERNAL_TARGET",
            external=True,
        ),
    })
    probes = (
        "FICTIONAL_A",
        "FICTIONAL_B",
        "FICTIONAL_CACHED_VALUE",
        "FICTIONAL_CHART_CACHE",
        "FICTIONAL_SHAPE_TEXT",
        "FICTIONAL_COMMENT",
        "FICTIONAL_PROPERTY",
        "FICTIONAL_CUSTOM_XML",
        "FICTIONAL_EXTERNAL_TARGET",
    )

    status, _, xml_count, opaque_count, findings = inspect(
        candidate,
        private_root=tmp_path,
        probe_tokens=probes,
    )

    assert status == "REVIEW_REQUIRED"
    assert xml_count >= len(probes)
    assert opaque_count >= 1
    assert findings == len(probes)


@pytest.mark.parametrize("probe_tokens", [
    ["FICTIONAL_LIST_IS_NOT_ALLOWED"],
    ("",),
    ("X" * 129,),
    (None,),
])
def test_package_inspection_rejects_invalid_synthetic_probe_tokens(tmp_path, probe_tokens):
    candidate = tmp_path / "invalid-probe-tokens.xlsm"
    _package(candidate)
    with pytest.raises(SafetyStop, match="invalid_probe_tokens"):
        inspect(candidate, private_root=tmp_path, probe_tokens=probe_tokens)
