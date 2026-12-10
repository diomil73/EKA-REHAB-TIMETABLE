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
    SafetyStop, _category, _safe_member, inspect, main,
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
