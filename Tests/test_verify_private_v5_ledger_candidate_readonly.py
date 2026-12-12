"""Synthetic-only tests for published V5 candidate independent preflight."""
from __future__ import annotations

import inspect
from pathlib import Path
from zipfile import ZipFile

import pytest

from tools import verify_private_v5_ledger_candidate_readonly as d


def test_rejects_non_private_paths_without_opening_excel(tmp_path):
    root = tmp_path / "DIOMIL_PRIVATE"
    root.mkdir()
    src = root / "V5.xlsm"
    dst = root / "candidate.xlsm"
    src.write_bytes(b"synthetic")
    dst.write_bytes(b"synthetic different")
    with pytest.raises(d.CandidateVerificationError, match="original_v5_hash_mismatch"):
        d.validate_paths(src, dst, root)
    with pytest.raises(d.CandidateVerificationError, match="private_workbook_paths_invalid"):
        d.validate_paths(src, src, root)


def test_rejects_changed_package_member_set(tmp_path):
    before = tmp_path / "before.xlsm"
    after = tmp_path / "after.xlsm"
    with ZipFile(before, "w") as archive:
        archive.writestr("xl/vbaProject.bin", b"FAKE TEST BINARY")
        archive.writestr("xl/workbook.xml", "TEST")
    with ZipFile(after, "w") as archive:
        archive.writestr("xl/vbaProject.bin", b"FAKE TEST BINARY")
    with pytest.raises(d.CandidateVerificationError, match="office_package_member_set_changed"):
        d.inspect_packages(before, after)


def test_identical_member_inventory_reports_counts_without_private_content(tmp_path):
    a = tmp_path / "a.xlsm"
    b = tmp_path / "b.xlsm"
    for path in (a, b):
        with ZipFile(path, "w") as archive:
            archive.writestr("xl/vbaProject.bin", b"TEST")
            archive.writestr("xl/workbook.xml", "SYNTHETIC")
    assert d.inspect_packages(a, b) == (2, 2)


def test_preflight_has_readonly_contract_no_write_and_no_operational_acceptance():
    source = inspect.getsource(d.verify)
    assert "validate_paths(source, candidate, private_root)" in source
    assert "assert_clean_native_demo_shell(dst)" in source
    assert "assert_application_contract(dst)" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source
    assert ".Save(" not in source
    assert ".SaveAs(" not in source
