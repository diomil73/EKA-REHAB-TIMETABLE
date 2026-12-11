"""Synthetic-only tests for read-only V5/history VBA source comparison."""
from __future__ import annotations

from pathlib import Path
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Python"))

from tools.compare_private_v5_vba_source_readonly import (  # noqa: E402
    SafetyStop,
    _private_file,
    canonical_source,
    source_digest,
    summarize_sources,
)


def test_source_canonicalization_normalizes_only_line_endings_and_trailing_newlines():
    assert canonical_source("A\r\nB\r\n") == "A\nB"
    assert source_digest("A\r\nB\r\n") == source_digest("A\nB")


def test_source_summary_matches_exact_component_source_across_history():
    inventories = {
        "V5": {
            "modLedger": source_digest("Private source A"),
            "modSchedule": source_digest("Private source B"),
            "Sheet1": source_digest("Private source C"),
        },
        "S": {
            "modLedger": source_digest("Private source A"),
            "modSchedule": source_digest("Older source"),
        },
        "X": {
            "modLedger": source_digest("Private source A"),
            "modSchedule": source_digest("Private source B"),
            "Sheet1": source_digest("Different source"),
            "modExtra": source_digest("Historical extra"),
        },
    }

    rows = summarize_sources(inventories)
    by_name = {row["component"]: row for row in rows}

    assert by_name["modLedger"]["exact_source_matches"] == ["S", "X"]
    assert by_name["modSchedule"]["exact_source_matches"] == ["X"]
    assert by_name["Sheet1"]["exact_source_matches"] == []
    assert by_name["Sheet1"]["historical_present"] == ["X"]


@pytest.mark.parametrize("inventories", [
    {"V5": {"m": source_digest("A")}},
    {"S": {"m": source_digest("A")}},
])
def test_summary_requires_v5_and_at_least_one_history(inventories):
    with pytest.raises(SafetyStop, match="v5_and_history_required"):
        summarize_sources(inventories)


def test_private_file_must_be_inside_explicit_private_root(tmp_path):
    root = tmp_path / "private"
    root.mkdir()
    candidate = root / "V5.xlsm"
    candidate.write_bytes(b"fictional")
    assert _private_file(candidate, root) == candidate.resolve()


def test_private_file_rejects_outside_root(tmp_path):
    root = tmp_path / "private"
    root.mkdir()
    outside = tmp_path / "outside.xlsm"
    outside.write_bytes(b"fictional")
    with pytest.raises(SafetyStop, match="workbook_outside_private_root"):
        _private_file(outside, root)


def test_private_file_rejects_wrong_extension(tmp_path):
    root = tmp_path / "private"
    root.mkdir()
    candidate = root / "V5.xlsx"
    candidate.write_bytes(b"fictional")
    with pytest.raises(SafetyStop, match="invalid_workbook_path"):
        _private_file(candidate, root)


def test_private_file_rejects_symlink(tmp_path):
    root = tmp_path / "private"
    root.mkdir()
    target = root / "real.xlsm"
    target.write_bytes(b"fictional")
    link = root / "alias.xlsm"
    try:
        link.symlink_to(target)
    except (OSError, NotImplementedError):
        pytest.skip("Symlinks unavailable")
    with pytest.raises(SafetyStop, match="invalid_workbook_path"):
        _private_file(link, root)


def test_source_summary_never_returns_source_text():
    marker = "FICTIONAL_PRIVATE_VBA_SOURCE_9182"
    rows = summarize_sources({
        "V5": {"modExample": source_digest(marker)},
        "S": {"modExample": source_digest(marker)},
    })
    rendered = repr(rows)
    assert marker not in rendered
    assert rows[0]["exact_source_matches"] == ["S"]
