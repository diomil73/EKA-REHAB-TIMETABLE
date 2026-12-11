"""Synthetic tests for historical V5 ledger source tracing."""
from __future__ import annotations

from pathlib import Path
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Python"))

from tools.trace_h10_v5_ledger_historical_source_readonly import (  # noqa: E402
    SafetyStop,
    compare_sources,
    extract_template_source,
    parse_git_history,
)


def test_extract_template_source_reads_only_vba_code_block():
    text = "MODULE_NAME = 'x'\nVBA_CODE = r'''Option Explicit\nSub A()\nEnd Sub\n'''\n"
    assert extract_template_source(text) == "Option Explicit\nSub A()\nEnd Sub"


def test_extract_template_source_fails_closed_when_missing():
    with pytest.raises(SafetyStop, match="historical_template_source_not_found"):
        extract_template_source("MODULE_NAME = 'x'")


def test_parse_git_history_accepts_full_sha_and_metadata():
    rows = parse_git_history(
        "a" * 40 + "|2026-12-01T10:00:00+02:00|sample commit\ninvalid\n"
    )
    assert rows == [("a" * 40, "2026-12-01T10:00:00+02:00", "sample commit")]


def test_compare_sources_finds_exact_match_and_orders_best_candidate_first():
    actual = "Option Explicit\nSub A()\nEnd Sub"
    rows = compare_sources(actual, [
        ("b" * 40, "2026-12-02", "different", "Option Explicit\nSub B()\nEnd Sub"),
        ("a" * 40, "2026-12-01", "exact", actual + "\n"),
    ])
    assert rows[0]["exact"] is True
    assert rows[0]["commit"] == "a" * 40
    assert rows[0]["similarity"] == 1.0
    assert rows[1]["exact"] is False


def test_comparison_results_do_not_include_vba_source_text():
    marker = "FICTIONAL_VBA_PRIVATE_MARKER_7351"
    rows = compare_sources(marker, [
        ("a" * 40, "2026-12-01", "synthetic", marker),
    ])
    assert marker not in repr(rows)
    assert rows[0]["exact"] is True
