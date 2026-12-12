"""Synthetic-only tests for privacy-safe V5 historical ledger line comparison."""
from __future__ import annotations

import inspect

from tools import compare_h10_v5_ledger_to_20261101_readonly as d


def test_readonly_diff_identifies_changed_line_without_source_disclosure():
    original = "Option Explicit\nPublic Sub Restore()\nEnd Sub"
    candidate = "Option Explicit\nPublic Sub Changed()\nEnd Sub"
    rows = d.report_difference(original, candidate)
    assert len(rows) == 1
    assert rows[0]["kind"] == "REPLACE"
    assert rows[0]["old_lines"] == "2-2"
    assert rows[0]["v5_lines"] == "2-2"
    assert rows[0]["whitespace_only"] is False
    assert "Restore()" not in repr(rows) and "Changed()" not in repr(rows)


def test_readonly_diff_distinguishes_whitespace_from_content_change():
    rows = d.report_difference("Option Explicit\nCall Run()", "Option Explicit\n  Call   Run( )")
    assert len(rows) == 1
    assert rows[0]["whitespace_only"] is True


def test_readonly_diff_source_enforces_private_hashes_and_no_write():
    source = inspect.getsource(d.main)
    assert "digest(previous) != HISTORICAL_SHA" in source
    assert "digest(actual) != ACTUAL_SHA" in source
    assert "VBA_SOURCE_PRINTED=NO" in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "_private_candidate(" in source
    assert "_read_v5_source(" in source
    assert "SaveAs(" not in source
