from __future__ import annotations

import inspect

from Python.tools import diagnose_daily_replacement_facts_ownership_native as diagnostic


def test_native_replacement_facts_probe_targets_production_status_only_worker():
    from tools.restore_daily_replacement_facts import (
        REPLACEMENT_FACT_HEADERS,
        _RestoreOutputBackend,
    )

    assert diagnostic.REPLACEMENT_FACT_HEADERS == REPLACEMENT_FACT_HEADERS
    source = inspect.getsource(diagnostic._run_case)
    assert "backend._mark_replacement_fact_rows(workbook)" in source
    assert "changed_cells == {(2, 10)}" in source
    assert "UpdateLinks=0, ReadOnly=True" in source


def test_native_replacement_facts_probe_covers_all_fail_closed_cases():
    source = inspect.getsource(diagnostic.native_probe)
    for case in ('"valid"', '"malformed"', '"duplicate"', '"missing"'):
        assert case in source
    assert "AutomationSecurity = 3" in source
    assert "full_restore_or_apply_invoked" in source
    assert "FULL_RESTORE_OR_APPLY_INVOKED=NO" in source


def test_native_replacement_facts_probe_preserves_non_owned_columns_and_rows():
    source = inspect.getsource(diagnostic._run_case)
    assert 'facts.Range("K2").Value2 == "OUTSIDE_SCHEMA_K_SENTINEL"' in source
    assert 'facts.Range("L2").Value2 == "OUTSIDE_SCHEMA_L_SENTINEL"' in source
    assert "unrelated_row_preserved" in source
    assert "save_close_readonly_reopen_unchanged" in source

def test_native_replacement_facts_snapshot_uses_cells_not_worksheet_visibility():
    source = inspect.getsource(diagnostic._snapshot)
    assert '"cells": tuple(' in source
    assert "facts.Visible" not in source

def test_native_replacement_facts_probe_reports_exact_com_failure_stage():
    source = inspect.getsource(diagnostic._run_case)
    assert "NATIVE_FAILURE_STAGE=" in source
    assert 'stage = "production_status_worker"' in source
    main_source = inspect.getsource(diagnostic.main)
    assert "traceback.print_exc()" in main_source

def test_native_replacement_facts_fixture_has_visible_companion_for_veryhidden_worker():
    source = inspect.getsource(diagnostic._write_fixture)
    assert 'workbook.Worksheets.Add(' in source
    assert 'After=workbook.Worksheets(workbook.Worksheets.Count)' in source
    assert '"FICTIONAL_VISIBLE_SUPPORT"' in source
    run_source = inspect.getsource(diagnostic._run_case)
    assert 'int(facts.Visible) == 2' in run_source
    assert 'int(reopened_facts.Visible) == 2' in run_source
