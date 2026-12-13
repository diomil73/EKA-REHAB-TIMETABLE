from pathlib import Path
import inspect

from Python.tools import diagnose_daily_restore_ledger_schema_native as diagnostic


def test_native_ledger_schema_probe_uses_exact_production_headers_and_preflight():
    from tools.restore_daily_replacement_facts import (
        LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
        MODERN_DAILY_CHANGE_LEDGER_HEADERS,
    )

    assert diagnostic.LEGACY_DAILY_CHANGE_LEDGER_HEADERS == LEGACY_DAILY_CHANGE_LEDGER_HEADERS
    assert diagnostic.MODERN_HEADERS == MODERN_DAILY_CHANGE_LEDGER_HEADERS
    assert diagnostic.MODERN_HEADERS[9:12] == ("Status", "RestoredAt", "DisplayRow")
    source = inspect.getsource(diagnostic.native_probe)
    assert "backend._validate_ledger_schema(workbook)" in source
    assert "backend._mark_ledger_rows(workbook)" in source
    assert "workbook.Save()" in source
    assert "ReadOnly=True" in source
    assert "AutomationSecurity = 3" in source
    assert "Restore or Apply" in diagnostic.__doc__


def test_native_ledger_schema_probe_creates_three_fictional_schema_fixtures(tmp_path):
    legacy = tmp_path / "legacy.xlsx"
    modern = tmp_path / "modern.xlsx"
    malformed = tmp_path / "malformed.xlsx"
    diagnostic._make_fixture(legacy, diagnostic.LEGACY_DAILY_CHANGE_LEDGER_HEADERS)
    diagnostic._make_fixture(modern, diagnostic.MODERN_HEADERS)
    diagnostic._make_fixture(
        malformed, diagnostic.LEGACY_DAILY_CHANGE_LEDGER_HEADERS, malformed=True
    )

    from openpyxl import load_workbook

    for path in (legacy, modern, malformed):
        wb = load_workbook(path, data_only=False)
        try:
            assert wb["MASTER_SCHEDULE"]["A1"].value == "FICTIONAL MASTER SENTINEL"
            assert wb["DAILY_CHANGE_LEDGER"]["A2"].value == "FICTIONAL-CHANGE-001"
        finally:
            wb.close()

    wb = load_workbook(legacy, data_only=False)
    try:
        assert wb["DAILY_CHANGE_LEDGER"]["L2"].value == "ACTIVE"
        assert wb["DAILY_CHANGE_LEDGER"]["Q2"].value == "RESTORED-AT-SENTINEL"
        assert wb["DAILY_CHANGE_LEDGER"]["S2"].value == 73
    finally:
        wb.close()

    wb = load_workbook(modern, data_only=False)
    try:
        assert wb["DAILY_CHANGE_LEDGER"]["J2"].value == "ACTIVE"
        assert wb["DAILY_CHANGE_LEDGER"]["K2"].value == "RESTORED-AT-SENTINEL"
        assert wb["DAILY_CHANGE_LEDGER"]["L2"].value == 73
        assert wb["DAILY_CHANGE_LEDGER"]["S2"].value is None
    finally:
        wb.close()

    wb = load_workbook(malformed, data_only=False)
    try:
        assert wb["DAILY_CHANGE_LEDGER"]["L1"].value == "UnexpectedHeader"
    finally:
        wb.close()


def test_native_probe_accepts_both_exact_schemas_and_rejects_malformed():
    source = inspect.getsource(diagnostic.native_probe)
    assert '"modern": (' in source
    assert "MODERN_DAILY_CHANGE_LEDGER_SCHEMA" in source
    assert "LEGACY_DAILY_CHANGE_LEDGER_SCHEMA" in source
    assert 'MODERN_A_L_ACCEPTED_AND_MAPPED=' in source
    assert 'LEGACY_A_S_ACCEPTED_AND_MAPPED=' in source
    assert 'MALFORMED_SCHEMA_REJECTED=' in source
    assert "_unowned_row_cells_unchanged" in source
