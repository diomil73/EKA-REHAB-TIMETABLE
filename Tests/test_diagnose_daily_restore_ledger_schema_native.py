from pathlib import Path
import inspect

from Python.tools import diagnose_daily_restore_ledger_schema_native as diagnostic


def test_native_ledger_schema_probe_uses_exact_production_headers_and_preflight():
    from tools.restore_daily_replacement_facts import LEGACY_DAILY_CHANGE_LEDGER_HEADERS

    assert diagnostic.LEGACY_DAILY_CHANGE_LEDGER_HEADERS == LEGACY_DAILY_CHANGE_LEDGER_HEADERS
    assert diagnostic.MODERN_HEADERS[9:12] == ("Status", "RestoredAt", "DisplayRow")
    source = inspect.getsource(diagnostic.native_probe)
    assert "backend._validate_ledger_schema(workbook)" in source
    assert "workbook.Save()" in source
    assert "ReadOnly=True" in source
    assert "AutomationSecurity = 3" in source
    assert "Restore or Apply" in diagnostic.__doc__


def test_native_ledger_schema_probe_creates_all_three_fictional_cases(tmp_path):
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
            assert wb["DAILY_CHANGE_LEDGER"]["S2"].value == 73
        finally:
            wb.close()

    wb = load_workbook(malformed, data_only=False)
    try:
        assert wb["DAILY_CHANGE_LEDGER"]["L1"].value == "DisplayRow"
    finally:
        wb.close()

def test_native_probe_requires_modern_twelve_column_schema_to_be_rejected():
    source = inspect.getsource(diagnostic.native_probe)
    assert '"modern": (output_dir / "FICTIONAL_LEDGER_MODERN_AL.xlsx", MODERN_HEADERS, True)' in source
    assert 'MODERN_A_L_REJECTED=' in source
