from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "Python" / "tools" / "diagnose_daily_restore_transaction_native.py"


def test_native_probe_is_synthetic_and_uses_the_transaction_coordinator():
    source = SOURCE.read_text(encoding="utf-8")
    assert "execute_restore_transaction(adapters)" in source
    assert "FICTIONAL_RESTORE_ROLLBACK_FAIL_" in source
    assert "for failed_sheet in RESTORE_SHEET_ORDER" in source
    assert "workbook.Save()" in source
    assert "workbook.Close(SaveChanges=False)" in source
    assert 'excel.Workbooks.Open(str(target), UpdateLinks=0, ReadOnly=True)' in source


def test_native_probe_injects_failure_after_each_sheet_write_and_checks_foreign_cells():
    source = SOURCE.read_text(encoding="utf-8")
    assert "fail_after_write=(name == failed_sheet)" in source
    assert "injected failure after partial-stage write" in source
    assert "FOREIGN_SENTINEL::" in source
    assert 'Range("H20").Formula' in source
    assert "rollback verified" in source
    assert "UNVERIFIED" in source


def test_native_probe_never_opens_existing_workbooks_or_enables_macros():
    source = SOURCE.read_text(encoding="utf-8")
    assert "excel.AutomationSecurity = 3" in source
    assert '"existing_workbooks_opened": False' in source
    assert '"macros_enabled": False' in source
    assert '"production_restore_invoked": False' in source
    assert 'if sys.platform != "win32":' in source
