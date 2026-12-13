from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
MASTER = ROOT / "Python" / "tools" / "diagnose_master_projection_schema_ownership_native.py"
THERAPIST = ROOT / "Python" / "tools" / "diagnose_therapist_daily_ledger_controls_native.py"


def _source(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def test_master_native_ownership_fixture_is_synthetic_and_covers_both_schemas():
    source = _source(MASTER)
    assert 'f"FICTIONAL_MASTER_{suffix}_SOURCE.xlsx"' in source
    assert 'f"FICTIONAL_MASTER_{suffix}_NATIVE.xlsx"' in source
    assert "foreign_n2_preserved" in source
    assert "foreign_p2_formula_preserved" in source
    assert "foreign_n20_preserved" in source
    assert "foreign_p20_preserved" in source
    assert "foreign_n20_fill_preserved" in source
    assert "EXISTING_WORKBOOKS_OPENED=NO" in source
    assert "MACROS_ENABLED=NO" in source
    assert "RESTORE_OR_APPLY_INVOKED=NO" in source


def test_therapist_native_fixture_checks_empty_noop_and_owned_control_refresh():
    source = _source(THERAPIST)
    assert "FICTIONAL_THERAPIST_DAILY_LEDGER.xlsm" in source
    assert "empty_ledger" in source
    assert "shapes_unchanged" in source
    assert "foreign_wrong_action_button_preserved" in source
    assert "foreign_external_button_preserved" in source
    assert "foreign_non_numeric_checkbox_preserved" in source
    assert "foreign_non_control_shape_preserved" in source
    assert "program_cells_unchanged" in source
    assert "old_panel_cleared_and_rebuilt" in source
    assert "after_save_close_reopen" in source
    assert "DailyChangeLedgerSchemaVersion" in source
    assert 'schema_marker != "MODERN_A_L"' in source
    assert "LEDGER_SCHEMA_MARKER=" in source
    assert "EXISTING_WORKBOOKS_OPENED=NO" in source
    assert "RESTORE_OR_APPLY_INVOKED=NO" in source


def test_therapist_native_fixture_installs_transformed_modern_restore_module():
    source = _source(THERAPIST)
    assert "from rehab_excel.daily_change_ledger_in_place_vba import" in source
    assert "build_in_session_modern_ledger_vba(VBA_CODE)" in source
    assert "component.CodeModule.AddFromString(EFFECTIVE_VBA_CODE)" in source
    assert "_compare_vba_source(EFFECTIVE_VBA_CODE, actual)" in source
    assert "AutomationSecurity = 1" in source
    assert "win32com.client.DispatchEx" in source


def test_both_native_diagnostics_refuse_non_windows_execution():
    assert 'if sys.platform != "win32":' in _source(MASTER)
    assert 'if sys.platform != "win32":' in _source(THERAPIST)
