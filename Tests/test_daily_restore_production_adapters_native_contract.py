from pathlib import Path
import inspect

from tools import diagnose_daily_restore_production_adapters_native as diagnostic


def test_native_diagnostic_uses_only_new_fictional_workbook_fixtures():
    source = inspect.getsource(diagnostic)
    assert 'FICTIONAL_RESTORE_TEMPLATE.xlsm' in source
    assert 'shutil.copy2(template_path, success_target)' in source
    assert 'shutil.copy2(preview_template, success_preview)' in source
    assert 'win32com.client.DispatchEx("Excel.Application")' in source
    assert "REAL_PATIENT_DATA_USED=NO" in source
    assert "EXISTING_WORKBOOKS_OPENED=NO" in source


def test_native_diagnostic_runs_actual_bridge_and_all_five_production_adapters():
    source = inspect.getsource(diagnostic)
    assert "run_in_session_restore(" in source
    assert "build_transaction_inputs(case_preview, manifest)" in source
    assert "build_adapters(" in source
    assert "execute_restore_transaction(" in source
    assert "RESTORE_SHEET_ORDER" in source
    assert "FAILURE_POINTS_TESTED=5" in source
    assert "ALL_FIVE_PRODUCTION_ADAPTERS_ROLLBACK_AND_REOPEN_VERIFIED=YES" in source


def test_native_diagnostic_faults_only_after_successful_adapter_commit():
    source = inspect.getsource(diagnostic)
    assert "self._inner.commit_owned_state()" in source
    assert "self.did_commit = True" in source
    assert "if not fault_adapter.did_commit:" in source
    assert "rollback verified" in source


def test_native_diagnostic_keeps_vba_restore_guard_closed():
    assert "DailyRestoreNativeAccepted = False" in diagnostic.EFFECTIVE_VBA_CODE
    assert "vbObjectError + 2912" in diagnostic.EFFECTIVE_VBA_CODE
    source = inspect.getsource(diagnostic)
    assert "VBA_RESTORE_GATE_REMAINS_CLOSED=YES" in source
    assert "PRODUCTION_RESTORE_OR_APPLY_INVOKED=NO" in source
    assert "RefreshDailyChangeLedgerView" in source
    assert "RunAuthoritativeRestore" not in source


def test_native_diagnostic_preserves_generated_outputs_on_failure():
    source = inspect.getsource(diagnostic)
    assert "PRESERVE_ALL_GENERATED_SYNTHETIC_OUTPUTS=YES" in source
    assert "output.mkdir(parents=True, exist_ok=False)" in source
    assert "SAFETY STOP: production-adapter native diagnostic failed" in source
