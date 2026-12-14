from pathlib import Path
import inspect

from tools import diagnose_daily_restore_production_adapters_native as diagnostic
from rehab_excel.daily_restore_sheet_adapters import TherapistDailyRestoreAdapter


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


def test_native_fixture_exercises_replacement_change_type_and_reopened_panel_contract():
    source = inspect.getsource(diagnostic)
    assert '"replacement"' in source.split("LEDGER_ROW_IMMUTABLE =", 1)[1].split(")", 1)[0]
    assert "application=excel" in source
    assert "Reopened DAILY_REPLACEMENT_FACTS immutable A:I fields mismatch" in source
    assert "Reopened DAILY_CHANGE_LEDGER immutable A:I fields mismatch" in source
    assert "renderer-owned derived state" in source
    assert "DisplayRow does not point to its patient panel row" in source
    assert "Reopened THERAPIST_DAILY ledger panel anchor/content mismatch" in source
    assert "ForeignActionMustSurvive" in source
    assert "RestoreDailyChangeRow" in source
    assert "Reopened DAILY_STATISTICS report key sequence mismatch" in source


def test_native_fixture_instruments_renderer_only_after_verified_adapter_preflight():
    source = inspect.getsource(diagnostic)
    template = inspect.getsource(diagnostic._create_template)
    helper = inspect.getsource(diagnostic._preflight_and_instrument_adapter_renderer)
    assert "_instrument_synthetic_renderer(" not in template
    assert "therapist.target_workbook" in helper
    assert "therapist.source_workbook" not in helper
    assert helper.index("adapter.preflight()") < helper.index(
        "_instrument_synthetic_renderer(therapist.target_workbook)"
    )
    assert "adapter.preflight = lambda: None" in helper
    assert "original_bridge_executor = in_session_bridge.execute_restore_transaction" in source
    assert "in_session_bridge.execute_restore_transaction = instrument_after_bridge_preflight" in source
    assert "for name, preflight in original_preflights.items()" in source

def test_native_fixture_reports_exact_therapist_controls_on_preflight_failure():
    source = inspect.getsource(diagnostic._preflight_and_instrument_adapter_renderer)
    assert "THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC=" in source
    assert '"expected_owned_names"' in source
    assert '"actual_owned_names"' in source
    assert '"ledger_rows"' in source
    assert '"form_control_type"' in source
    assert "adapter._is_owned_shape(item)" in source


def test_native_fixture_instruments_renderer_failures_without_modal_dialogs():
    source = inspect.getsource(diagnostic._instrument_synthetic_renderer)
    for stage in (
        "resolve worksheets",
        "read ledger extent",
        "delete owned controls",
        "clear previous panel",
        "find last therapist schedule cell",
        "write panel heading and headers",
        "write ledger rows and row controls",
        "create bulk Restore Selected control",
        "create bulk Restore All control",
        "set panel column widths",
    ):
        assert stage in source
    assert "DIOMIL_RENDER_STAGE=" in source
    assert "ORIGINAL_VBA_ERROR=" in source
    assert "Err.Raise vbObjectError + 2999" in source
    assert source.count("MsgBox") == 1  # only the original handler text being replaced


def test_native_fixture_creates_local_planner_before_master_formula_templates():
    source = inspect.getsource(diagnostic._add_master_and_planner)
    assert source.index('planner.Name = "PATIENT_PLANNER"') < source.index(
        "Win32ComMasterProjectionBackend._canonical_formula_templates(11)"
    )


def test_native_diagnostic_normalizes_excel_qualified_actions_and_rejects_stale_controls():
    source = inspect.getsource(diagnostic)
    assert "def _macro_action_name(value: Any) -> str:" in source
    assert 'action.rsplit("!", 1)[-1]' in source
    assert "Renderer left an unnamed default Form Control behind" in source
    assert "Restored ledger row still exposes an active Restore button" in source
    assert "Restored ledger row still exposes an active selection checkbox" in source
    assert "_macro_action_name(daily.Shapes.Item(shape_name).OnAction)" in source
    assert "_macro_action_name(row_button.OnAction)" in source


def test_native_fixture_normalizes_vbide_line_endings_before_anchor_matching():
    mixed = "first\r\nsecond\rthird\n"
    normalized = diagnostic._normalize_vba_code_module_text(mixed)
    assert normalized == "first\nsecond\nthird\n"
    assert diagnostic._restore_vba_code_module_line_endings(normalized) == (
        "first\r\nsecond\r\nthird\r\n"
    )
    source = inspect.getsource(diagnostic._instrument_synthetic_renderer)
    assert "_normalize_vba_code_module_text(" in source
    assert "_restore_vba_code_module_line_endings(instrumented)" in source


def test_native_renderer_anchor_matcher_tolerates_vbide_case_and_whitespace_variants():
    old = (
        "    lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row\n"
    )
    actual = (
        "\tlastLedgerRow\t=\twsLedger.Cells(wsLedger.Rows.count, 1).End(xlUp).row   \r\n"
    )
    normalized = diagnostic._normalize_vba_code_module_text(actual)
    updated = diagnostic._replace_vba_instrumentation_anchor(
        normalized,
        old,
        "    renderStage = \"read ledger extent\"\n"
        "    lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row\n",
    )
    assert updated.startswith("    renderStage = \"read ledger extent\"\n")
    assert "lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row\n" in updated
    assert "\tlastLedgerRow" not in updated


def test_native_diagnostic_reports_exact_excel_com_failure_stage_and_details():
    source = inspect.getsource(diagnostic.diagnose)
    assert "NATIVE_FAILURE_STAGE=" in source
    assert "NATIVE_FAILURE_EXCEPTION_REPR=" in source
    assert "NATIVE_FAILURE_EXCEPTION_ARGS=" in source
    assert "NATIVE_FAILURE_COM_EXCEPINFO=" in source
    assert "NATIVE_STAGE=" in source


def test_success_path_native_stage_does_not_reference_rollback_loop_variable():
    source = inspect.getsource(diagnostic.diagnose)
    assert 'native_stage = "preflight_success_adapters"' in source
    assert "nonlocal native_stage" in source
    wrapper_start = source.index("def instrument_after_bridge_preflight")
    wrapper_end = source.index('native_stage = "execute_five_adapter_success_transaction"', wrapper_start)
    success_wrapper = source[wrapper_start:wrapper_end]
    assert "failure_sheet" not in success_wrapper
    assert "for failure_sheet in RESTORE_SHEET_ORDER:" in source
    assert 'native_stage = f"open_rollback_pair_{failure_sheet}"' in source


def test_native_preflight_reports_exact_adapter_and_com_exception():
    source = inspect.getsource(diagnostic._preflight_and_instrument_adapter_renderer)
    assert "NATIVE_PREFLIGHT_ADAPTER=" in source
    assert "NATIVE_PREFLIGHT_FAILURE_ADAPTER=" in source
    assert "NATIVE_PREFLIGHT_FAILURE_REPR=" in source
    assert "NATIVE_PREFLIGHT_FAILURE_EXCEPINFO=" in source


def test_daily_statistics_native_preflight_exposes_operation_stage():
    adapters = inspect.getsource(diagnostic.DailyStatisticsRestoreAdapter)
    assert 'self._preflight_stage = "not_started"' in adapters
    assert 'for label, sheet in (("preview", self.source), ("target", self.target)):' in adapters
    for stage in (
        "resolve_preview_worksheet",
        "resolve_target_worksheet",
        "check_target_protection",
        "preview_find_report_extent",
        "target_find_report_extent",
        "preview_reject_other_merges",
        "target_reject_other_merges",
        "target_shape_signature",
        "target_listobjects_count",
    ):
        assert stage in adapters
    diagnostic_source = inspect.getsource(diagnostic._preflight_and_instrument_adapter_renderer)
    assert "NATIVE_PREFLIGHT_FAILURE_OPERATION=" in diagnostic_source


def test_daily_statistics_merged_title_reports_exact_com_operation():
    source = inspect.getsource(diagnostic.DailyStatisticsRestoreAdapter)
    assert "def _merged_title_is_exact(sheet, stage_callback=None, label: str = \"preview\")" in source
    assert 'merge_area = sheet.Range("A1").MergeArea' in source
    assert "merge_area = title.MergeArea" not in source
    for stage in (
        "title_resolve_range",
        "title_read_merge_cells",
        "title_resolve_merge_area",
        "title_read_merge_address",
    ):
        assert stage in source


def test_reopened_facts_immutable_mismatch_reports_exact_cells_and_types():
    source = inspect.getsource(diagnostic._assert_state)
    assert "actual_facts_immutable" in source
    assert '"column": column' in source
    assert '"expected_type": type(expected).__name__' in source
    assert '"actual_type": type(actual).__name__' in source
    assert '"number_format": str(cell.NumberFormat)' in source


def test_synthetic_facts_fixture_uses_excel_native_date_and_time_serials():
    source = inspect.getsource(diagnostic)
    assert "RESTORE_DATE_EXCEL_SERIAL = 46369.0" in source
    assert "RESTORE_TIME_EXCEL_SERIAL = 0.375" in source
    assert "sheet.Cells(2, 6).NumberFormat = \"η/μ/εεεε\"" in source
    assert "sheet.Cells(2, 7).NumberFormat = \"ω:λλ\"" in source
    assert "RESTORE_DATE_EXCEL_SERIAL," in source
    assert "RESTORE_TIME_EXCEL_SERIAL," in source


def test_reopened_facts_preserves_excel_date_and_time_number_formats():
    source = inspect.getsource(diagnostic._assert_state)
    assert 'facts.Cells(2, 6).NumberFormat) != "η/μ/εεεε"' in source
    assert 'facts.Cells(2, 7).NumberFormat) != "ω:λλ"' in source
    assert '"display_text": str(cell.Text)' in source


def test_reopened_ledger_immutable_mismatch_reports_exact_cells_and_excel_values():
    source = inspect.getsource(diagnostic._assert_state)
    assert "actual_ledger_immutable" in source
    assert '"header": str(ledger.Cells(1, column).Value2 or "")' in source
    assert '"expected_type": type(expected).__name__' in source
    assert '"actual_type": type(actual).__name__' in source
    assert '"number_format": str(cell.NumberFormat)' in source
    assert '"display_text": str(cell.Text)' in source
    assert '"formula": str(cell.Formula)' in source


def test_synthetic_ledger_date_uses_excel_serial_and_preserves_display():
    source = inspect.getsource(diagnostic)
    assert "LEDGER_ROW_IMMUTABLE = (" in source
    assert "RESTORE_DATE_EXCEL_SERIAL," in source
    assert 'ledger.Cells(2, 2).NumberFormat = "η/μ/εεεε"' in source
    assert "ledger.Columns(2).ColumnWidth = 14.0" in source
    assert 'ledger.Cells(2, 2).NumberFormat) != "η/μ/εεεε"' in source


def test_reopened_ledger_display_row_is_verified_as_renderer_owned_panel_pointer():
    source = inspect.getsource(diagnostic._assert_state)
    assert "display_row_value = ledger.Cells(2, 12).Value2" in source
    assert "display_row = int(display_row_value)" in source
    assert "panel_start_row = display_row - 2" in source
    assert 'daily.Cells(display_row, 2).Value2 or "") != "FICTIONAL PATIENT"' in source
    assert "daily.Cells(panel_start_row, 1).Value2" in source
    assert "daily.Cells(display_row, column).Value2" in source
    assert "daily.Cells(display_row, 7).Value2" in source
    assert "ledger.Cells(2, 12).Value2) != 17" not in source


def test_reopened_panel_uses_production_localized_temporary_replacement_reason():
    source = inspect.getsource(diagnostic._assert_state)
    fixture = inspect.getsource(diagnostic)
    assert '"temporary replacement"' in fixture.split("LEDGER_ROW_IMMUTABLE =", 1)[1].split(")", 1)[0]
    assert '"Απουσία θεραπευτή"' in source
    assert '"synthetic replacement reason"' not in source
    assert 'Case "", "temporary replacement", "daily_input therapist absence", "daily input therapist absence"' in diagnostic.EFFECTIVE_VBA_CODE
    assert 'GreekLedgerReason = "Απουσία θεραπευτή"' in diagnostic.EFFECTIVE_VBA_CODE


def test_reopened_daily_statistics_accepts_excel_numeric_int_float_equivalence():
    source = inspect.getsource(diagnostic._assert_state)
    matcher = diagnostic._matches_excel_numeric_value
    assert matcher(2.0, 2) is True
    assert matcher(2, 2.0) is True
    assert matcher(2.5, 2) is False
    assert matcher("2", 2) is False
    assert matcher(True, 1) is False
    assert "actual_statistics = tuple(" in source
    assert "_matches_excel_numeric_value(actual, expected_statistic)" in source
    assert '"actual_type": type(actual).__name__' in source
    assert '"number_format": str(cell.NumberFormat)' in source
    assert '"display_text": str(cell.Text)' in source
    assert "str(statistics.Cells(row, 3).Value2)" not in source
    assert "C4:C13 numeric values mismatch" in source


def test_reopened_bulk_restore_controls_follow_renderer_display_row():
    source = inspect.getsource(diagnostic._assert_state)
    adapter_source = inspect.getsource(TherapistDailyRestoreAdapter)
    assert "expected_bulk_control_row = display_row + 2" in source
    assert "actual_bulk_control_row != expected_bulk_control_row" in source
    assert '"display_row": display_row' in source
    assert '"address": str(daily.Shapes.Item(shape_name).TopLeftCell.Address)' in source
    assert "TopLeftCell.Row) != 19" not in source
    assert "bulk_row = max(display_rows) + 2" in adapter_source


def test_native_rollback_preflight_reenables_macros_after_readonly_success_reopen():
    source = inspect.getsource(diagnostic.diagnose)
    readonly_reopen = source.index('excel.AutomationSecurity = 3  # Read-only verification does not need macros.')
    rollback_security = source.index(
        'excel.AutomationSecurity = 1',
        readonly_reopen,
    )
    rollback_loop = source.index(
        '# Fault injection after each real adapter commit.',
        readonly_reopen,
    )
    assert readonly_reopen < rollback_security < rollback_loop
    assert source.index('target, preview = _open_pair(excel, case_target, case_preview)', rollback_loop) > rollback_security


def test_reopened_row_restore_and_checkbox_positions_follow_ledger_display_row():
    source = inspect.getsource(diagnostic._assert_state)
    assert 'actual_restore_row = int(row_button.TopLeftCell.Row)' in source
    assert 'actual_restore_row != display_row' in source
    assert 'actual_checkbox_row = int(checkbox.TopLeftCell.Row)' in source
    assert 'actual_checkbox_row != display_row' in source
    assert '"expected_row": display_row' in source
    assert '"actual_row": actual_restore_row' in source
    assert '"actual_row": actual_checkbox_row' in source
    assert "int(row_button.TopLeftCell.Row) != 17" not in source
    assert 'int(daily.Shapes.Item("ekaLedger_Select_2").TopLeftCell.Row) != 17' not in source
