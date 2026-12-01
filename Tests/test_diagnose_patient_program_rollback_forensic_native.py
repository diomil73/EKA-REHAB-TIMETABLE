from pathlib import Path

from tools import diagnose_patient_program_rollback_forensic_native as forensic


def test_rollback_forensic_runs_only_one_forced_rollback_case():
    source = Path(forensic.__file__).read_text(encoding="utf-8")
    assert "_new_macro_enabled_fixture(" in source
    assert "rollback=True" in source
    assert "_response(multi_group=False)" in source
    assert "_invoke_with_captured_vba_error(app, workbook, response)" in source
    assert "ROLLBACK_ONLY_INVOKED" in source
    assert "ROLLBACK_ONLY_CASES_EXECUTED=1" in source
    assert "diagnose_synthetic_grouped_transaction(" not in source


def test_rollback_forensic_captures_raw_com_properties_for_target_cells():
    source = Path(forensic.__file__).read_text(encoding="utf-8")
    for prop in ("Value", "Value2", "Text", "Formula", "NumberFormat"):
        assert f'"{prop}"' in source
    assert '"PATIENT_PLANNER"' in source
    assert '"PROGRAM_WEEKLY_SLOTS"' in source
    assert '"MASTER_SCHEDULE"' in source
    assert '("B2", "C2", "D2")' in source
    assert '("D2", "L2")' in source
    assert '"EnableEvents"' in source
    assert '"Saved"' in source


def test_rollback_forensic_preserves_the_in_memory_failure_state_as_synthetic_xlsm():
    source = Path(forensic.__file__).read_text(encoding="utf-8")
    assert "workbook.Save()" in source
    assert "workbook.Close(SaveChanges=False)" in source
    assert "DIOMIL_SYNTH_ROLLBACK_FORENSIC.xlsm" in source
    assert "DIOMIL_SYNTH_ROLLBACK_FORENSIC.json" in source
    assert "workbook_path" in source
    assert "forensic_capture" in source


def test_rollback_forensic_refuses_existing_output_and_never_accepts_a_source_workbook():
    source = Path(forensic.__file__).read_text(encoding="utf-8")
    assert "if output_dir.exists()" in source
    assert "Forensic output directory already exists; no overwrite" in source
    assert '"--output-dir"' in source
    assert '"--source"' not in source
    assert "_build_synthetic_xlsx(source)" in source


def test_rollback_forensic_records_exact_com_stage_and_partial_report_on_failure():
    source = Path(forensic.__file__).read_text(encoding="utf-8")
    for stage in (
        "build synthetic XLSX",
        "create Excel fixture, install rollback renderer and transaction module",
        "configure Excel automation and install error-capture wrapper",
        "invoke one rollback-only VBA transaction",
        "read forensic worksheet references",
        "capture raw COM cell properties",
        "save synthetic in-memory forensic workbook",
    ):
        assert stage in source
    assert '"stage_history"' in source
    assert '"exception_type"' in source
    assert '"exception_args_repr"' in source
    assert '"exception_traceback"' in source
    assert "report_path.write_text(" in source
    assert "workbook_exists_at_failure" in source
    assert '"rollback_trace_at_exception"' in source
    assert '"cells_at_exception"' in source
    assert '"exception_workbook_save"' in source
    assert "Capture the disposable workbook's in-memory trace BEFORE finally closes" in source


def test_rollback_forensic_instruments_only_disposable_transaction_copy():
    source = Path(forensic.__file__).read_text(encoding="utf-8")
    assert "def _install_rollback_trace_channel(workbook)" in source
    assert "actual_lines = source.splitlines()" in source
    assert 'source = source.replace("\\r\\n", "\\n").replace("\\r", "\\n")' in source
    assert "expected_lines = PATIENT_PROGRAM_TRANSACTION_MODULE_CODE.splitlines()" in source
    assert "while actual_lines and not actual_lines[-1].strip()" in source
    assert "while expected_lines and not expected_lines[-1].strip()" in source
    assert "line-ending normalization" in source
    assert "source != PATIENT_PROGRAM_TRANSACTION_MODULE_CODE" not in source
    assert 'trace.Name = "ROLLBACK_TRACE"' in source
    assert "module.DeleteLines(1, int(module.CountOfLines))" in source
    assert "module.AddFromString(source)" in source
    assert "rollback_trace" in source
    for marker in (
        "HANDLER_ENTERED",
        "PLANNER_RESTORE_ATTEMPTED",
        "WEEKLY_RESTORE_ATTEMPTED",
        "MASTER_RESTORE_ATTEMPTED",
        "PLANNER_VERIFY_ATTEMPTED",
        "WEEKLY_VERIFY_ATTEMPTED",
        "MASTER_VERIFY_ATTEMPTED",
        "HANDLER_COMPLETED",
    ):
        assert marker in source
    assert "diagnose_patient_program_transaction_vba.py" not in source
