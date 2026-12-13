from pathlib import Path
import inspect

import pytest

from Python.tools.build_daily_restore_bridge_preview import (
    DailyRestoreBridgePreviewError,
    _authoritative_ledger_rows,
    _build_parser,
    _sync_ledger_from_authoritative_facts,
    build_daily_restore_bridge_preview,
)


def test_bridge_preview_cli_requires_source_and_output():
    parser = _build_parser()
    args = parser.parse_args(["--source", "input.xlsm", "--output", "output.xlsm"])
    assert args.source == Path("input.xlsm")
    assert args.output == Path("output.xlsm")
    assert args.overwrite is False


def test_bridge_preview_refuses_missing_source(tmp_path):
    with pytest.raises(DailyRestoreBridgePreviewError, match="Source workbook not found"):
        build_daily_restore_bridge_preview(
            tmp_path / "missing.xlsm",
            tmp_path / "preview.xlsm",
        )


def test_bridge_preview_refuses_source_equals_output(tmp_path):
    source = tmp_path / "same.xlsm"
    source.write_bytes(b"not-an-xlsm")
    with pytest.raises(DailyRestoreBridgePreviewError, match="Output must be different"):
        build_daily_restore_bridge_preview(source, source)


def test_bridge_preview_uses_authoritative_facts_not_stale_ledger_count():
    source = inspect.getsource(_authoritative_ledger_rows)
    assert "read_daily_replacement_fact_rows(" in source
    assert "include_restored=True" in source
    assert "fact.status == ACTIVE_STATUS" in source
    assert "read_patient_registry(path)" in source
    assert "read_unified_base_schedule(path)" in source
    assert "materialize_sessions_for_date(base_entries, target_date)" in source


def test_ledger_sync_projects_modern_a_l_fact_fields_and_preserves_audit_by_id():
    source = inspect.getsource(_sync_ledger_from_authoritative_facts)
    assert "actual_headers != LEDGER_HEADERS" in source
    assert "last_header_column != len(LEDGER_HEADERS)" in source
    assert "preserved[replacement_id]" in source
    assert "ledger.Cells(row_index, 3).Value" in source
    assert "ledger.Cells(row_index, 9).Value" in source
    assert "ledger.Cells(row_index, 11).Value" in source
    assert "ledger.Range(ledger.Cells(2, 1), ledger.Cells(last_row, 12)).ClearContents()" in source
    assert 'row[2] = old[0]' in source
    assert 'row[8] = old[1]' in source
    assert 'row[10] = old[2]' in source
    assert "row[11] = None" in source
    assert 'row[9] == ACTIVE_STATUS' in source
    assert '"replacement"' in source
    assert "no supported Restore ledger action" in source
    assert "ledger.Cells(row_index, column).Value = value" in source


def test_bridge_preview_contract_syncs_ledger_and_installs_modern_in_session_vba():
    source = inspect.getsource(build_daily_restore_bridge_preview)
    assert "shutil.copy2(source, output)" in source
    assert "_authoritative_ledger_rows(output)" in source
    assert "_sync_ledger_from_authoritative_facts(workbook, fact_rows)" in source
    assert "effective_vba = build_in_session_modern_ledger_vba(VBA_CODE)" in source
    assert "_remove_component_if_present(vbproject, MODULE_NAME)" in source
    assert "module.CodeModule.AddFromString(effective_vba)" in source
    assert "RefreshDailyChangeLedgerView" in source
    assert "Source workbook changed during preview build" in source
    assert "output.unlink(missing_ok=True)" in source
