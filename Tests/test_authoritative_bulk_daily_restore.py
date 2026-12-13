from __future__ import annotations

import inspect
from pathlib import Path
from types import SimpleNamespace

import pytest

from tools.restore_daily_replacement_facts import (
    AuthoritativeDailyRestoreError,
    STATUS_RESTORED,
    _RestoreOutputBackend,
    _requested_restore_ids,
    restore_replacements_and_recompute,
)


def test_bulk_restore_validates_set_before_single_recompute_without_stage_excel_mutation():
    source = inspect.getsource(restore_replacements_and_recompute)

    facts_pos = source.index("fact_rows = read_daily_replacement_fact_rows(")
    validate_pos = source.index("validate_batch_restore_request(fact_rows, wanted_ids)")
    derive_pos = source.index("_active_replacements_after_restore(")
    state_pos = source.index("build_daily_session_states(")

    assert facts_pos < validate_pos < derive_pos < state_pos
    assert "restore_daily_replacement_facts(stage, wanted_ids)" not in source
    assert "read_daily_replacement_facts(" not in source
    assert source.count("build_daily_session_states(") == 1


def test_bulk_restore_requires_application_contract_before_and_after_write():
    source = inspect.getsource(restore_replacements_and_recompute)

    input_contract_pos = source.index("assert_application_contract(source)")
    apply_pos = source.index("apply_write_plan_to_copy(")
    output_contract_pos = source.index("assert_application_contract(output)")

    assert input_contract_pos < apply_pos < output_contract_pos
    assert source.count("assert_application_contract(") == 2


def test_bulk_restore_pipeline_uses_single_output_backend_for_master_plan_stats_facts_and_ledger():
    source = inspect.getsource(restore_replacements_and_recompute)

    projection_pos = source.index("master_projection = build_master_projection(stage, patients=patients)")
    backend_pos = source.index("restore_backend = _RestoreOutputBackend(")
    apply_pos = source.index("apply_write_plan_to_copy(")

    assert projection_pos < backend_pos < apply_pos
    assert "backend=restore_backend" in source
    assert "refresh_master_projection_in_place(stage)" not in source
    assert "write_daily_statistics(output, target_date, statistics)" not in source
    assert "_finalize_restore_output_once(" not in source
    assert "_mark_ledger_restored(output, replacement_id)" not in source
    assert "replacement_ids=tuple(restored_ids)" in source
    assert "master_projection=master_projection" in source


def test_bulk_restore_reuses_loaded_patients_and_master_projection():
    source = inspect.getsource(restore_replacements_and_recompute)

    assert "base_entries = read_unified_base_schedule(stage, patients=patients)" in source
    assert "master_projection_rows=master_projection" in source
    assert source.count("master_projection = build_master_projection(stage, patients=patients)") == 1


def test_restore_output_backend_uses_one_excel_session_and_one_save():
    source = inspect.getsource(_RestoreOutputBackend.apply)

    assert source.count('DispatchEx("Excel.Application")') == 1
    assert "self._apply_master_projection(workbook)" in source
    assert "for patch in patches:" in source
    assert "self._write_statistics(workbook)" in source
    assert "self._mark_replacement_fact_rows(workbook)" in source
    assert "self._mark_ledger_rows(workbook)" in source
    assert "RefreshDailyChangeLedgerView" in source
    assert source.count("workbook.Save()") == 1


def test_restore_output_backend_marks_authoritative_fact_rows_in_same_session():
    source = inspect.getsource(_RestoreOutputBackend._mark_replacement_fact_rows)

    assert "REPLACEMENT_FACTS_SHEET" in source
    assert "REPLACEMENT_FACT_HEADERS" in source
    assert "facts.Cells(row, 10).Value = STATUS_RESTORED" in source
    assert "facts.Visible = 2" in source
    assert "Missing replacement fact id(s)" in source


def test_restore_output_backend_rebuilds_master_with_batched_com_writes():
    source = inspect.getsource(_RestoreOutputBackend._apply_master_projection)

    assert "Win32ComMasterProjectionBackend(palette=self.palette)" in source
    assert 'workbook.Worksheets("MASTER_SCHEDULE")' in source
    assert "backend._template_formulas(ws)" in source
    assert 'clear_end_col = "M" if total_cols == 13 else "K"' in source
    assert 'ws.Range(f"A{template_row}:{clear_end_col}{clear_last}").ClearContents()' in source
    assert ").Formula = tuple(formula_matrix)" in source
    assert "item_by_row = {item.target_row: item" in source
    assert "ws.Cells(row, col).Formula" not in source
    assert 'ws.Range(f"A{row}:P{row}").ClearContents()' not in source
    assert "if item.responsible_doctor:" in source
    assert "backend._render_patient_identity" in source
    assert "backend._apply_infectious_style" in source


def test_restore_output_backend_keeps_stats_and_ledger_helpers_in_same_backend():
    stats_source = inspect.getsource(_RestoreOutputBackend._write_statistics)
    ledger_source = inspect.getsource(_RestoreOutputBackend._mark_ledger_rows)

    assert "build_daily_statistics_rows(self.target_date, self.statistics)" in stats_source
    assert "for replacement_id in self.replacement_ids:" in ledger_source
    assert "STATUS_RESTORED" in ledger_source


def test_requested_restore_ids_uses_all_active_rows(monkeypatch):
    rows = (
        SimpleNamespace(replacement_id="R1", is_active=True),
        SimpleNamespace(replacement_id="R2", is_active=True),
    )
    monkeypatch.setattr(
        "tools.restore_daily_replacement_facts.read_daily_replacement_fact_rows",
        lambda *args, **kwargs: rows,
    )

    assert _requested_restore_ids(
        Path("book.xlsm"),
        target_date=None,
        explicit_ids=(),
        restore_all=True,
    ) == ("R1", "R2")


def test_requested_restore_ids_rejects_empty_explicit_set():
    with pytest.raises(AuthoritativeDailyRestoreError, match="At least one"):
        _requested_restore_ids(
            Path("book.xlsm"),
            target_date=None,
            explicit_ids=(),
            restore_all=False,
        )


from tools.restore_daily_replacement_facts import (
    LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
    MODERN_DAILY_CHANGE_LEDGER_HEADERS,
    MODERN_DAILY_CHANGE_LEDGER_SCHEMA,
    LEGACY_DAILY_CHANGE_LEDGER_SCHEMA,
    classify_daily_change_ledger_headers,
    _validate_legacy_daily_change_ledger_headers,
)


def test_legacy_daily_change_ledger_schema_is_accepted():
    _validate_legacy_daily_change_ledger_headers(
        LEGACY_DAILY_CHANGE_LEDGER_HEADERS
    )


def test_modern_twelve_column_daily_change_ledger_schema_is_classified():
    assert classify_daily_change_ledger_headers(MODERN_DAILY_CHANGE_LEDGER_HEADERS) == (
        MODERN_DAILY_CHANGE_LEDGER_SCHEMA
    )
    assert classify_daily_change_ledger_headers(LEGACY_DAILY_CHANGE_LEDGER_HEADERS) == (
        LEGACY_DAILY_CHANGE_LEDGER_SCHEMA
    )
    with pytest.raises(AuthoritativeDailyRestoreError, match="expected legacy A:S"):
        _validate_legacy_daily_change_ledger_headers(MODERN_DAILY_CHANGE_LEDGER_HEADERS)


def test_unknown_or_mixed_daily_change_ledger_schema_is_rejected():
    mixed_headers = list(LEGACY_DAILY_CHANGE_LEDGER_HEADERS)
    mixed_headers[11] = "DisplayRow"
    with pytest.raises(AuthoritativeDailyRestoreError, match="schema mismatch"):
        _validate_legacy_daily_change_ledger_headers(mixed_headers)


def test_bulk_restore_validates_ledger_schema_before_first_business_write():
    source = inspect.getsource(_RestoreOutputBackend.apply)
    assert source.index("self._validate_ledger_schema(workbook)") < source.index(
        "self._apply_master_projection(workbook)"
    )
    validator = inspect.getsource(_RestoreOutputBackend._validate_ledger_schema)
    assert "classify_daily_change_ledger_headers(actual_headers)" in validator
    assert "self.ledger_schema = None" in validator
    mark_source = inspect.getsource(_RestoreOutputBackend._mark_ledger_rows)
    assert "self.ledger_schema.status_column" in mark_source
    assert "self.ledger_schema.restored_at_column" in mark_source


def test_restore_master_clear_is_bounded_to_detected_schema_and_preserves_columns_after_it():
    source = inspect.getsource(_RestoreOutputBackend._apply_master_projection)
    assert 'clear_end_col = "M" if total_cols == 13 else "K"' in source
    assert 'ws.Range(f"A{template_row}:{clear_end_col}{clear_last}").ClearContents()' in source
    assert 'ws.Range(f"A{template_row}:P{clear_last}").ClearContents()' not in source
    assert 'end_col = "M" if total_cols == 13 else "K"' in source


def test_bulk_restore_statistics_uses_shared_owned_bounded_clear_helper():
    source = inspect.getsource(_RestoreOutputBackend._write_statistics)
    assert "clear_existing_daily_statistics_report(stats_sheet)" in source
    assert "stats_sheet.Cells.Clear()" not in source


class _FakeLedgerCell:
    def __init__(self, ledger, row, col):
        self.ledger = ledger
        self.row = row
        self.col = col

    @property
    def Value(self):
        return self.ledger.values.get((self.row, self.col))

    @Value.setter
    def Value(self, value):
        self.ledger.values[(self.row, self.col)] = value
        self.ledger.writes.append((self.row, self.col, value))

    def End(self, _direction):
        return SimpleNamespace(Row=self.ledger.last_row)


class _FakeLedger:
    def __init__(self, values, last_row):
        self.values = dict(values)
        self.last_row = last_row
        self.writes = []
        self.Rows = SimpleNamespace(Count=100)

    def Cells(self, row, col):
        return _FakeLedgerCell(self, row, col)


class _FakeLedgerWorkbook:
    def __init__(self, ledger):
        self.ledger = ledger

    def Worksheets(self, _name):
        return self.ledger


def _restore_backend_for_ledger_test(
    replacement_ids=("R1",),
    ledger_schema=LEGACY_DAILY_CHANGE_LEDGER_SCHEMA,
):
    backend = object.__new__(_RestoreOutputBackend)
    backend.replacement_ids = replacement_ids
    backend.ledger_schema = ledger_schema
    return backend


def test_duplicate_ledger_change_id_is_rejected_before_any_ledger_write():
    ledger = _FakeLedger(
        {
            (2, 1): "R1",
            (3, 1): "R1",
            (2, 12): "ACTIVE",
            (3, 12): "ACTIVE",
        },
        last_row=3,
    )

    with pytest.raises(AuthoritativeDailyRestoreError, match="Duplicate ledger ChangeId"):
        _restore_backend_for_ledger_test()._mark_ledger_rows(
            _FakeLedgerWorkbook(ledger)
        )

    assert ledger.writes == []
    assert ledger.values[(2, 12)] == "ACTIVE"
    assert ledger.values[(3, 12)] == "ACTIVE"


def test_legacy_ledger_restore_updates_only_status_and_restored_at_columns():
    from datetime import datetime

    ledger = _FakeLedger(
        {
            (2, 1): "R1",
            (2, 12): "ACTIVE",
            (2, 17): None,
            (2, 19): 42,
        },
        last_row=2,
    )

    _restore_backend_for_ledger_test()._mark_ledger_rows(
        _FakeLedgerWorkbook(ledger)
    )

    assert [(row, col) for row, col, _value in ledger.writes] == [(2, 12), (2, 17)]
    assert ledger.values[(2, 12)] == STATUS_RESTORED
    assert isinstance(ledger.values[(2, 17)], datetime)
    assert ledger.values[(2, 19)] == 42


def test_modern_ledger_restore_updates_only_modern_owned_status_and_timestamp_columns():
    from datetime import datetime

    ledger = _FakeLedger(
        {
            (2, 1): "R1",
            (2, 10): "ACTIVE",
            (2, 11): None,
            (2, 12): 42,
        },
        last_row=2,
    )

    _restore_backend_for_ledger_test(
        ledger_schema=MODERN_DAILY_CHANGE_LEDGER_SCHEMA
    )._mark_ledger_rows(_FakeLedgerWorkbook(ledger))

    assert [(row, col) for row, col, _value in ledger.writes] == [(2, 10), (2, 11)]
    assert ledger.values[(2, 10)] == STATUS_RESTORED
    assert isinstance(ledger.values[(2, 11)], datetime)
    assert ledger.values[(2, 12)] == 42


def test_bulk_ledger_write_requires_prior_schema_preflight():
    backend = object.__new__(_RestoreOutputBackend)
    backend.replacement_ids = ("R1",)
    backend.ledger_schema = None
    ledger = _FakeLedger({(2, 1): "R1"}, last_row=2)

    with pytest.raises(AuthoritativeDailyRestoreError, match="not preflighted"):
        backend._mark_ledger_rows(_FakeLedgerWorkbook(ledger))

    assert ledger.writes == []



def test_master_template_formatting_copy_failure_is_not_silently_ignored():
    source = inspect.getsource(_RestoreOutputBackend._apply_master_projection)
    assert 'ws.Range(f"B{template_row}:C{template_row}").Copy()' in source
    assert 'ws.Range(f"B{template_row}:C{clear_last}").PasteSpecial(Paste=-4122)' in source
    assert 'ws.Range(f"A{template_row}:{end_col}{template_row}").Copy()' in source
    assert 'f"A{old_last + 1}:{end_col}{clear_last}"' in source
    assert "except Exception:\n                pass" not in source


class _MissingLedgerWorkbook:
    def Worksheets(self, _name):
        raise KeyError("worksheet not found")


def test_in_session_restore_requires_ledger_but_standalone_preview_keeps_optional_contract():
    required = object.__new__(_RestoreOutputBackend)
    required.require_ledger = True
    required.ledger_schema = None
    with pytest.raises(AuthoritativeDailyRestoreError, match="requires DAILY_CHANGE_LEDGER"):
        required._validate_ledger_schema(_MissingLedgerWorkbook())

    optional = object.__new__(_RestoreOutputBackend)
    optional.require_ledger = False
    optional.ledger_schema = None
    optional._validate_ledger_schema(_MissingLedgerWorkbook())
    assert optional.ledger_schema is None


def test_restore_cli_enables_required_ledger_only_for_vba_response_bridge():
    source = inspect.getsource(restore_replacements_and_recompute)
    assert "require_ledger: bool = False" in source
    assert "require_ledger=require_ledger" in source

    cli_source = inspect.getsource(__import__(
        "tools.restore_daily_replacement_facts",
        fromlist=["main"],
    ).main)
    assert "require_ledger=args.response is not None" in cli_source


class _FakeExcelMacroRunner:
    def __init__(self, result):
        self.result = result
        self.calls = []

    def Run(self, macro_name):
        self.calls.append(macro_name)
        if isinstance(self.result, Exception):
            raise self.result
        return self.result


class _NamedRestoreWorkbook:
    Name = "FICTIONAL_RESTORE.xlsm"


def test_in_session_restore_requires_matching_vba_renderer_schema():
    backend = object.__new__(_RestoreOutputBackend)
    backend.require_ledger = True
    backend.ledger_schema = MODERN_DAILY_CHANGE_LEDGER_SCHEMA
    excel = _FakeExcelMacroRunner("MODERN_A_L")
    backend._validate_ledger_renderer(excel, _NamedRestoreWorkbook())
    assert excel.calls == ["'FICTIONAL_RESTORE.xlsm'!DailyChangeLedgerSchemaVersion"]

    mismatched = _FakeExcelMacroRunner("LEGACY_A_S")
    with pytest.raises(AuthoritativeDailyRestoreError, match="renderer/schema mismatch"):
        backend._validate_ledger_renderer(mismatched, _NamedRestoreWorkbook())

    missing = _FakeExcelMacroRunner(RuntimeError("macro not available"))
    with pytest.raises(AuthoritativeDailyRestoreError, match="readable.*schema marker"):
        backend._validate_ledger_renderer(missing, _NamedRestoreWorkbook())


def test_ledger_renderer_schema_preflight_runs_before_first_business_write():
    source = inspect.getsource(_RestoreOutputBackend.apply)
    assert source.index("self._validate_ledger_schema(workbook)") < source.index(
        "self._validate_ledger_renderer(excel, workbook)"
    ) < source.index("self._apply_master_projection(workbook)")


def test_restore_transaction_manifest_serializes_exact_therapist_patches_and_projection(tmp_path):
    import json
    from datetime import date
    from rehab_excel.master_projection import MasterProjectionRow
    from rehab_excel.writeback import CellPatch, TextRunPatch, WriteIntent
    from tools.restore_daily_replacement_facts import (
        _write_restore_transaction_manifest,
        MODERN_DAILY_CHANGE_LEDGER_SCHEMA,
    )

    manifest_path = tmp_path / "restore-manifest.json"
    patches = (
        CellPatch(
            sheet="THERAPIST_DAILY",
            cell="B22",
            value="FICTIONAL PATIENT",
            intent=WriteIntent.VALUE,
            wrap_text=True,
            text_runs=(TextRunPatch(1, 8, False, False, "default"),),
            source_tag="patient_centric_preview",
        ),
        CellPatch(
            sheet="MASTER_SCHEDULE",
            cell="A2",
            value="ignored",
            intent=WriteIntent.PRESENTATION,
        ),
    )
    projection = (
        MasterProjectionRow(
            target_row=2,
            planner_row=4,
            patient_id="FICTIONAL-P1",
            room="A01",
            display_name="FICTIONAL PATIENT",
            infectious=False,
            status="ACTIVE",
            responsible_doctor="FICTIONAL DOCTOR",
            psychology_display="08:00 | Δευτέρα",
        ),
    )

    _write_restore_transaction_manifest(
        manifest_path,
        preview_path=tmp_path / "preview.xlsm",
        target_date=date(2026, 12, 13),
        replacement_ids=("FICTIONAL-R1",),
        master_projection=projection,
        patches=patches,
        ledger_schema=MODERN_DAILY_CHANGE_LEDGER_SCHEMA,
    )

    payload = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    assert payload["manifest_version"] == 1
    assert payload["ledger_schema"] == "MODERN_A_L"
    assert payload["replacement_ids"] == ["FICTIONAL-R1"]
    assert len(payload["master_projection"]) == 1
    assert payload["master_projection"][0]["planner_row"] == 4
    assert len(payload["therapist_patches"]) == 1
    assert payload["therapist_patches"][0]["cell"] == "B22"
    assert payload["therapist_patches"][0]["text_runs"][0]["font_role"] == "default"
