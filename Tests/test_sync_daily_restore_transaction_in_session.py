from __future__ import annotations

import json
import inspect
from pathlib import Path
from types import SimpleNamespace

import pytest

from rehab_excel.writeback import WriteIntent
from tools.sync_daily_restore_transaction_in_session import (
    InSessionRestoreBridgeError,
    build_adapters,
    build_transaction_inputs,
    find_open_workbook,
    load_transaction_manifest,
    validate_excel_instance,
)
from rehab_excel.daily_restore_transaction import RESTORE_SHEET_ORDER
from rehab_excel.daily_restore_sheet_adapters import (
    DailyChangeLedgerRestoreAdapter,
    DailyReplacementFactsRestoreAdapter,
    DailyStatisticsRestoreAdapter,
    MasterScheduleRestoreAdapter,
    TherapistDailyRestoreAdapter,
)


def _manifest(preview: Path):
    return {
        "manifest_version": 1,
        "preview_path": str(preview.resolve()),
        "target_date": "2026-12-13",
        "replacement_ids": ["RID-1"],
        "ledger_schema": "MODERN_A_L",
        "master_projection": [
            {
                "target_row": 2,
                "planner_row": 4,
                "patient_id": "P-1",
                "room": "A01",
                "display_name": "FICTIONAL PATIENT",
                "infectious": False,
                "status": "ACTIVE",
                "responsible_doctor": None,
                "psychology_display": "08:00 | Δευτέρα",
            }
        ],
        "therapist_patches": [
            {
                "sheet": "THERAPIST_DAILY",
                "cell": "B22",
                "value": "FICTIONAL PATIENT",
                "intent": "value",
                "strike_through": False,
                "font_role": None,
                "fill_role": None,
                "border_role": None,
                "wrap_text": True,
                "min_font_size": None,
                "source_tag": "patient_centric_preview",
                "text_runs": [],
            }
        ],
    }


def test_load_transaction_manifest_requires_version_and_all_required_fields(tmp_path):
    path = tmp_path / "manifest.json"
    payload = _manifest(tmp_path / "preview.xlsm")
    path.write_text(json.dumps(payload), encoding="utf-8")
    loaded = load_transaction_manifest(path)
    assert loaded["ledger_schema"] == "MODERN_A_L"

    payload["manifest_version"] = 2
    path.write_text(json.dumps(payload), encoding="utf-8")
    with pytest.raises(InSessionRestoreBridgeError, match="version"):
        load_transaction_manifest(path)


def test_build_transaction_inputs_reconstructs_projection_and_therapist_plan(tmp_path):
    preview = tmp_path / "preview.xlsm"
    manifest = _manifest(preview)
    replacement_ids, projection, plan = build_transaction_inputs(preview, manifest)

    assert replacement_ids == ("RID-1",)
    assert projection[0].planner_row == 4
    assert projection[0].patient_id == "P-1"
    assert len(plan.patches) == 1
    assert plan.patches[0].sheet == "THERAPIST_DAILY"
    assert plan.patches[0].intent == WriteIntent.VALUE


def test_build_transaction_inputs_rejects_preview_path_mismatch(tmp_path):
    manifest = _manifest(tmp_path / "preview-a.xlsm")
    with pytest.raises(InSessionRestoreBridgeError, match="preview path"):
        build_transaction_inputs(tmp_path / "preview-b.xlsm", manifest)


def test_build_transaction_inputs_rejects_non_therapist_patch(tmp_path):
    manifest = _manifest(tmp_path / "preview.xlsm")
    manifest["therapist_patches"][0]["sheet"] = "MASTER_SCHEDULE"
    with pytest.raises(InSessionRestoreBridgeError, match="non-THERAPIST_DAILY"):
        build_transaction_inputs(tmp_path / "preview.xlsm", manifest)


def test_find_open_workbook_only_returns_an_already_open_matching_workbook(tmp_path):
    wanted = tmp_path / "target.xlsm"
    other = tmp_path / "other.xlsm"
    workbook = SimpleNamespace(FullName=str(wanted))
    app = SimpleNamespace(Workbooks=[workbook, SimpleNamespace(FullName=str(other))])
    assert find_open_workbook(app, wanted) is workbook

    with pytest.raises(InSessionRestoreBridgeError, match="found 0"):
        find_open_workbook(app, tmp_path / "not-open.xlsm")



def test_bridge_rejects_wrong_running_excel_instance():
    app = SimpleNamespace(Hwnd=1234)
    validate_excel_instance(app, 1234)
    with pytest.raises(InSessionRestoreBridgeError, match="wrong Excel instance"):
        validate_excel_instance(app, 5678)


def test_build_transaction_inputs_rejects_duplicate_replacement_ids(tmp_path):
    preview = tmp_path / "preview.xlsm"
    manifest = _manifest(preview)
    manifest["replacement_ids"] = ["RID-1", "RID-1"]

    with pytest.raises(InSessionRestoreBridgeError, match="duplicate replacement ids"):
        build_transaction_inputs(preview, manifest)


def test_build_adapters_wires_exact_five_sheets_and_shares_ledger_adapter():
    preview = SimpleNamespace(FullName="C:/fictional/preview.xlsm")
    target = SimpleNamespace(FullName="C:/fictional/target.xlsm")
    therapist_plan = SimpleNamespace(
        write_plan=SimpleNamespace(
            workbook_path="C:/fictional/preview.xlsm",
            patches=(),
        )
    )

    adapters = build_adapters(
        preview,
        target,
        ("RID-1",),
        (),
        therapist_plan,
    )

    assert tuple(adapters) == RESTORE_SHEET_ORDER
    assert isinstance(adapters["DAILY_REPLACEMENT_FACTS"], DailyReplacementFactsRestoreAdapter)
    assert isinstance(adapters["DAILY_CHANGE_LEDGER"], DailyChangeLedgerRestoreAdapter)
    assert isinstance(adapters["THERAPIST_DAILY"], TherapistDailyRestoreAdapter)
    assert isinstance(adapters["MASTER_SCHEDULE"], MasterScheduleRestoreAdapter)
    assert isinstance(adapters["DAILY_STATISTICS"], DailyStatisticsRestoreAdapter)
    assert adapters["THERAPIST_DAILY"].ledger_adapter is adapters["DAILY_CHANGE_LEDGER"]


def test_native_diagnostic_can_bind_its_own_isolated_excel_instance():
    from tools.sync_daily_restore_transaction_in_session import run_in_session_restore

    source = inspect.getsource(run_in_session_restore)
    assert "application=None" in source
    assert "if application is None:" in source
    assert 'win32com.client.GetActiveObject("Excel.Application")' in source
    assert "validate_excel_instance(application, excel_hwnd)" in source
