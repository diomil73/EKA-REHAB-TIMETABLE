"""Native Excel COM proof for DAILY_REPLACEMENT_FACTS status-only ownership.

Creates four fresh fictional XLSX workbooks and invokes only the production
_restore backend's isolated _mark_replacement_fact_rows worker. It verifies
exact schema, one selected J/Status update, duplicate/missing/malformed
fail-before-write behavior, and persisted Save/Close/ReadOnly-Reopen state.
No existing workbook, VBA, full Restore, or Apply is used.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from tools.restore_daily_replacement_facts import (  # noqa: E402
    AuthoritativeDailyRestoreError,
    REPLACEMENT_FACT_HEADERS,
    _RestoreOutputBackend,
)
from tools.diagnose_restore_trailing_cell_copy_native import (  # noqa: E402
    _require_fresh_output,
)


def _write_fixture(workbook, *, case: str) -> None:
    print("NATIVE_STAGE=fixture_get_worksheet", flush=True)
    facts = workbook.Worksheets(1)
    print("NATIVE_STAGE=fixture_name_worksheet", flush=True)
    facts.Name = "DAILY_REPLACEMENT_FACTS"
    print("NATIVE_STAGE=fixture_add_visible_companion_sheet", flush=True)
    workbook.Worksheets.Add(
        After=workbook.Worksheets(workbook.Worksheets.Count)
    ).Name = "FICTIONAL_VISIBLE_SUPPORT"
    print("NATIVE_STAGE=fixture_write_headers", flush=True)
    for col, header in enumerate(REPLACEMENT_FACT_HEADERS, start=1):
        facts.Cells(1, col).Value2 = header

    rows = (
        (
            "FICTIONAL-REPLACEMENT-001", "FICTIONAL-SESSION-001",
            "FICTIONAL-PATIENT-001", "FICTIONAL-THERAPIST-OLD",
            "FICTIONAL-THERAPIST-NEW", "2026-12-06", "08:00",
            "synthetic reason one", "THERAPIST", "ACTIVE",
        ),
        (
            "FICTIONAL-REPLACEMENT-002", "FICTIONAL-SESSION-002",
            "FICTIONAL-PATIENT-002", "FICTIONAL-THERAPIST-OLD-2",
            "FICTIONAL-THERAPIST-NEW-2", "2026-12-06", "09:00",
            "synthetic reason two", "THERAPIST", "ACTIVE",
        ),
    )
    print("NATIVE_STAGE=fixture_write_rows", flush=True)
    for row_number, values in enumerate(rows, start=2):
        for col, value in enumerate(values, start=1):
            facts.Cells(row_number, col).Value2 = value

    print("NATIVE_STAGE=fixture_write_sentinels", flush=True)
    facts.Range("K2").Value2 = "OUTSIDE_SCHEMA_K_SENTINEL"
    facts.Range("L2").Value2 = "OUTSIDE_SCHEMA_L_SENTINEL"
    facts.Range("A20").Value2 = "TRAILING_ROW_SENTINEL"

    if case == "malformed":
        facts.Cells(1, 10).Value2 = "NotStatus"
    elif case == "duplicate":
        facts.Cells(3, 1).Value2 = "FICTIONAL-REPLACEMENT-001"


def _snapshot(facts) -> dict[str, object]:
    used_rows = max(int(facts.UsedRange.Rows.Count), 20)
    return {
        "cells": tuple(
            (row, col, facts.Cells(row, col).Value2)
            for row in range(1, used_rows + 1)
            for col in range(1, 13)
        ),
    }


def _run_case(excel, output_dir: Path, case: str) -> dict[str, object]:
    path = output_dir / f"FICTIONAL_DAILY_REPLACEMENT_FACTS_{case.upper()}.xlsx"
    workbook = reopened = None
    stage = "workbooks_add"
    try:
        print(f"NATIVE_CASE={case}", flush=True)
        print(f"NATIVE_STAGE={stage}", flush=True)
        workbook = excel.Workbooks.Add()
        stage = "write_fixture"
        print(f"NATIVE_STAGE={stage}", flush=True)
        _write_fixture(workbook, case=case)
        stage = "save_as"
        print(f"NATIVE_STAGE={stage}", flush=True)
        workbook.SaveAs(str(path), FileFormat=51)
        stage = "get_named_worksheet"
        print(f"NATIVE_STAGE={stage}", flush=True)
        facts = workbook.Worksheets("DAILY_REPLACEMENT_FACTS")
        stage = "snapshot_before"
        print(f"NATIVE_STAGE={stage}", flush=True)
        before = _snapshot(facts)

        requested_id = (
            "FICTIONAL-REPLACEMENT-001"
            if case != "missing"
            else "FICTIONAL-REPLACEMENT-MISSING"
        )
        backend = object.__new__(_RestoreOutputBackend)
        backend.replacement_ids = (requested_id,)
        rejected = False
        error_text = ""
        try:
            stage = "production_status_worker"
            print(f"NATIVE_STAGE={stage}", flush=True)
            backend._mark_replacement_fact_rows(workbook)
        except AuthoritativeDailyRestoreError as exc:
            rejected = True
            error_text = str(exc)

        if case == "valid":
            expected_rejection = False
            after = _snapshot(facts)
            before_cells = {
                (row, col): value for row, col, value in before["cells"]
            }
            after_cells = {
                (row, col): value for row, col, value in after["cells"]
            }
            changed_cells = {
                key for key in before_cells
                if before_cells[key] != after_cells[key]
            }
            only_status_changed = changed_cells == {(2, 10)}
            status_restored = facts.Cells(2, 10).Value2 == "RESTORED"
            facts_hidden = int(facts.Visible) == 2
            unrelated_row_preserved = all(
                before_cells[(3, col)] == after_cells[(3, col)]
                for col in range(1, 13)
            )
            outside_schema_preserved = (
                facts.Range("K2").Value2 == "OUTSIDE_SCHEMA_K_SENTINEL"
                and facts.Range("L2").Value2 == "OUTSIDE_SCHEMA_L_SENTINEL"
            )
            behavior_ok = (
                not rejected and only_status_changed and status_restored
                and facts_hidden and unrelated_row_preserved and outside_schema_preserved
            )
        else:
            expected_rejection = True
            after = _snapshot(facts)
            behavior_ok = rejected and after == before

        stage = "save"
        print(f"NATIVE_STAGE={stage}", flush=True)
        workbook.Save()
        stage = "close"
        print(f"NATIVE_STAGE={stage}", flush=True)
        workbook.Close(SaveChanges=False)
        workbook = None

        stage = "readonly_reopen"
        print(f"NATIVE_STAGE={stage}", flush=True)
        reopened = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
        stage = "get_reopened_worksheet"
        print(f"NATIVE_STAGE={stage}", flush=True)
        reopened_facts = reopened.Worksheets("DAILY_REPLACEMENT_FACTS")
        stage = "snapshot_after_reopen"
        print(f"NATIVE_STAGE={stage}", flush=True)
        persisted = _snapshot(reopened_facts)
        persistence_ok = persisted == after
        reopened_facts_hidden = int(reopened_facts.Visible) == 2 if case == "valid" else None

        return {
            "expected_rejection": expected_rejection,
            "rejected": rejected,
            "error": error_text,
            "behavior_ok": behavior_ok,
            "changed_cells": (
                sorted([list(key) for key in changed_cells])
                if case == "valid" else []
            ),
            "status_restored": (
                status_restored if case == "valid" else None
            ),
            "facts_hidden_after_worker": (
                facts_hidden if case == "valid" else None
            ),
            "facts_hidden_after_reopen": reopened_facts_hidden,
            "unrelated_row_preserved": (
                unrelated_row_preserved if case == "valid" else None
            ),
            "outside_schema_preserved": (
                outside_schema_preserved if case == "valid" else None
            ),
            "save_close_readonly_reopen_unchanged": persistence_ok,
            "passed": behavior_ok and persistence_ok and (
                case != "valid" or (facts_hidden and reopened_facts_hidden)
            ),
        }
    except Exception as exc:
        print(f"NATIVE_FAILURE_CASE={case}", flush=True)
        print(f"NATIVE_FAILURE_STAGE={stage}", flush=True)
        print(f"NATIVE_FAILURE_TYPE={type(exc).__name__}", flush=True)
        raise
    finally:
        if reopened is not None:
            reopened.Close(SaveChanges=False)
        if workbook is not None:
            workbook.Close(SaveChanges=False)


def native_probe(output_dir: Path) -> int:
    if sys.platform != "win32":
        raise RuntimeError("SAFETY STOP: Windows Excel required")
    output_dir = _require_fresh_output(output_dir)
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("SAFETY STOP: pywin32 required") from exc

    output_dir.mkdir()
    excel = None
    try:
        print("NATIVE_STAGE=dispatch_excel", flush=True)
        excel = win32com.client.DispatchEx("Excel.Application")
        print("NATIVE_STAGE=configure_excel_application", flush=True)
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3

        print("NATIVE_STAGE=run_cases", flush=True)
        cases = {
            case: _run_case(excel, output_dir, case)
            for case in ("valid", "malformed", "duplicate", "missing")
        }
        passed = all(bool(result["passed"]) for result in cases.values())
        payload = {
            "scope": "SYNTHETIC_DAILY_REPLACEMENT_FACTS_STATUS_ONLY_OWNERSHIP",
            "passed": passed,
            "existing_workbooks_opened": False,
            "macros_enabled": False,
            "full_restore_or_apply_invoked": False,
            "cases": cases,
        }
        (output_dir / "FICTIONAL_DAILY_REPLACEMENT_FACTS_OWNERSHIP_RESULT.json").write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("DAILY_REPLACEMENT_FACTS_OWNERSHIP_NATIVE=" + ("GREEN" if passed else "RED"))
        print("EXACT_HEADERS_VALIDATED=" + ("YES" if cases["valid"]["passed"] else "NO"))
        print("ONLY_SELECTED_J_STATUS_UPDATED=" + ("YES" if cases["valid"]["passed"] else "NO"))
        print("REPLACEMENT_FACTS_VERYHIDDEN=" + ("YES" if cases["valid"]["passed"] else "NO"))
        print("MALFORMED_SCHEMA_REJECTED=" + ("YES" if cases["malformed"]["rejected"] and cases["malformed"]["passed"] else "NO"))
        print("DUPLICATE_ID_REJECTED=" + ("YES" if cases["duplicate"]["rejected"] and cases["duplicate"]["passed"] else "NO"))
        print("MISSING_ID_REJECTED=" + ("YES" if cases["missing"]["rejected"] and cases["missing"]["passed"] else "NO"))
        print("SAVE_CLOSE_READONLY_REOPEN=" + ("YES" if passed else "NO"))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("MACROS_ENABLED=NO")
        print("FULL_RESTORE_OR_APPLY_INVOKED=NO")
        print(f"NATIVE_OUTPUT={output_dir}")
        return 0 if passed else 2
    finally:
        if excel is not None:
            print("NATIVE_STAGE=quit_excel", flush=True)
            excel.Quit()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        return native_probe(args.output_dir)
    except Exception as exc:
        print(
            "SAFETY STOP: DAILY_REPLACEMENT_FACTS ownership probe failed "
            f"({type(exc).__name__}): {exc}"
        )
        traceback.print_exc()
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
