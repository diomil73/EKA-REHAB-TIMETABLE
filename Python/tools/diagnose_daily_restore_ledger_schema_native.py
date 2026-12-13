"""Native Excel COM proof for exact modern/legacy Restore ledger column dispatch.

Creates fresh fictional XLSX fixtures only. The production preflight accepts
exact modern A:L or legacy A:S signatures, rejects malformed schemas, and the
production row writer must change only the schema-owned Status/RestoredAt
columns. Save/Close/ReadOnly-Reopen verifies persistence. No VBA, existing
workbook, Restore or Apply is invoked.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from tools.restore_daily_replacement_facts import (  # noqa: E402
    AuthoritativeDailyRestoreError,
    LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
    MODERN_DAILY_CHANGE_LEDGER_HEADERS,
    MODERN_DAILY_CHANGE_LEDGER_SCHEMA,
    LEGACY_DAILY_CHANGE_LEDGER_SCHEMA,
    STATUS_RESTORED,
    _RestoreOutputBackend,
)
from tools.diagnose_restore_trailing_cell_copy_native import (  # noqa: E402
    _require_fresh_output,
)


MODERN_HEADERS = MODERN_DAILY_CHANGE_LEDGER_HEADERS
FIXTURE_CHANGE_ID = "FICTIONAL-CHANGE-001"
RESTORED_AT_SENTINEL = "RESTORED-AT-SENTINEL"


def _make_fixture(path: Path, headers: tuple[str, ...], *, malformed: bool = False) -> None:
    wb = Workbook()
    try:
        master = wb.active
        master.title = "MASTER_SCHEDULE"
        master["A1"] = "FICTIONAL MASTER SENTINEL"
        ledger = wb.create_sheet("DAILY_CHANGE_LEDGER")
        for col, value in enumerate(headers, start=1):
            ledger.cell(1, col).value = value
        if malformed:
            ledger.cell(1, 12).value = "UnexpectedHeader"

        ledger["A2"] = FIXTURE_CHANGE_ID
        if headers == MODERN_HEADERS:
            ledger["J2"] = "ACTIVE"
            ledger["K2"] = RESTORED_AT_SENTINEL
            ledger["L2"] = 73
        else:
            ledger["L2"] = "ACTIVE"
            ledger["Q2"] = RESTORED_AT_SENTINEL
            ledger["S2"] = 73
        wb.save(path)
    finally:
        wb.close()


def _snapshot(workbook, *, status_col: int, restored_at_col: int, display_col: int):
    ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
    master = workbook.Worksheets("MASTER_SCHEDULE")
    headers = tuple(
        ledger.Cells(1, col).Value2
        for col in range(1, max(len(LEGACY_DAILY_CHANGE_LEDGER_HEADERS), len(MODERN_HEADERS)) + 1)
    )
    row_values = tuple(ledger.Cells(2, col).Value2 for col in range(1, 20))
    return {
        "master_a1": master.Range("A1").Value2,
        "change_id": ledger.Cells(2, 1).Value2,
        "status": ledger.Cells(2, status_col).Value2,
        "restored_at": ledger.Cells(2, restored_at_col).Value2,
        "display_row": ledger.Cells(2, display_col).Value2,
        "headers": headers,
        "row_values": row_values,
    }


def _unowned_row_cells_unchanged(before, after, *, status_col: int, restored_at_col: int) -> bool:
    for col, (old, new) in enumerate(zip(before["row_values"], after["row_values"]), start=1):
        if col in (status_col, restored_at_col):
            continue
        if old != new:
            return False
    return True


def native_probe(output_dir: Path) -> int:
    if sys.platform != "win32":
        raise RuntimeError("SAFETY STOP: Windows Excel required")
    output_dir = _require_fresh_output(output_dir)

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("SAFETY STOP: pywin32 required") from exc

    output_dir.mkdir()
    fixtures = {
        "legacy": (
            output_dir / "FICTIONAL_LEDGER_LEGACY_AS.xlsx",
            LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
            LEGACY_DAILY_CHANGE_LEDGER_SCHEMA,
            False,
        ),
        "modern": (
            output_dir / "FICTIONAL_LEDGER_MODERN_AL.xlsx",
            MODERN_HEADERS,
            MODERN_DAILY_CHANGE_LEDGER_SCHEMA,
            False,
        ),
        "malformed": (
            output_dir / "FICTIONAL_LEDGER_MALFORMED.xlsx",
            LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
            None,
            True,
        ),
    }
    for path, headers, _schema, malformed in fixtures.values():
        _make_fixture(path, headers, malformed=malformed)

    excel = workbook = reopened = None
    results: dict[str, dict[str, object]] = {}
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3

        for case, (path, _headers, expected_schema, _malformed) in fixtures.items():
            workbook = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
            backend = object.__new__(_RestoreOutputBackend)
            backend.replacement_ids = (FIXTURE_CHANGE_ID,)
            backend.ledger_schema = None
            before = _snapshot(
                workbook,
                status_col=10 if case == "modern" else 12,
                restored_at_col=11 if case == "modern" else 17,
                display_col=12 if case == "modern" else 19,
            )
            rejected = False
            error_text = ""
            try:
                backend._validate_ledger_schema(workbook)
                if expected_schema is None:
                    raise RuntimeError("Malformed schema was unexpectedly accepted")
                if backend.ledger_schema != expected_schema:
                    raise RuntimeError("Schema dispatch selected unexpected column mapping")
                backend._mark_ledger_rows(workbook)
            except AuthoritativeDailyRestoreError as exc:
                rejected = True
                error_text = str(exc)

            status_col = 10 if case == "modern" else 12
            restored_at_col = 11 if case == "modern" else 17
            display_col = 12 if case == "modern" else 19
            after_write = _snapshot(
                workbook,
                status_col=status_col,
                restored_at_col=restored_at_col,
                display_col=display_col,
            )

            if expected_schema is None:
                write_behavior_ok = rejected and after_write == before
            else:
                write_behavior_ok = (
                    not rejected
                    and after_write["status"] == STATUS_RESTORED
                    and after_write["restored_at"] not in (None, "", RESTORED_AT_SENTINEL)
                    and after_write["display_row"] == 73
                    and after_write["headers"] == before["headers"]
                    and after_write["master_a1"] == before["master_a1"]
                    and _unowned_row_cells_unchanged(
                        before, after_write,
                        status_col=status_col,
                        restored_at_col=restored_at_col,
                    )
                )

            if not rejected:
                workbook.Save()
            workbook.Close(SaveChanges=False)
            workbook = None

            reopened = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
            after_reopen = _snapshot(
                reopened,
                status_col=status_col,
                restored_at_col=restored_at_col,
                display_col=display_col,
            )
            persisted = after_reopen == after_write
            reopened.Close(SaveChanges=False)
            reopened = None

            results[case] = {
                "schema_rejected": rejected,
                "schema_error": error_text,
                "owned_column_write_behavior": write_behavior_ok,
                "save_close_readonly_reopen_preserved": persisted,
                "passed": write_behavior_ok and persisted,
            }

        passed = all(bool(item["passed"]) for item in results.values())
        payload = {
            "scope": "SYNTHETIC_EXCEL_COM_DAILY_CHANGE_LEDGER_SCHEMA_DISPATCH",
            "passed": passed,
            "existing_workbooks_opened": False,
            "macros_enabled": False,
            "restore_or_apply_invoked": False,
            "cases": results,
        }
        (output_dir / "FICTIONAL_LEDGER_SCHEMA_DISPATCH_RESULT.json").write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("DAILY_RESTORE_LEDGER_SCHEMA_NATIVE=" + ("GREEN" if passed else "RED"))
        print("LEGACY_A_S_ACCEPTED_AND_MAPPED=" + ("YES" if results["legacy"]["passed"] else "NO"))
        print("MODERN_A_L_ACCEPTED_AND_MAPPED=" + ("YES" if results["modern"]["passed"] else "NO"))
        print("MALFORMED_SCHEMA_REJECTED=" + ("YES" if results["malformed"]["passed"] else "NO"))
        print("OWNED_COLUMNS_ONLY=" + ("YES" if passed else "NO"))
        print("SAVE_CLOSE_READONLY_REOPEN=" + ("YES" if passed else "NO"))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("MACROS_ENABLED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print(f"NATIVE_OUTPUT={output_dir}")
        return 0 if passed else 2
    finally:
        if reopened is not None:
            reopened.Close(SaveChanges=False)
        if workbook is not None:
            workbook.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        return native_probe(args.output_dir)
    except Exception as exc:
        print(
            "SAFETY STOP: DAILY_RESTORE_LEDGER_SCHEMA_NATIVE failed "
            f"({type(exc).__name__}): {exc}"
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
