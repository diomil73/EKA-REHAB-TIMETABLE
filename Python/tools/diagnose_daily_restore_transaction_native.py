"""Native Excel COM fault-injection probe for the five-sheet Restore protocol model.

Creates five disposable fictional XLSX workbooks. Each run commits owned A2:B3
cells across the five named sheets, injects a failure after the selected sheet
has been mutated, invokes the pure transaction coordinator's rollback, then
Save/Close/ReadOnly-Reopens and verifies all five owned regions match baseline.
This validates the coordinator's COM adapter protocol, NOT production sheet
ownership adapters or operational Restore acceptance.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_restore_transaction import (  # noqa: E402
    RESTORE_SHEET_ORDER,
    RestoreTransactionError,
    execute_restore_transaction,
)
from tools.diagnose_restore_trailing_cell_copy_native import (  # noqa: E402
    _require_fresh_output,
)


class ExcelSheetAdapter:
    def __init__(self, worksheet, sheet_name: str, *, fail_after_write: bool):
        self.worksheet = worksheet
        self.sheet_name = sheet_name
        self.fail_after_write = fail_after_write

    def preflight(self) -> None:
        if str(self.worksheet.Name) != self.sheet_name:
            raise RuntimeError(f"sheet identity mismatch: {self.sheet_name}")
        if str(self.worksheet.Range("A1").Value2) != f"FICTIONAL::{self.sheet_name}":
            raise RuntimeError(f"fixture marker mismatch: {self.sheet_name}")
        if str(self.worksheet.Range("A2").Value2) != f"BEFORE::{self.sheet_name}::A":
            raise RuntimeError(f"baseline mismatch: {self.sheet_name}")

    def snapshot_owned_state(self):
        return self.worksheet.Range("A2:B3").Value2

    def commit_owned_state(self) -> None:
        self.worksheet.Range("A2:B3").Value2 = (
            (f"AFTER::{self.sheet_name}::A", f"AFTER::{self.sheet_name}::B"),
            (f"AFTER::{self.sheet_name}::C", f"AFTER::{self.sheet_name}::D"),
        )
        if self.fail_after_write:
            raise RuntimeError(f"injected failure after partial-stage write: {self.sheet_name}")

    def verify_committed_state(self) -> None:
        values = self.worksheet.Range("A2:B3").Value2
        if not all(str(value).startswith("AFTER::") for row in values for value in row):
            raise RuntimeError(f"commit verification failed: {self.sheet_name}")

    def restore_snapshot(self, snapshot) -> None:
        self.worksheet.Range("A2:B3").Value2 = snapshot

    def verify_restored_snapshot(self, snapshot) -> None:
        actual = self.worksheet.Range("A2:B3").Value2
        if actual != snapshot:
            raise RuntimeError(f"rollback verification failed: {self.sheet_name}")


def _write_fixture(workbook) -> None:
    while workbook.Worksheets.Count < len(RESTORE_SHEET_ORDER):
        workbook.Worksheets.Add(After=workbook.Worksheets(workbook.Worksheets.Count))
    while workbook.Worksheets.Count > len(RESTORE_SHEET_ORDER):
        workbook.Worksheets(workbook.Worksheets.Count).Delete()

    for index, name in enumerate(RESTORE_SHEET_ORDER, start=1):
        ws = workbook.Worksheets(index)
        ws.Name = name
        ws.Range("A1").Value2 = f"FICTIONAL::{name}"
        ws.Range("A2:B3").Value2 = (
            (f"BEFORE::{name}::A", f"BEFORE::{name}::B"),
            (f"BEFORE::{name}::C", f"BEFORE::{name}::D"),
        )
        ws.Range("D4").Value2 = f"FOREIGN_SENTINEL::{name}"
        ws.Range("H20").Formula = "=19+23"


def _snapshot_reopened(workbook) -> dict[str, bool]:
    checks = {}
    for name in RESTORE_SHEET_ORDER:
        ws = workbook.Worksheets(name)
        values = ws.Range("A2:B3").Value2
        expected = (
            (f"BEFORE::{name}::A", f"BEFORE::{name}::B"),
            (f"BEFORE::{name}::C", f"BEFORE::{name}::D"),
        )
        checks[f"{name}_owned_state_restored"] = values == expected
        checks[f"{name}_foreign_d4_preserved"] = (
            str(ws.Range("D4").Value2) == f"FOREIGN_SENTINEL::{name}"
        )
        checks[f"{name}_foreign_formula_preserved"] = str(ws.Range("H20").Formula) == "=19+23"
    return checks


def _run_case(excel, output_dir: Path, failed_sheet: str) -> dict[str, object]:
    target = output_dir / f"FICTIONAL_RESTORE_ROLLBACK_FAIL_{failed_sheet}.xlsx"
    workbook = reopened = None
    try:
        workbook = excel.Workbooks.Add()
        _write_fixture(workbook)
        workbook.SaveAs(str(target), FileFormat=51)
        adapters = {
            name: ExcelSheetAdapter(
                workbook.Worksheets(name),
                name,
                fail_after_write=(name == failed_sheet),
            )
            for name in RESTORE_SHEET_ORDER
        }
        error_text = ""
        try:
            execute_restore_transaction(adapters)
        except RestoreTransactionError as exc:
            error_text = str(exc)
        else:
            raise RuntimeError("Injected failure did not abort transaction")

        if "rollback verified" not in error_text or "UNVERIFIED" in error_text:
            raise RuntimeError(f"Coordinator did not verify rollback: {error_text}")

        # Persist the rolled-back workbook, then prove it survives a fresh open.
        workbook.Save()
        workbook.Close(SaveChanges=False)
        workbook = None
        reopened = excel.Workbooks.Open(str(target), UpdateLinks=0, ReadOnly=True)
        checks = _snapshot_reopened(reopened)
        passed = all(checks.values())
        return {
            "failed_sheet": failed_sheet,
            "coordinator_error": error_text,
            "checks": checks,
            "passed": passed,
        }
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
    excel = workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3
        results = [
            _run_case(excel, output_dir, failed_sheet)
            for failed_sheet in RESTORE_SHEET_ORDER
        ]
        passed = all(item["passed"] for item in results)
        payload = {
            "scope": "SYNTHETIC_FIVE_SHEET_COORDINATOR_COM_FAULT_INJECTION",
            "production_restore_invoked": False,
            "existing_workbooks_opened": False,
            "macros_enabled": False,
            "results": results,
            "passed": passed,
        }
        (output_dir / "FICTIONAL_RESTORE_TRANSACTION_NATIVE_RESULT.json").write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("DAILY_RESTORE_TRANSACTION_NATIVE=" + ("GREEN" if passed else "RED"))
        print("FAILURE_POINTS_TESTED=" + str(len(results)))
        print("ALL_FIVE_SHEETS_ROLLED_BACK_AND_REOPEN_VERIFIED=" + ("YES" if passed else "NO"))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("MACROS_ENABLED=NO")
        print("PRODUCTION_RESTORE_INVOKED=NO")
        print("NATIVE_OUTPUT=" + str(output_dir))
        return 0 if passed else 2
    finally:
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
            "SAFETY STOP: DAILY_RESTORE_TRANSACTION native probe failed "
            f"({type(exc).__name__}): {exc}"
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
