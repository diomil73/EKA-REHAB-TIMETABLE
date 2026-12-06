"""Native Excel COM proof for the batch Restore DAILY_CHANGE_LEDGER schema guard.

Creates three fresh fictional XLSX fixtures only: exact legacy A:S, modern A:L,
and malformed A:S. It calls the production preflight against real Excel COM
worksheet objects, proves rejection before any write, then Save/Close/ReadOnly-
Reopen verifies all sentinels. No VBA, existing workbook, Restore or Apply.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from tools.restore_daily_replacement_facts import (  # noqa: E402
    AuthoritativeDailyRestoreError,
    LEGACY_DAILY_CHANGE_LEDGER_HEADERS,
    _RestoreOutputBackend,
)
from tools.diagnose_restore_trailing_cell_copy_native import (  # noqa: E402
    _require_fresh_output,
)


MODERN_HEADERS = (
    "ChangeID", "Date", "ChangeType", "SubjectID", "Subject",
    "FromText", "ToText", "Reason", "SourceRow", "Status",
    "RestoredAt", "DisplayRow",
)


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
            ledger.cell(1, 12).value = "DisplayRow"
        ledger["A2"] = "FICTIONAL-CHANGE-001"
        ledger["L2"] = "ACTIVE"
        ledger["Q2"] = "AUDIT-SENTINEL"
        ledger["S2"] = 73
        wb.save(path)
    finally:
        wb.close()


def _snapshot(workbook) -> dict[str, object]:
    ledger = workbook.Worksheets("DAILY_CHANGE_LEDGER")
    master = workbook.Worksheets("MASTER_SCHEDULE")
    return {
        "master_a1": str(master.Range("A1").Value2 or ""),
        "change_id": str(ledger.Range("A2").Value2 or ""),
        "status_or_display": str(ledger.Range("L2").Value2 or ""),
        "restored_at_or_display": str(ledger.Range("Q2").Value2 or ""),
        "display_row": int(ledger.Range("S2").Value2 or 0),
        "headers": tuple(
            str(ledger.Cells(1, col).Value2 or "")
            for col in range(1, 20)
        ),
    }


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
        "legacy": (output_dir / "FICTIONAL_LEDGER_LEGACY_AS.xlsx", LEGACY_DAILY_CHANGE_LEDGER_HEADERS, False),
        "modern": (output_dir / "FICTIONAL_LEDGER_MODERN_AL.xlsx", MODERN_HEADERS, False),
        "malformed": (output_dir / "FICTIONAL_LEDGER_MALFORMED.xlsx", LEGACY_DAILY_CHANGE_LEDGER_HEADERS, True),
    }
    for path, headers, malformed in fixtures.values():
        _make_fixture(path, headers, malformed=malformed)

    backend = object.__new__(_RestoreOutputBackend)
    excel = workbook = reopened = None
    results: dict[str, dict[str, object]] = {}
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3

        for case, (path, _headers, should_reject) in fixtures.items():
            workbook = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
            before = _snapshot(workbook)
            rejected = False
            error_text = ""
            try:
                backend._validate_ledger_schema(workbook)
            except AuthoritativeDailyRestoreError as exc:
                rejected = True
                error_text = str(exc)

            expected_rejection = rejected == should_reject
            no_business_writes = _snapshot(workbook) == before
            if not should_reject and not rejected:
                workbook.Save()
            workbook.Close(SaveChanges=False)
            workbook = None

            reopened = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
            after = _snapshot(reopened)
            persisted_unchanged = after == before
            reopened.Close(SaveChanges=False)
            reopened = None

            results[case] = {
                "expected_rejection": expected_rejection,
                "rejected": rejected,
                "error": error_text,
                "no_business_writes": no_business_writes,
                "save_close_readonly_reopen_unchanged": persisted_unchanged,
                "passed": expected_rejection and no_business_writes and persisted_unchanged,
            }

        passed = all(bool(item["passed"]) for item in results.values())
        payload = {
            "scope": "SYNTHETIC_EXCEL_COM_DAILY_CHANGE_LEDGER_SCHEMA_PREFLIGHT",
            "passed": passed,
            "existing_workbooks_opened": False,
            "macros_enabled": False,
            "restore_or_apply_invoked": False,
            "cases": results,
        }
        (output_dir / "FICTIONAL_LEDGER_SCHEMA_PREFLIGHT_RESULT.json").write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("DAILY_RESTORE_LEDGER_SCHEMA_NATIVE=" + ("GREEN" if passed else "RED"))
        print("LEGACY_A_S_ACCEPTED=" + ("YES" if results["legacy"]["passed"] and not results["legacy"]["rejected"] else "NO"))
        print("MODERN_A_L_REJECTED=" + ("YES" if results["modern"]["passed"] and results["modern"]["rejected"] else "NO"))
        print("MALFORMED_SCHEMA_REJECTED=" + ("YES" if results["malformed"]["passed"] and results["malformed"]["rejected"] else "NO"))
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
