"""Verify rejected protected clears leave fictional workbooks unchanged after reopen.

This probe creates only fresh synthetic XLSX workbooks. It does not open existing
workbooks, remove protection, call VBA, or invoke Restore/Apply.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from tools.diagnose_restore_trailing_cell_copy_native import (
    SHEETS, _make_sheets, _require_fresh_output,
)


def _snapshot(ws) -> dict[str, object]:
    return {
        "title": str(ws.Range("A1").Value2),
        "formula": str(ws.Range("B2").Formula),
        "sentinel": str(ws.Range("D20").Value2),
        "number_format": str(ws.Range("D20").NumberFormat),
        "color": int(ws.Range("D20").Interior.Color),
        "shape_names": tuple(sorted(
            ws.Shapes(i).Name for i in range(1, ws.Shapes.Count + 1)
        )),
        "protected": bool(ws.ProtectContents),
        "merged": bool(ws.Range("A1").MergeCells)
            and str(ws.Range("A1").MergeArea.Address) == "$A$1:$B$1",
    }


def native_probe(output_dir: Path) -> int:
    if sys.platform != "win32":
        raise RuntimeError("SAFETY STOP: Windows Excel required")
    output_dir = _require_fresh_output(output_dir)
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("SAFETY STOP: pywin32 required") from exc

    excel = workbook = reopened = None
    output_dir.mkdir()
    target_path = output_dir / "FICTIONAL_REJECTED_CLEAR_TARGET.xlsx"
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3
        workbook = excel.Workbooks.Add()
        _make_sheets(workbook)

        before = {}
        for name in SHEETS:
            ws = workbook.Worksheets(name)
            ws.Range("A1:B1").Merge()
            ws.Range("A1").Value2 = "FICTIONAL IMMUTABLE TITLE"
            ws.Range("B2").Formula = "=7*6"
            ws.Range("D20").Value2 = "DO NOT CLEAR"
            ws.Range("D20").NumberFormat = "0.000"
            ws.Range("D20").Interior.Color = 65535
            ws.Shapes.AddShape(1, 150, 25, 70, 25).Name = "ProtectedControl"
            ws.Protect()
            before[name] = _snapshot(ws)

        workbook.SaveAs(str(target_path), FileFormat=51)
        observations = {}
        for name in SHEETS:
            ws = workbook.Worksheets(name)
            rejected = False
            try:
                ws.Range("A1:D20").ClearContents()
            except Exception:
                rejected = True
            after_attempt = _snapshot(ws)
            observations[name] = {
                "unauthorized_clear_rejected": rejected,
                "unchanged_immediately": after_attempt == before[name],
                "before": before[name],
                "after_attempt": after_attempt,
            }

        workbook.Save()
        workbook.Close(SaveChanges=False)
        workbook = None
        reopened = excel.Workbooks.Open(str(target_path), ReadOnly=True)
        for name in SHEETS:
            after_reopen = _snapshot(reopened.Worksheets(name))
            observations[name]["unchanged_after_reopen"] = (
                after_reopen == before[name]
            )
            observations[name]["after_reopen"] = after_reopen

        passed = all(
            item["unauthorized_clear_rejected"]
            and item["unchanged_immediately"]
            and item["unchanged_after_reopen"]
            for item in observations.values()
        )
        result = {
            "scope": "SYNTHETIC_REJECTED_UNAUTHORIZED_CLEAR_PERSISTENCE",
            "passed": passed,
            "sheets": observations,
        }
        (output_dir / "FICTIONAL_REJECTED_CLEAR_PERSISTENCE_RESULT.json").write_text(
            json.dumps(result, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("REJECTED_CLEAR_PERSISTENCE_RESULT=" + ("GREEN" if passed else "RED"))
        print("SAVE_CLOSE_REOPEN=YES")
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("PROTECTION_REMOVED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print("VBA_RESTORE_ACCEPTANCE=NO")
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
            "SAFETY STOP: rejected-clear persistence probe failed "
            f"({type(exc).__name__}): {exc}"
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
