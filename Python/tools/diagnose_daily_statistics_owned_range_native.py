"""Native Excel acceptance probe for DAILY_STATISTICS A:C ownership.

Creates one fresh fictional workbook, exercises the production bounded-clear
helper, and verifies that D:XFD data/formatting and sheet objects survive.
No existing workbook, VBA, Restore, or Apply is used.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from rehab_excel.daily_statistics_writer import (
    REPORT_TITLE,
    DailyStatisticsWriteError,
    clear_existing_daily_statistics_report,
)
from tools.diagnose_restore_trailing_cell_copy_native import _require_fresh_output


def _snapshot(ws) -> dict[str, object]:
    return {
        "title": str(ws.Range("A1").Value2 or ""),
        "owned_a3": str(ws.Range("A3").Value2 or ""),
        "outside_d4": str(ws.Range("D4").Value2 or ""),
        "outside_h20_formula": str(ws.Range("H20").Formula),
        "outside_x20": str(ws.Range("X20").Value2 or ""),
        "outside_d4_format": str(ws.Range("D4").NumberFormat),
        "outside_h20_color": int(ws.Range("H20").Interior.Color),
        "shape_names": tuple(sorted(
            ws.Shapes(i).Name for i in range(1, ws.Shapes.Count + 1)
        )),
        "merged_title": bool(ws.Range("A1").MergeCells)
            and str(ws.Range("A1").MergeArea.Address) == "$A$1:$C$1",
    )


def native_probe(output_dir: Path) -> int:
    if sys.platform != "win32":
        raise RuntimeError("SAFETY STOP: Windows Excel required")
    output_dir = _require_fresh_output(output_dir)
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("SAFETY STOP: pywin32 required") from exc

    output_dir.mkdir()
    target = output_dir / "FICTIONAL_DAILY_STATISTICS_OWNERSHIP.xlsx"
    excel = workbook = reopened = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3
        workbook = excel.Workbooks.Add()
        ws = workbook.Worksheets(1)
        ws.Name = "DAILY_STATISTICS"

        ws.Range("A1:C1").Merge()
        ws.Range("A1").Value2 = REPORT_TITLE
        ws.Range("A3:C3").Value = (("metric", "description", "value"),)
        ws.Range("A4:C8").Value = (
            ("one", "first", 1),
            ("two", "second", 2),
            ("three", "third", 3),
            ("four", "fourth", 4),
            ("five", "fifth", 5),
        )
        ws.Range("D4").Value2 = "OUTSIDE DATA MUST SURVIVE"
        ws.Range("H20").Formula = "=19+23"
        ws.Range("X20").Value2 = "FAR RIGHT SENTINEL"
        ws.Range("D4").NumberFormat = "@"
        ws.Range("H20").Interior.Color = 65535
        ws.Shapes.AddShape(1, 260, 25, 80, 25).Name = "OutsideReportControl"

        before = _snapshot(ws)
        workbook.SaveAs(str(target), FileFormat=51)

        clear_existing_daily_statistics_report(ws)
        after_clear = {
            "owned_a3_c8_cleared": all(
                ws.Cells(row, col).Value2 is None
                for row in range(3, 9)
                for col in range(1, 4)
            ),
            "outside_d4_preserved": str(ws.Range("D4").Value2) == before["outside_d4"],
            "outside_h20_formula_preserved": str(ws.Range("H20").Formula) == before["outside_h20_formula"],
            "outside_x20_preserved": str(ws.Range("X20").Value2) == before["outside_x20"],
            "outside_d4_format_preserved": str(ws.Range("D4").NumberFormat) == before["outside_d4_format"],
            "outside_h20_color_preserved": int(ws.Range("H20").Interior.Color) == before["outside_h20_color"],
            "shape_preserved": ws.Shapes("OutsideReportControl").Name == "OutsideReportControl",
            "title_unmerged_for_rebuild": not bool(ws.Range("A1").MergeCells),
        }

        # Rebuild the owned title and report heading as the production writer does.
        ws.Range("A1:C1").Merge()
        ws.Range("A1").Value2 = REPORT_TITLE
        ws.Range("A3:C3").Value = (("metric", "description", "value"),)
        workbook.Save()
        workbook.Close(SaveChanges=False)
        workbook = None

        reopened = excel.Workbooks.Open(str(target), ReadOnly=True)
        ws2 = reopened.Worksheets("DAILY_STATISTICS")
        after_reopen = {
            "outside_d4_preserved": str(ws2.Range("D4").Value2) == before["outside_d4"],
            "outside_h20_formula_preserved": str(ws2.Range("H20").Formula) == before["outside_h20_formula"],
            "outside_x20_preserved": str(ws2.Range("X20").Value2) == before["outside_x20"],
            "outside_d4_format_preserved": str(ws2.Range("D4").NumberFormat) == before["outside_d4_format"],
            "outside_h20_color_preserved": int(ws2.Range("H20").Interior.Color) == before["outside_h20_color"],
            "shape_preserved": ws2.Shapes("OutsideReportControl").Name == "OutsideReportControl",
            "title_rebuilt_and_merged": str(ws2.Range("A1").Value2) == REPORT_TITLE
                and bool(ws2.Range("A1").MergeCells),
        }

        # A foreign sheet with a different title must fail closed without mutation.
        foreign = workbook = excel.Workbooks.Add()
        foreign_ws = foreign.Worksheets(1)
        foreign_ws.Name = "DAILY_STATISTICS"
        foreign_ws.Range("A1").Value2 = "FOREIGN CONTENT"
        foreign_ws.Range("D4").Value2 = "FOREIGN SENTINEL"
        refusal = False
        try:
            clear_existing_daily_statistics_report(foreign_ws)
        except DailyStatisticsWriteError:
            refusal = True
        refusal_unchanged = (
            str(foreign_ws.Range("A1").Value2) == "FOREIGN CONTENT"
            and str(foreign_ws.Range("D4").Value2) == "FOREIGN SENTINEL"
        )
        foreign.Close(SaveChanges=False)
        workbook = None

        passed = (
            all(after_clear.values())
            and all(after_reopen.values())
            and refusal
            and refusal_unchanged
        )
        result = {
            "scope": "SYNTHETIC_DAILY_STATISTICS_OWNED_A_C_RANGE_SAVE_REOPEN",
            "passed": passed,
            "before": before,
            "after_clear": after_clear,
            "after_reopen": after_reopen,
            "foreign_title_rejected": refusal,
            "foreign_sheet_unchanged": refusal_unchanged,
        }
        (output_dir / "FICTIONAL_DAILY_STATISTICS_OWNERSHIP_RESULT.json").write_text(
            json.dumps(result, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("DAILY_STATISTICS_OWNERSHIP_NATIVE=" + ("GREEN" if passed else "RED"))
        print("SAVE_CLOSE_REOPEN=YES")
        print("FOREIGN_TITLE_FAIL_CLOSED=" + ("YES" if refusal and refusal_unchanged else "NO"))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("VBA_RESTORE_ACCEPTANCE=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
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
            "SAFETY STOP: DAILY_STATISTICS ownership probe failed "
            f"({type(exc).__name__}): {exc}"
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
