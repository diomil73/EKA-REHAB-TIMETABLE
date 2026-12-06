"""Disposable Excel COM trial of bounded stale-content clearing before copy.

Only creates fresh fictional XLSX workbooks. Tests a CANDIDATE Range.ClearContents
strategy, not the tracked VBA Restore implementation. Existing files are never
opened, and neither Restore nor Apply is invoked.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from tools.diagnose_restore_trailing_cell_copy_native import (
    SHEETS,
    _make_sheets,
    _require_fresh_output,
)


def native_probe(output_dir: Path) -> int:
    if sys.platform != "win32":
        raise RuntimeError("SAFETY STOP: Windows Excel required")
    output_dir = _require_fresh_output(output_dir)

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("SAFETY STOP: pywin32 required") from exc

    excel = source = target = None
    output_dir.mkdir()
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3

        source = excel.Workbooks.Add()
        target = excel.Workbooks.Add()
        _make_sheets(source)
        _make_sheets(target)

        for name in SHEETS:
            src = source.Worksheets(name)
            dst = target.Worksheets(name)
            src.Range("A1").Value2 = "FICTIONAL SOURCE"
            src.Range("A2").Formula = "=2+3"
            dst.Range("A1").Value2 = "OLD"
            dst.Range("A20").Value2 = "STALE FICTIONAL CELL"
            dst.Range("A20").NumberFormat = "0.00"
            dst.Range("A20").Interior.Color = 65535
            dst.Shapes.AddShape(1, 150, 25, 70, 25).Name = "FictionalControl"

        # Independently persisted synthetic before state, never an input file.
        source.SaveAs(str(output_dir / "FICTIONAL_SOURCE.xlsx"), FileFormat=51)
        target.SaveAs(str(output_dir / "FICTIONAL_TARGET_BEFORE.xlsx"), FileFormat=51)

        observations = {}
        format_details = {}
        for name in SHEETS:
            src = source.Worksheets(name)
            dst = target.Worksheets(name)
            format_before = str(dst.Range("A20").NumberFormat)

            # This fictional setup has source last populated cell A2 and
            # destination last populated cell A20, hence A1:A20 is bounded.
            # Clearing content (not Cells.Clear) should keep formatting/shapes.
            dst.Range("A1:A20").ClearContents()
            src.Range("A1:A2").Copy(Destination=dst.Range("A1:A2"))
            observations[name] = {
                "trailing_empty": dst.Range("A20").Value2 is None,
                "source_formula": str(dst.Range("A2").Formula) == "=2+3",
                "source_title": str(dst.Range("A1").Value2) == "FICTIONAL SOURCE",
                "format_retained": str(dst.Range("A20").NumberFormat) == format_before,
                "color_retained": int(dst.Range("A20").Interior.Color) == 65535,
                "shape_retained": dst.Shapes("FictionalControl").Name == "FictionalControl",
            }
            format_details[name] = {
                "before": format_before,
                "after": str(dst.Range("A20").NumberFormat),
            }
        excel.CutCopyMode = False
        target.Save()
        ok = all(all(v.values()) for v in observations.values())
        (output_dir / "FICTIONAL_BOUNDED_CLEAR_RESULT.json").write_text(
            json.dumps(
                {
                    "scope": "CANDIDATE_NATIVE_EXCEL_CLEARCONTENTS_NO_VBA_RESTORE",
                    "passed": ok,
                    "sheets": observations,
                    "format_details": format_details,
                },
                ensure_ascii=False,
                indent=2,
            ) + "\n",
            encoding="utf-8",
        )
        print("BOUNDED_CLEAR_SYNTHETIC_RESULT=" + ("GREEN" if ok else "RED"))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print("VBA_RESTORE_ACCEPTANCE=NO")
        return 0 if ok else 2
    finally:
        if target is not None:
            target.Close(SaveChanges=False)
        if source is not None:
            source.Close(SaveChanges=False)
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
            "SAFETY STOP: fictional bounded-clear probe failed "
            f"({type(exc).__name__}): {exc}"
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
