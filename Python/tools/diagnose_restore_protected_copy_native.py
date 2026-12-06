"""Disposable native Excel protection experiment for fictional restore copy primitives.

Creates only brand-new synthetic XLSX workbooks. A protected target must reject
ClearContents, after which an explicitly Unprotect/ClearContents/Copy/Protect
sequence is checked for its final state. This is NOT a production protection
strategy, VBA Restore acceptance, or a recommendation to unprotect real sheets.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from tools.diagnose_restore_trailing_cell_copy_native import (
    SHEETS, _make_sheets, _require_fresh_output,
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

        original_format = {}
        for name in SHEETS:
            src = source.Worksheets(name)
            dst = target.Worksheets(name)
            src.Range("A1").Value2 = "FICTIONAL SOURCE"
            src.Range("A2").Formula = "=2+3"
            dst.Range("A1").Value2 = "STALE TITLE"
            dst.Range("A20").Value2 = "STALE FICTIONAL CELL"
            dst.Range("A20").NumberFormat = "0.00"
            dst.Range("A20").Interior.Color = 65535
            dst.Shapes.AddShape(1, 150, 25, 70, 25).Name = "FictionalControl"
            original_format[name] = str(dst.Range("A20").NumberFormat)
            # Default locked cells: native protection must block the attempted
            # copy until a trusted caller explicitly changes protection.
            dst.Protect()

        source.SaveAs(str(output_dir / "FICTIONAL_SOURCE.xlsx"), FileFormat=51)
        target.SaveAs(
            str(output_dir / "FICTIONAL_PROTECTED_TARGET_BEFORE.xlsx"),
            FileFormat=51,
        )

        observations = {}
        for name in SHEETS:
            src = source.Worksheets(name)
            dst = target.Worksheets(name)
            rejected = False
            try:
                dst.Range("A1:A20").ClearContents()
            except Exception:
                rejected = True
            untouched_after_reject = (
                str(dst.Range("A20").Value2) == "STALE FICTIONAL CELL"
                and bool(dst.ProtectContents)
            )

            # Candidate behavior ONLY in this created synthetic workbook.
            # Do not copy this pattern into production without separate gates.
            dst.Unprotect()
            dst.Range("A1:A20").ClearContents()
            src.Range("A1:A2").Copy(Destination=dst.Range("A1:A2"))
            dst.Protect()

            observations[name] = {
                "protected_clear_rejected": rejected,
                "unchanged_after_reject": untouched_after_reject,
                "trailing_empty": dst.Range("A20").Value2 is None,
                "formula_preserved": str(dst.Range("A2").Formula) == "=2+3",
                "title_copied": str(dst.Range("A1").Value2) == "FICTIONAL SOURCE",
                "number_format_preserved": (
                    str(dst.Range("A20").NumberFormat) == original_format[name]
                ),
                "color_preserved": int(dst.Range("A20").Interior.Color) == 65535,
                "shape_preserved": (
                    dst.Shapes("FictionalControl").Name == "FictionalControl"
                ),
                "protection_restored": bool(dst.ProtectContents),
            }
        excel.CutCopyMode = False
        target.Save()
        ok = all(all(item.values()) for item in observations.values())
        (output_dir / "FICTIONAL_PROTECTION_COPY_RESULT.json").write_text(
            json.dumps(
                {
                    "scope": "SYNTHETIC_PROTECTED_EXCEL_COPY_NO_VBA_RESTORE",
                    "passed": ok,
                    "sheets": observations,
                },
                ensure_ascii=False,
                indent=2,
            ) + "\n",
            encoding="utf-8",
        )
        print("PROTECTED_COPY_SYNTHETIC_RESULT=" + ("GREEN" if ok else "RED"))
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
            "SAFETY STOP: fictional protected copy probe failed "
            f"({type(exc).__name__}): {exc}"
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
