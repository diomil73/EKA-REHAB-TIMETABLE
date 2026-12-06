"""Disposable native Excel probe for merged/protected five-sheet copy invariants.

Creates only new fictional XLSX workbooks. It does not open existing workbooks,
import VBA, or invoke DIOMIL Restore/Apply. It is a primitive-level diagnostic,
not operational Restore acceptance.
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

    excel = source = target = reopened = None
    output_dir.mkdir()
    source_path = output_dir / "FICTIONAL_MERGED_SOURCE.xlsx"
    target_path = output_dir / "FICTIONAL_MERGED_TARGET.xlsx"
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

        formats = {}
        for name in SHEETS:
            src, dst = source.Worksheets(name), target.Worksheets(name)
            src.Range("A1:B1").Merge()
            src.Range("A1").Value2 = "FICTIONAL MERGED TITLE"
            src.Range("D2").Formula = "=2+3"
            dst.Range("A1:B1").Merge()
            dst.Range("A1").Value2 = "OLD MERGED TITLE"
            dst.Range("D20").Value2 = "STALE FICTIONAL CELL"
            dst.Range("D20").NumberFormat = "0.000"
            dst.Range("D20").Interior.Color = 65535
            dst.Shapes.AddShape(1, 150, 25, 70, 25).Name = "FictionalControl"
            formats[name] = str(dst.Range("D20").NumberFormat)
            dst.Protect()

        source.SaveAs(str(source_path), FileFormat=51)
        target.SaveAs(str(target_path), FileFormat=51)

        observations = {}
        for name in SHEETS:
            src, dst = source.Worksheets(name), target.Worksheets(name)
            protected_rejected = False
            try:
                dst.Range("A1:D20").ClearContents()
            except Exception:
                protected_rejected = True
            unchanged = (
                str(dst.Range("A1").Value2) == "OLD MERGED TITLE"
                and str(dst.Range("D20").Value2) == "STALE FICTIONAL CELL"
                and bool(dst.ProtectContents)
            )
            dst.Unprotect()
            dst.Range("A1:D20").ClearContents()
            src.Range("A1:D2").Copy(Destination=dst.Range("A1:D2"))
            dst.Protect()
            observations[name] = {
                "protected_clear_rejected": protected_rejected,
                "unchanged_after_reject": unchanged,
                "merged_area_preserved": bool(dst.Range("A1").MergeCells)
                    and str(dst.Range("A1").MergeArea.Address) == "$A$1:$B$1",
                "formula_preserved": str(dst.Range("D2").Formula) == "=2+3",
                "number_format_preserved": str(dst.Range("D20").NumberFormat) == formats[name],
                "color_preserved": int(dst.Range("D20").Interior.Color) == 65535,
                "shape_preserved": dst.Shapes("FictionalControl").Name == "FictionalControl",
                "protection_restored": bool(dst.ProtectContents),
            }
        target.Save()
        target.Close(SaveChanges=True)
        target = None
        reopened = excel.Workbooks.Open(str(target_path), ReadOnly=True)
        for name in SHEETS:
            ws = reopened.Worksheets(name)
            observations[name]["merged_after_reopen"] = (
                bool(ws.Range("A1").MergeCells)
                and str(ws.Range("A1").MergeArea.Address) == "$A$1:$B$1"
            )
            observations[name]["formula_after_reopen"] = str(ws.Range("D2").Formula) == "=2+3"
            observations[name]["protection_after_reopen"] = bool(ws.ProtectContents)
        ok = all(all(v.values()) for v in observations.values())
        (output_dir / "FICTIONAL_MERGED_PROTECTED_COPY_RESULT.json").write_text(
            json.dumps({
                "scope": "SYNTHETIC_MERGED_PROTECTED_COPY_SAVE_REOPEN_NO_VBA_RESTORE",
                "passed": ok,
                "sheets": observations,
            }, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("MERGED_PROTECTED_COPY_SYNTHETIC_RESULT=" + ("GREEN" if ok else "RED"))
        print("SAVE_CLOSE_REOPEN=YES")
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print("VBA_RESTORE_ACCEPTANCE=NO")
        return 0 if ok else 2
    finally:
        if reopened is not None:
            reopened.Close(SaveChanges=False)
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
        print(f"SAFETY STOP: merged/protected synthetic probe failed ({type(exc).__name__}): {exc}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
