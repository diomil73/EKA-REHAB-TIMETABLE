"""Isolated native Excel illustration of the five-sheet copy-back trailing-cell risk.

Creates only new fictional XLSX files under a previously nonexistent output
directory. Does not open any existing workbook, import VBA, or invoke DIOMIL
Restore/Apply. It reproduces only the Excel Range.Copy semantics used by the
VBA SyncRestoreSheetSet helper; it is NOT native VBA transaction acceptance.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

SHEETS = (
    "DAILY_REPLACEMENT_FACTS",
    "DAILY_CHANGE_LEDGER",
    "THERAPIST_DAILY",
    "MASTER_SCHEDULE",
    "DAILY_STATISTICS",
)


def _require_fresh_output(path: Path) -> Path:
    path = path.expanduser().resolve()
    if path.exists():
        raise ValueError("SAFETY STOP: output directory already exists")
    if path.parent == path:
        raise ValueError("SAFETY STOP: invalid output directory")
    if not path.parent.is_dir():
        raise ValueError("SAFETY STOP: output parent must already exist")
    return path


def _make_sheets(workbook) -> None:
    first = workbook.Worksheets(1)
    first.Name = SHEETS[0]
    for name in SHEETS[1:]:
        workbook.Worksheets.Add(
            After=workbook.Worksheets(workbook.Worksheets.Count)
        ).Name = name


def native_probe(output_dir: Path) -> int:
    if sys.platform != "win32":
        raise RuntimeError("SAFETY STOP: native Excel on Windows is required")
    output_dir = _require_fresh_output(output_dir)

    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("SAFETY STOP: pywin32 is required") from exc

    excel = None
    source = None
    target = None
    output_dir.mkdir()
    source_path = output_dir / "FICTIONAL_SOURCE.xlsx"
    target_path = output_dir / "FICTIONAL_TARGET_AFTER_COPY.xlsx"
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
            source_ws = source.Worksheets(name)
            target_ws = target.Worksheets(name)
            source_ws.Range("A1").Value2 = "FICTIONAL SOURCE"
            source_ws.Range("A2").Formula = "=2+3"
            target_ws.Range("A1").Value2 = "OBSOLETE TARGET"
            target_ws.Range("A20").Value2 = "STALE FICTIONAL CELL"

        source.SaveAs(str(source_path), FileFormat=51)
        target.SaveAs(str(target_path), FileFormat=51)

        for name in SHEETS:
            source_ws = source.Worksheets(name)
            target_ws = target.Worksheets(name)
            # Source meaningful extent is A1:A2; emulate the actual VBA
            # sourceRange.Copy Destination:=targetSheet.Range(sourceRange.Address)
            source_ws.Range("A1:A2").Copy(
                Destination=target_ws.Range("A1:A2")
            )
        excel.CutCopyMode = False

        observations = {}
        for name in SHEETS:
            ws = target.Worksheets(name)
            observations[name] = {
                "copied_formula": str(ws.Range("A2").Formula),
                "trailing_cell": str(ws.Range("A20").Value2),
                "source_title_copied": str(ws.Range("A1").Value2),
            }
        reproduced = all(
            item["copied_formula"] == "=2+3"
            and item["trailing_cell"] == "STALE FICTIONAL CELL"
            and item["source_title_copied"] == "FICTIONAL SOURCE"
            for item in observations.values()
        )
        target.Save()
        (output_dir / "FICTIONAL_NATIVE_COPY_RESULT.json").write_text(
            json.dumps(
                {
                    "scope": "NATIVE_EXCEL_RANGE_COPY_ONLY_NO_VBA_RESTORE",
                    "reproduced": reproduced,
                    "sheets": observations,
                },
                ensure_ascii=False,
                indent=2,
            ) + "\n",
            encoding="utf-8",
        )
        print("NATIVE_RESTORE_TRAILING_CELL_RISK=" + (
            "REPRODUCED" if reproduced else "NOT_REPRODUCED"
        ))
        print("EXISTING_WORKBOOKS_OPENED=NO")
        print("RESTORE_OR_APPLY_INVOKED=NO")
        print("NATIVE_VBA_TRANSACTION_ACCEPTANCE=NO")
        return 0 if reproduced else 2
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
        print(f"SAFETY STOP: native fictional copy probe failed ({type(exc).__name__}): {exc}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
