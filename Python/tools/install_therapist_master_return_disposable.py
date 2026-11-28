"""Install ONLY a direct MASTER return shape on a NEW disposable workbook.

Never mutate input, frozen workbooks, VBA project, worksheet values, or existing shapes.
Macros stay disabled during installation. Native Windows Excel required.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import shutil
import sys

ROOT = Path(__file__).resolve().parents[2]
PREVIEWS = (ROOT / "Excel" / "previews").resolve()
SHEET = "THERAPIST_HISTORY_REPORT"
MASTER_SHEET = "MASTER_SCHEDULE"
BACK = "ekaHistory_Back"
NEW = "ekaHistory_Master"


def digest(path: Path) -> str:
    h = sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def _is_disposable(path: Path) -> bool:
    return path.suffix.lower() == ".xlsm" and path.is_relative_to(PREVIEWS)


def _action(shape) -> str:
    return str(shape.OnAction).split("!")[-1].strip("'")


def install(source: Path, output: Path) -> int:
    source, output = source.resolve(), output.resolve()
    if sys.platform != "win32":
        print("SAFETY_STOP=WINDOWS_EXCEL_REQUIRED")
        return 2
    if (not _is_disposable(source) or not _is_disposable(output) or
            not source.is_file() or output.exists() or source == output):
        print("SAFETY_STOP=DISPOSABLE_SOURCE_AND_FRESH_OUTPUT_REQUIRED")
        return 2
    source_sha = digest(source)
    excel = None
    workbook = None
    created_output = False
    status = 2
    try:
        import win32com.client  # type: ignore[import-not-found]
        shutil.copy2(source, output)
        created_output = True
        if digest(output) != source_sha:
            raise RuntimeError("Initial byte-for-byte copy mismatch")

        excel = win32com.client.DispatchEx("Excel.Application")
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        excel.Visible = False
        workbook = excel.Workbooks.Open(
            str(output), UpdateLinks=0, ReadOnly=False,
            IgnoreReadOnlyRecommended=True, AddToMru=False,
        )
        if bool(workbook.ReadOnly):
            raise RuntimeError("Disposable output is read-only")
        ws = workbook.Worksheets(SHEET)
        workbook.Worksheets(MASTER_SHEET)
        if bool(ws.ProtectDrawingObjects):
            raise RuntimeError("Report drawing objects are protected")
        try:
            ws.Shapes(NEW)
        except Exception:
            pass
        else:
            raise RuntimeError("New shape already exists: refusing overwrite")

        back = ws.Shapes(BACK)
        if not bool(back.Visible) or _action(back) != "ToolbarTherapistDaily":
            raise RuntimeError("Pre-existing previous-screen button is not valid")
        # Confirm that the target VBA procedure really exists in this installed workbook.
        module = workbook.VBProject.VBComponents("modMasterToolbar").CodeModule
        code = str(module.Lines(1, module.CountOfLines))
        if "Public Sub GoToMaster()" not in code:
            raise RuntimeError("Installed workbook has no GoToMaster VBA procedure")

        # The original first-row buttons and their locations remain unchanged.
        # Use a separate second-row button directly below 'Previous'.
        left = float(back.Left)
        top = float(back.Top) + float(back.Height) + 6.0
        width = 92.0
        shape = ws.Shapes.AddShape(5, left, top, width, 24.0)
        shape.Name = NEW
        shape.OnAction = "GoToMaster"
        shape.Placement = 3
        shape.Visible = True
        shape.Fill.ForeColor.RGB = 15527148
        shape.Line.ForeColor.RGB = 10066329
        shape.Line.Weight = 1
        shape.TextFrame2.TextRange.Text = "← MASTER"
        shape.TextFrame2.TextRange.Font.Name = "Calibri"
        shape.TextFrame2.TextRange.Font.Size = 9
        shape.TextFrame2.TextRange.Font.Bold = True
        shape.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
        shape.TextFrame2.VerticalAnchor = 3
        if _action(shape) != "GoToMaster":
            raise RuntimeError("New shape has wrong OnAction")
        workbook.Save()
        status = 0
    except Exception as exc:
        print(f"INSTALL_SAFETY_STOP={type(exc).__name__}: {exc}")
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                status = 2
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                status = 2

    unchanged = digest(source) == source_sha
    print(f"DISPOSABLE_SOURCE_UNCHANGED={unchanged}")
    if not unchanged:
        status = 2
    if status != 0:
        if created_output and output.exists():
            try:
                output.unlink()
            except Exception:
                print("SAFETY_STOP=FAILED_OUTPUT_REQUIRES_MANUAL_QUARANTINE")
        return 2
    print("THERAPIST_MASTER_BUTTON_INSTALLED=YES")
    print("INSTALLER_SCOPE=ONE_NEW_SHAPE_NO_VBA_EDIT_NO_CELL_EDIT")
    print("NATIVE_READBACK_REQUIRED=YES")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    return install(args.source, args.output)


if __name__ == "__main__":
    raise SystemExit(main())
