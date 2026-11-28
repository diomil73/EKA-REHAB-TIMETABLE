"""Read-only native inventory of therapist history navigation in a disposable XLSM.

No macros run, no workbook Save, no VBProject edits, no patient values printed.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
ALLOWED = (ROOT / "Excel" / "previews").resolve()
SHEET = "THERAPIST_HISTORY_REPORT"
SHAPES = {
    "ekaHistory_Back": "ToolbarTherapistDaily",
    "ekaHistory_Master": "GoToMaster",
}


def digest(path: Path) -> str:
    h = sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def inspect(path: Path, require_master: bool = False) -> int:
    target = path.resolve()
    if sys.platform != "win32":
        print("SAFETY_STOP=WINDOWS_EXCEL_REQUIRED")
        return 2
    if not target.is_relative_to(ALLOWED) or not target.is_file() or target.suffix.lower() != ".xlsm":
        print("SAFETY_STOP=DISPOSABLE_XLSM_ONLY")
        return 2
    original = digest(target)
    excel = None
    workbook = None
    verdict = 2
    try:
        import win32com.client  # type: ignore[import-not-found]
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        excel.Visible = False
        workbook = excel.Workbooks.Open(
            str(target), UpdateLinks=0, ReadOnly=True,
            IgnoreReadOnlyRecommended=True, AddToMru=False,
        )
        if not bool(workbook.ReadOnly):
            raise RuntimeError("Workbook was not opened read-only")
        ws = workbook.Worksheets(SHEET)
        print("THERAPIST_HISTORY_NAVIGATION_READONLY=YES")
        print(f"DRAWING_OBJECTS_PROTECTED={bool(ws.ProtectDrawingObjects)}")
        for name, expected_action in SHAPES.items():
            try:
                shape = ws.Shapes(name)
            except Exception:
                print(f"{name}=MISSING")
                if name == "ekaHistory_Back" or require_master:
                    raise RuntimeError("Existing back button missing")
                continue
            action = str(shape.OnAction).split("!")[-1].strip("'")
            visible = bool(shape.Visible)
            print(f"{name}=PRESENT")
            print(f"{name}_ACTION_OK={action == expected_action}")
            print(f"{name}_VISIBLE={visible}")
            print(f"{name}_LEFT={round(float(shape.Left), 1)}")
            print(f"{name}_TOP={round(float(shape.Top), 1)}")
            if action != expected_action or not visible:
                raise RuntimeError(f"Navigation binding/visibility invalid for {name}")
        verdict = 0
    except Exception as exc:
        print(f"THERAPIST_HISTORY_NAVIGATION=SAFETY_STOP ({type(exc).__name__})")
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                verdict = 2
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                verdict = 2
    unchanged = digest(target) == original
    print(f"DISPOSABLE_SOURCE_UNCHANGED={unchanged}")
    print("MACROS_DISABLED_NO_SAVE=YES")
    return verdict if unchanged else 2


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--require-master", action="store_true", help="Fail if direct MASTER button is missing")
    args = parser.parse_args()
    return inspect(args.source, require_master=args.require_master)


if __name__ == "__main__":
    raise SystemExit(main())
