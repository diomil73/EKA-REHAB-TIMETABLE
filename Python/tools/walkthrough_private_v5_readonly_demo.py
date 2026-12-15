"""Operator-visible *read-only* V5 workbook walkthrough; never runs VBA.

This is a visual inspection of existing screens, not a functional app demo.
Only the hash-pinned private ledger candidate may be opened. Excel macros,
events and alerts are disabled. The script owns the new Excel instance, shows
three existing sheets in turn, then closes WITHOUT saving. No cell values,
patient data or workbook paths are printed. Never use as D18 acceptance.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

PYTHON_ROOT = Path(__file__).resolve().parents[1]
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from tools.audit_private_v5_ui_navigation_readonly import (
    NavigationSafetyStop, sha, validate_private_candidate,
)

VISIBLE_SHEETS = (
    ("MASTER", "MASTER_SCHEDULE"),
    ("PATIENT_HISTORY", "PATIENT_HISTORY_REPORT"),
    ("THERAPIST_HISTORY", "THERAPIST_HISTORY_REPORT"),
)


def walkthrough(
    source: Path,
    private_root: Path,
    *,
    excel_factory=None,
    pause=input,
    output=print,
) -> int:
    if sys.platform != "win32" and excel_factory is None:
        raise NavigationSafetyStop("windows_excel_required")
    candidate = validate_private_candidate(source, private_root)
    original_hash = sha(candidate)
    if excel_factory is None:
        import win32com.client  # type: ignore[import-not-found]
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = book = None
    status = 0
    try:
        app = excel_factory()
        app.AutomationSecurity = 3  # Force-disable macros before Open.
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.ScreenUpdating = True
        app.Visible = False
        book = app.Workbooks.Open(
            str(candidate), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(book.ReadOnly):
            raise NavigationSafetyStop("workbook_not_readonly")
        # Validate all target names before ever exposing a sheet.
        sheets = tuple(book.Worksheets(name) for _, name in VISIBLE_SHEETS)
        # Some protected/hidden sheets are not activatable. Do not unhide,
        # unprotect, copy, create, or save to force the walkthrough.
        app.Visible = True
        for (label, _), sheet in zip(VISIBLE_SHEETS, sheets):
            try:
                sheet.Activate()
            except Exception:
                output(f"{label}_DISPLAY=UNAVAILABLE")
                status = 2
                break
            output(f"{label}_DISPLAY=VISIBLE_READONLY")
            output("Inspect the existing screen in Excel; do NOT press buttons.")
            try:
                pause("Press Enter for next sheet (Ctrl+C to close safely): ")
            except (EOFError, KeyboardInterrupt):
                output("WALKTHROUGH_STOPPED_BY_OPERATOR=YES")
                break
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        except Exception:
            raise NavigationSafetyStop("workbook_close_failed") from None
        finally:
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                raise NavigationSafetyStop("excel_quit_failed") from None
    if sha(candidate) != original_hash:
        raise NavigationSafetyStop("candidate_hash_changed")
    output("SOURCE_HASH_UNCHANGED=YES")
    output("WORKBOOK_SAVED=NO")
    output("MACROS_EXECUTED=NO")
    output("JOURNAL_INTEGRATION_ATTEMPTED=NO")
    output("OPERATIONAL_ACCEPTANCE=NO")
    output("PRIVACY_ACCEPTANCE=NO")
    output("V5_READONLY_VISUAL_WALKTHROUGH=" + ("COMPLETE" if status == 0 else "PARTIAL"))
    return status


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        return walkthrough(args.source, args.private_root)
    except Exception as exc:
        # Never output private path/cell/COM error text.
        code = str(exc) if isinstance(exc, NavigationSafetyStop) else type(exc).__name__
        print("V5_READONLY_VISUAL_WALKTHROUGH=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("OPERATIONAL_ACCEPTANCE=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
