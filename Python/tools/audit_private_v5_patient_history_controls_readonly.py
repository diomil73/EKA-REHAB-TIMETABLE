"""Read-only inventory of six private V5 patient-history report controls.

Reports only fixed, known shape labels and boolean binding results. Never
reads clinical cells, invokes VBA, clicks buttons or writes a workbook.
A binding PASS is not a functional UI, patient-data or role authorization.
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

SHEET = "PATIENT_HISTORY_REPORT"
CONTROLS = (
    ("Daily", "ShowPatientHistoryDaily"),
    ("Weekly", "ShowPatientHistoryWeekly"),
    ("Monthly", "ShowPatientHistoryMonthly"),
    ("Overall", "ShowPatientHistoryOverall"),
    ("Back", "ToolbarTherapistDaily"),
    ("PersonChart", "ShowSelectedPatientChart"),
)


def binding_matches(value: str, expected: str, workbook_name: str) -> bool:
    """Reject external-workbook-qualified OnAction despite matching macro."""
    raw = value.strip()
    if "!" not in raw:
        return raw == expected
    qualifier, macro = raw.rsplit("!", 1)
    if macro.strip() != expected:
        return False
    qualifier = qualifier.strip()
    if qualifier == "[0]":
        return True
    if qualifier.startswith("'") and qualifier.endswith("'"):
        qualifier = qualifier[1:-1]
    if qualifier.startswith("[") and qualifier.endswith("]"):
        qualifier = qualifier[1:-1]
    return bool(workbook_name) and qualifier.casefold() == workbook_name.casefold()


def inspect_controls(sheet, workbook_name: str) -> dict[str, bool]:
    """Never infer absent controls from a COM error as a valid empty shape."""
    outcome = {}
    for suffix, macro in CONTROLS:
        try:
            shape = sheet.Shapes("ekaPatientHistory_" + suffix)
            outcome[suffix] = (
                int(shape.Visible) != 0
                and binding_matches(str(shape.OnAction), macro, workbook_name)
            )
        except Exception:
            outcome[suffix] = False
    return outcome


def audit(source: Path, private_root: Path, *, excel_factory=None) -> int:
    if sys.platform != "win32" and excel_factory is None:
        raise NavigationSafetyStop("windows_excel_required")
    candidate = validate_private_candidate(source, private_root)
    before = sha(candidate)

    if excel_factory is None:
        import win32com.client  # type: ignore[import-not-found]
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = book = None
    outcome = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 3
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.Visible = False
        app.AskToUpdateLinks = False
        book = app.Workbooks.Open(
            str(candidate), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(book.ReadOnly):
            raise NavigationSafetyStop("workbook_not_readonly")
        ws = book.Worksheets(SHEET)
        outcome = inspect_controls(ws, str(book.Name))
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

    if sha(candidate) != before:
        raise NavigationSafetyStop("private_candidate_hash_changed")
    assert outcome is not None
    print("V5_PATIENT_HISTORY_CONTROLS_READONLY=COMPLETE")
    for suffix, _ in CONTROLS:
        print("PATIENT_HISTORY_" + suffix.upper() + "_BINDING=" +
              ("GREEN" if outcome[suffix] else "MISMATCH"))
    print("CANDIDATE_SHA256_UNCHANGED=YES")
    print("WORKBOOK_SAVED=NO")
    print("MACROS_EXECUTED=NO")
    print("JOURNAL_INTEGRATION_ATTEMPTED=NO")
    print("PRIVACY_ACCEPTANCE=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    if not all(outcome.values()):
        print("V5_PATIENT_HISTORY_CONTROLS=SAFETY_STOP")
        return 2
    print("V5_PATIENT_HISTORY_CONTROLS=GREEN")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        return audit(args.source, args.private_root)
    except Exception as exc:
        # Fixed reason identifiers only: COM exception text can contain PHI.
        code = str(exc) if isinstance(exc, NavigationSafetyStop) else type(exc).__name__
        print("V5_PATIENT_HISTORY_CONTROLS=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
