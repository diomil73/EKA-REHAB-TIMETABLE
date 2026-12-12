"""Read-only private V5 navigation audit without UI clicking or macro execution.

Audit only known therapist-history navigation button contracts.  No UserForm
instantiation, no workbook Save, no VBA editing, no patient data output.
Separate from the blocked journal integration and clinical demo acceptance.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PRIVATE_ROOT_NAME = "DIOMIL_PRIVATE"
EXPECTED_LEDGER_CANDIDATE_SHA = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
HISTORY_SHEET = "THERAPIST_HISTORY_REPORT"
HISTORY_NAVIGATION = (
    ("ekaHistory_Back", "ToolbarTherapistDaily"),
    ("ekaHistory_Master", "GoToMaster"),
)


class NavigationSafetyStop(Exception):
    pass


def sha(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def validate_private_candidate(source: Path, private_root: Path) -> Path:
    root = private_root.resolve()
    target = source.resolve()
    if (root.name != PRIVATE_ROOT_NAME or not root.is_dir()
            or source.is_symlink() or not target.is_file()
            or target.suffix.casefold() != ".xlsm"
            or target.parent != root or REPO_ROOT in target.parents):
        raise NavigationSafetyStop("private_candidate_path_invalid")
    if sha(target) != EXPECTED_LEDGER_CANDIDATE_SHA:
        raise NavigationSafetyStop("ledger_candidate_hash_mismatch")
    return target


def normalized_action(value: str) -> str:
    """Strip only the workbook qualification, never normalize VBA procedure identity."""
    text = value.strip()
    if "!" in text:
        text = text.rsplit("!", 1)[-1]
    return text.strip().strip("'").strip()


def inspect_navigation_shapes(sheet) -> dict[str, bool]:
    """Fail closed for either missing/hidden/miswired known history control."""
    results = {}
    for shape_name, expected_action in HISTORY_NAVIGATION:
        try:
            shape = sheet.Shapes(shape_name)
            action = normalized_action(str(shape.OnAction))
            visible = int(shape.Visible) != 0
            results[shape_name] = action == expected_action and visible
        except Exception:
            results[shape_name] = False
    return results


def audit(source: Path, private_root: Path) -> int:
    if sys.platform != "win32":
        raise NavigationSafetyStop("windows_excel_required")
    candidate = validate_private_candidate(source, private_root)
    original_hash = sha(candidate)
    import win32com.client  # type: ignore[import-not-found]

    excel = workbook = None
    outcome = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.Visible = False
        workbook = excel.Workbooks.Open(
            str(candidate), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise NavigationSafetyStop("workbook_not_readonly")
        ws = workbook.Worksheets(HISTORY_SHEET)
        outcome = inspect_navigation_shapes(ws)
    finally:
        if workbook is not None:
            try: workbook.Close(SaveChanges=False)
            except Exception:
                raise NavigationSafetyStop("workbook_close_failed") from None
        if excel is not None:
            try: excel.Quit()
            except Exception:
                raise NavigationSafetyStop("excel_quit_failed") from None
    if sha(candidate) != original_hash:
        raise NavigationSafetyStop("candidate_hash_changed")
    assert outcome is not None
    print("V5_PRIVATE_NAVIGATION_READONLY=COMPLETE")
    for shape_name, _ in HISTORY_NAVIGATION:
        print(f"{shape_name.upper()}_BINDING={'GREEN' if outcome[shape_name] else 'MISMATCH'}")
    print("SOURCE_HASH_UNCHANGED=YES")
    print("WORKBOOK_SAVED=NO")
    print("MACROS_EXECUTED=NO")
    print("JOURNAL_INTEGRATION_ATTEMPTED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    print("PRIVACY_ACCEPTANCE=NO")
    if not all(outcome.values()):
        print("V5_PRIVATE_NAVIGATION=SAFETY_STOP")
        return 2
    print("V5_PRIVATE_NAVIGATION=GREEN")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        return audit(args.source, args.private_root)
    except Exception as exc:
        # Never output private source, paths or VBA/COM exception messages.
        code = str(exc) if isinstance(exc, NavigationSafetyStop) else type(exc).__name__
        print("V5_PRIVATE_NAVIGATION=SAFETY_STOP")
        print("REASON_CODE=" + code)
        print("OPERATIONAL_ACCEPTANCE=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
