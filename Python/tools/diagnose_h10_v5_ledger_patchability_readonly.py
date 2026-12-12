"""Read-only native Excel diagnostic of V5 DAILY INPUT / ledger integration.

Never writes a workbook or emits any VBA source or patient data.
A positive classification is NOT permission to install or enable transactions.
"""
from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from rehab_excel.daily_change_ledger_in_place_vba import (
    MODULE_NAME, VBA_CODE, patch_daily_input_for_ledger,
)
from tools.inspect_patient_program_vba_readback import canonical_source


def classify_daily_input_source(source: str) -> str:
    """Classify a source snapshot without applying any VBA changes."""
    normalized = canonical_source(source)
    if all(marker in normalized for marker in (
        "ValidateDailyChangePayload parts",
        "PersistDailyChangePayload parts",
        "RefreshDailyChangeLedgerView",
    )):
        return "ALREADY_LEDGER_INTEGRATED_NEEDS_IDENTITY_REVIEW"
    try:
        patch_daily_input_for_ledger(normalized)
    except (RuntimeError, ValueError):
        return "NOT_PATCHABLE_WITH_CURRENT_INSTALLER"
    return "PATCHABLE_DRY_RUN_ONLY"


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def inspect(path: Path) -> int:
    candidate = path.resolve()
    if (path.is_symlink() or not candidate.is_file()
            or candidate.suffix.casefold() != ".xlsm"
            or REPO_ROOT in candidate.parents):
        print("PATCHABILITY_DIAGNOSTIC=SAFETY_STOP")
        print("REASON=PRIVATE_XLSM_REQUIRED")
        return 2
    if sys.platform != "win32":
        print("PATCHABILITY_DIAGNOSTIC=SAFETY_STOP")
        print("REASON=WINDOWS_EXCEL_REQUIRED")
        return 2
    before = sha256_file(candidate)
    excel = workbook = None
    status = 2
    try:
        import win32com.client
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3
        workbook = excel.Workbooks.Open(
            str(candidate), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(workbook.ReadOnly):
            raise RuntimeError("NON_READONLY_OPEN")
        components = workbook.VBProject.VBComponents
        daily = components.Item("modDailyInputAction").CodeModule
        ledger = components.Item(MODULE_NAME).CodeModule
        daily_count = int(daily.CountOfLines)
        ledger_count = int(ledger.CountOfLines)
        daily_source = str(daily.Lines(1, daily_count)) if daily_count else ""
        ledger_source = str(ledger.Lines(1, ledger_count)) if ledger_count else ""
        classification = classify_daily_input_source(daily_source)
        matches = canonical_source(ledger_source) == canonical_source(VBA_CODE)
        print("PATCHABILITY_DIAGNOSTIC=COMPLETE")
        print("WORKBOOK_READONLY=YES")
        print("MACROS_DISABLED=YES")
        print("LEDGER_SOURCE_MATCH=" + ("YES" if matches else "NO"))
        print("DAILY_INPUT_STATE=" + classification)
        print("INSTALLATION_PERFORMED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        status = 0
    except Exception as exc:
        # Never output exception messages: COM errors can contain private paths.
        print("PATCHABILITY_DIAGNOSTIC=SAFETY_STOP")
        print("ERROR_CLASS=" + type(exc).__name__)
        status = 2
    finally:
        if workbook is not None:
            try: workbook.Close(SaveChanges=False)
            except Exception: pass
        if excel is not None:
            try: excel.Quit()
            except Exception: pass
    if sha256_file(candidate) != before:
        print("SOURCE_HASH_UNCHANGED=NO")
        return 3
    print("SOURCE_HASH_UNCHANGED=YES")
    return status


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--workbook", type=Path, required=True)
    return inspect(parser.parse_args().workbook)


if __name__ == "__main__":
    raise SystemExit(main())
