"""Self-contained fictional native DAILY_INPUT_APPLIED readback diagnostic.

Creates only a NEW macro-free synthetic .xlsm, with macros forcibly disabled
when independently reopened. Never reads or modifies an existing workbook.
"""
from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path
import sys

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "Python") not in sys.path:
    sys.path.insert(0, str(ROOT / "Python"))

from rehab_excel.daily_input_applied_archive import (  # noqa: E402
    APPLIED_SHEET, HEADERS, AppliedArchiveUpdate,
)
from rehab_excel.daily_input_applied_archive_native import (  # noqa: E402
    verify_applied_archive_native_readonly,
)
from rehab_excel.daily_input_day_switch import DailyInputDayDraft  # noqa: E402


class SyntheticArchiveNativeError(RuntimeError):
    pass


def run_synthetic_applied_archive(output_path: str | Path, *, excel_factory=None):
    """Build fictional isolated bytes, compare OOXML + independent Excel COM."""
    path = Path(output_path).resolve()
    if (path.suffix.casefold() != ".xlsm" or path.exists()
            or not path.parent.is_dir()
            or not path.name.startswith("DIOMIL_SYNTHETIC_APPLIED_ARCHIVE_")):
        raise SyntheticArchiveNativeError("Unused fictional .xlsm output required")
    planned = AppliedArchiveUpdate(
        (),
        (DailyInputDayDraft(
            date(2026, 12, 17),
            ((None, None, None, None, None, None),),
            ((None, None, None, None, None),),
        ),),
    )
    workbook = Workbook()
    try:
        workbook.active.title = "FICTIONAL_NO_PATIENTS"
        sheet = workbook.create_sheet(APPLIED_SHEET)
        for col, value in enumerate(HEADERS, 1):
            sheet.cell(1, col).value = value
        for row, values in enumerate(planned.expected_rows, 2):
            for col, value in enumerate(values, 1):
                sheet.cell(row, col).value = value
        sheet.protection.sheet = True
        sheet.sheet_state = "veryHidden"
        workbook.save(path)
    finally:
        workbook.close()
    # Do NOT clean up output on failure: it is the forensic evidence.
    return verify_applied_archive_native_readonly(
        path, expected_update=planned, excel_factory=excel_factory,
    )


def main(argv=None):
    parser = argparse.ArgumentParser(description="Fictional applied archive native readback")
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        result = run_synthetic_applied_archive(args.output)
    except Exception:
        print("SAFETY STOP: SYNTHETIC APPLIED ARCHIVE NATIVE CHECK FAILED")
        print("PRESERVE_CREATED_OUTPUT=YES")
        print("PRODUCTION_APPLY_INVOKED=NO")
        return 2
    print("SYNTHETIC_APPLIED_ARCHIVE_NATIVE=GREEN")
    print("ARCHIVE_DATES=" + str(result.archive_dates))
    print("ARCHIVE_ROWS=" + str(result.archive_rows))
    print("WORKBOOK_READONLY_VERIFICATION=GREEN")
    print("PRODUCTION_APPLY_INVOKED=NO")
    print("OPERATION_LEVEL_ROLLBACK=NOT_TESTED")
    print("PHASE_ATTESTATION=NOT_AUTHORIZED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
