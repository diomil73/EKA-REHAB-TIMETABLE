"""One real VBA registration followed by grouped therapy Save in a NEW fictional XLSM.

The operator's private V5, all real patients and existing synthetic files are
excluded by construction. Reuses the already GREEN fictional registration
runner and the existing PatientProgramTransaction VBA. No UI click or
THERAPIST_DAILY write is claimed. The patient-program integration remains
synthetic until Windows Excel and independent disk readback succeed.
"""
from __future__ import annotations

import argparse
from datetime import datetime, time
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from openpyxl import load_workbook

from tools.build_synthetic_patient_entry_scheduling_native import (
    SyntheticAssemblyStop, validate_output,
)
from tools.diagnose_synthetic_patient_registration_native import (
    run as register_fictional_patient, assert_fictional_registered,
    TEST_PATIENT, TEST_DOCTOR, TOKEN,
    _is_expected_fictional_patient_id,
    _close_readonly_workbook,
)
from rehab_excel.patient_program_transaction_vba import (
    install_patient_program_transaction_module,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME,
)


def fictional_therapy_response(patient_id: str = "1") -> str:
    """Existing native grouped-response contract, two weekdays one clock."""
    if patient_id != "1":
        raise SyntheticAssemblyStop("unexpected_fictional_patient_id")
    return "\n".join((
        "OK\t1",
        "SLOT\t1\tΦΘ\tΔΕ\t09:00\tFictional Therapist\tF2",
        "SLOT\t1\tΦΘ\tΤΕ\t09:00\tFictional Therapist\tF2",
    ))


def _clock(value) -> str:
    if isinstance(value, (time, datetime)):
        return value.strftime("%H:%M")
    if isinstance(value, (int, float)) and 0 <= value < 1:
        minutes = round(value * 1440)
        return f"{minutes // 60:02d}:{minutes % 60:02d}"
    return str(value)


def assert_fictional_weekly_saved(path: Path) -> None:
    assert_fictional_registered(path)
    wb = load_workbook(path, read_only=True, keep_vba=True, data_only=False)
    try:
        if wb["_DIOMIL_SYNTHETIC_PROVENANCE"]["A1"].value != TOKEN:
            raise SyntheticAssemblyStop("fictional_provenance_changed_after_save")
        weekly = wb["PROGRAM_WEEKLY_SLOTS"]
        actual = [
            (str(row[0]), str(row[1]), str(row[2]), _clock(row[3]),
             str(row[4]), str(row[5]))
            for row in weekly.iter_rows(min_row=2, max_col=6, values_only=True)
            if row[0] is not None
        ]
        expected = [
            ("1", "ΦΘ", "ΔΕ", "09:00", "Fictional Therapist", "F2"),
            ("1", "ΦΘ", "ΤΕ", "09:00", "Fictional Therapist", "F2"),
        ]
        if actual != expected:
            raise SyntheticAssemblyStop("fictional_weekly_disk_readback_mismatch")
        planner = wb["PATIENT_PLANNER"]
        if _clock(planner["F2"].value) != "09:00":
            raise SyntheticAssemblyStop("fictional_planner_time_mismatch")
        if str(planner["G2"].value).casefold() not in ("δε-τε", "δέ-τέ", "δε-τε"):
            # Excel's approved weekly pattern uses Greek abbreviated days.
            raise SyntheticAssemblyStop("fictional_planner_days_mismatch")
        if planner["H2"].value != "Fictional Therapist":
            raise SyntheticAssemblyStop("fictional_planner_provider_mismatch")
        master = wb["MASTER_SCHEDULE"]
        actual_display = str(master["D3"].value or "").replace("\r\n", "\n").replace("\r", "\n")
        if actual_display != "09:00\nΔε-Τε\nFictional Therapist":
            raise SyntheticAssemblyStop("fictional_master_program_mismatch")
        if master["C3"].value != TEST_PATIENT + "\n" + ("─" * 24) + "\n" + TEST_DOCTOR:
            raise SyntheticAssemblyStop("fictional_master_identity_changed")
    finally:
        _close_readonly_workbook(wb)


def save_fictional_therapy(path: Path, *, excel_factory=None) -> None:
    # Check that precisely the one known fictional patient was registered by
    # our runner, not an arbitrary workbook that happened to share a filename.
    assert_fictional_registered(path)
    if excel_factory is None:
        if sys.platform != "win32":
            raise SyntheticAssemblyStop("windows_excel_required")
        import win32com.client  # type: ignore[import-not-found]
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = book = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 1  # source-created fictional workbook only
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.ScreenUpdating = False
        app.Visible = False
        book = app.Workbooks.Open(
            str(path), UpdateLinks=0, ReadOnly=False,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if bool(book.ReadOnly):
            raise SyntheticAssemblyStop("fictional_program_readonly")
        marker = book.Worksheets("_DIOMIL_SYNTHETIC_PROVENANCE")
        if str(marker.Range("A1").Value2) != TOKEN:
            raise SyntheticAssemblyStop("fictional_native_provenance_invalid")
        patient = book.Worksheets("PATIENTS")
        native_patient_id = patient.Range("A2").Value2
        print("NATIVE_PATIENT_ID_VALUE2=" + repr(native_patient_id))
        print("NATIVE_PATIENT_ID_TYPE=" + type(native_patient_id).__name__)
        if not _is_expected_fictional_patient_id(native_patient_id):
            raise SyntheticAssemblyStop("fictional_native_patient_missing")
        if str(patient.Range("C2").Value2).strip() != TEST_PATIENT:
            raise SyntheticAssemblyStop("fictional_native_patient_wrong")

        install_patient_program_transaction_module(book.VBProject)
        module = book.VBProject.VBComponents(PATIENT_PROGRAM_TRANSACTION_MODULE_NAME)
        if "Public Sub PersistGroupedPatientProgram" not in str(
            module.CodeModule.Lines(1, module.CodeModule.CountOfLines)
        ):
            raise SyntheticAssemblyStop("fictional_transaction_module_missing")
        book.Save()
        app.Run(
            f"'{book.Name}'!PersistGroupedPatientProgram",
            "1", fictional_therapy_response(),
        )
        if not bool(book.Saved):
            raise SyntheticAssemblyStop("fictional_transaction_not_saved")
        book.Close(SaveChanges=False)
        book = None
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if app is not None:
                app.Quit()
    assert_fictional_weekly_saved(path)


def run(output: Path, *, register=register_fictional_patient, excel_factory=None) -> int:
    path = validate_output(output)  # refuses existing output/private directory
    if register(path) != 0:
        raise SyntheticAssemblyStop("fictional_registration_stage_not_green")
    save_fictional_therapy(path, excel_factory=excel_factory)
    print("SYNTHETIC_PATIENT_PROGRAM_NATIVE=GREEN")
    print("FICTIONAL_REGISTRATION_THEN_WEEKLY_SAVE=GREEN")
    print("FICTIONAL_WEEKLY_ROWS=2")
    print("PLANNER_AND_MASTER_DISK_READBACK=GREEN")
    print("PRIVATE_WORKBOOKS_OPENED=NO")
    print("REAL_PATIENTS_REGISTERED=NO")
    print("FORM_SAVE_BUTTON_CLICKED=NO")
    print("THERAPIST_DAILY_PROJECTION_VERIFIED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        return run(args.output)
    except Exception as exc:
        reason = str(exc) if isinstance(exc, SyntheticAssemblyStop) else type(exc).__name__
        print("SYNTHETIC_PATIENT_PROGRAM_NATIVE=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("PRIVATE_WORKBOOKS_OPENED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
