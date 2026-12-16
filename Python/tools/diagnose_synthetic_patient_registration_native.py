"""ONE fictional patient registration through the existing VBA bridge, disk readback.

No private XLSM is accepted or opened. The workbook is generated FROM
SCRATCH by build_synthetic_patient_entry_scheduling_native, and its exact
synthetic provenance and empty registry are checked before macro execution.
Only that new, fictional workbook can be opened with macros enabled.
This does not test a real UserForm click, scheduling Save or operational use.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from openpyxl import load_workbook
from tools.build_synthetic_patient_entry_scheduling_native import (
    SyntheticAssemblyStop, build, validate_output,
)

TOKEN = "DIOMIL_FICTIONAL_PATIENT_ENTRY_TEST_ONLY"
TEST_PATIENT = "Fictional Test Patient"
TEST_DOCTOR = "Fictional Doctor"


def _is_expected_fictional_patient_id(value) -> bool:
    if isinstance(value, bool) or value is None:
        return False
    try:
        return float(value) == 1.0
    except (TypeError, ValueError, OverflowError):
        return False


def _close_readonly_workbook(wb) -> None:
    archive = getattr(wb, "vba_archive", None)
    try:
        wb.close()
    finally:
        if archive is not None:
            archive.close()



def assert_fictional_empty(path: Path) -> None:
    wb = load_workbook(path, read_only=True, keep_vba=True, data_only=False)
    try:
        if "_DIOMIL_SYNTHETIC_PROVENANCE" not in wb.sheetnames:
            raise SyntheticAssemblyStop("missing_fictional_provenance")
        marker = wb["_DIOMIL_SYNTHETIC_PROVENANCE"]
        if (marker["A1"].value != TOKEN or marker["B1"].value != "NO_CLINICAL_SOURCE"
                or marker.sheet_state != "veryHidden"):
            raise SyntheticAssemblyStop("invalid_fictional_provenance")
        required = ("PATIENTS", "PATIENT_PLANNER", "MASTER_SCHEDULE")
        if any(name not in wb.sheetnames for name in required):
            raise SyntheticAssemblyStop("missing_fictional_sheets")
        if wb["PATIENTS"].max_row != 1 or wb["PATIENT_PLANNER"].max_row != 1:
            raise SyntheticAssemblyStop("nonempty_fictional_patient_registry")
    finally:
        _close_readonly_workbook(wb)


def assert_fictional_registered(path: Path) -> None:
    wb = load_workbook(path, read_only=True, keep_vba=True, data_only=False)
    try:
        ws = wb["PATIENTS"]
        if ws.max_row != 2:
            raise SyntheticAssemblyStop("registered_patient_row_count_mismatch")
        headers = [str(x.value or "") for x in ws[1]]
        patient = [x.value for x in ws[2]]
        expected = {
            "PatientID": "1",
            "Room": "A01",
            "Name": TEST_PATIENT,
            "Μολυσματικός": None,
            "Status": "Παρόν",
            "PatientType": "Εσωτερικός",
            "HospitalMRN": "SYNTH-MRN-01",
            "ResponsibleDoctor": TEST_DOCTOR,
        }
        for field, value in expected.items():
            if field not in headers:
                raise SyntheticAssemblyStop("registered_patient_header_mismatch")
            actual = patient[headers.index(field)]
            if field == "PatientID":
                actual = str(actual)
            if actual != value:
                raise SyntheticAssemblyStop("registered_patient_fact_mismatch")
        planner = wb["PATIENT_PLANNER"]
        for col in ("A", "B", "C", "D", "E"):
            value = planner[f"{col}2"].value
            if not isinstance(value, str) or not value.startswith("=IF(PATIENTS!"):
                raise SyntheticAssemblyStop("registered_planner_formula_missing")
        master = wb["MASTER_SCHEDULE"]
        identity = TEST_PATIENT + "\n" + ("─" * 24) + "\n" + TEST_DOCTOR
        if master["C2"].value != identity and master["C3"].value != identity:
            raise SyntheticAssemblyStop("registered_master_identity_missing")
    finally:
        _close_readonly_workbook(wb)


def execute_one_registration(path: Path, *, excel_factory=None) -> None:
    # Never permit a caller-supplied workbook. This function is invoked only
    # immediately after build() with our new, freshly verified synthetic file.
    assert_fictional_empty(path)
    if excel_factory is None:
        if sys.platform != "win32":
            raise SyntheticAssemblyStop("windows_excel_required")
        import win32com.client  # type: ignore[import-not-found]
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = book = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 1  # only this source-created fictional file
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
            raise SyntheticAssemblyStop("fictional_book_readonly")
        # Validate in the Excel instance too, BEFORE enabling a VBA Run call.
        provenance = book.Worksheets("_DIOMIL_SYNTHETIC_PROVENANCE")
        if (str(provenance.Range("A1").Value2) != TOKEN
                or str(provenance.Range("B1").Value2) != "NO_CLINICAL_SOURCE"):
            raise SyntheticAssemblyStop("native_fictional_provenance_mismatch")
        if int(book.Worksheets("PATIENTS").Cells(
                book.Worksheets("PATIENTS").Rows.Count, 1
        ).End(-4162).Row) != 1:
            raise SyntheticAssemblyStop("native_fictional_patients_not_empty")

        patient_id = app.Run(
            f"'{book.Name}'!RegisterPatientInWorkbook",
            "Εσωτερικός", "SYNTH-MRN-01", TEST_PATIENT,
            "A01", False, TEST_DOCTOR, "Παρόν",
        )
        if str(patient_id).strip() != "1":
            raise SyntheticAssemblyStop("synthetic_registration_id_mismatch")
        book.Close(SaveChanges=False)  # VBA worker already Saves on success.
        book = None
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            if app is not None:
                app.Quit()
    assert_fictional_registered(path)


def run(output: Path, *, excel_factory=None, build_factory=build) -> int:
    path = validate_output(output)
    result = build_factory(path)
    if result != 0:
        raise SyntheticAssemblyStop("synthetic_assembly_not_green")
    execute_one_registration(path, excel_factory=excel_factory)
    print("SYNTHETIC_PATIENT_REGISTRATION_NATIVE=GREEN")
    print("FICTIONAL_PATIENT_REGISTERED=YES")
    print("FICTIONAL_REGISTRY_PLANNER_MASTER_DISK_READBACK=GREEN")
    print("SOURCE_WORKBOOK_ARGUMENT_ACCEPTED=NO")
    print("PRIVATE_WORKBOOKS_OPENED=NO")
    print("REAL_PATIENTS_REGISTERED=NO")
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
        print("SYNTHETIC_PATIENT_REGISTRATION_NATIVE=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("PRIVATE_WORKBOOKS_OPENED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
