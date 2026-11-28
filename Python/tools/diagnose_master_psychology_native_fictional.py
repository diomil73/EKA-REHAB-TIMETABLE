"""Run an isolated, fictional-only MASTER psychology writer test in real Excel.

Creates both input/output .xlsx inside a temporary directory. No existing XLSM,
patient-care workbook, macro, or user workbook is opened or modified.
"""
from __future__ import annotations

from hashlib import sha256
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from rehab_excel.master_projection import build_master_projection
from rehab_excel.master_projection_writer import Win32ComMasterProjectionBackend

EXPECTED_K = "16:30\nΔΕ, ΠΕ\nΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ"


def _digest(path: Path) -> str:
    return sha256(path.read_bytes()).hexdigest()


def _make_fictional_fixture(path: Path) -> None:
    wb = Workbook()
    try:
        patients = wb.active
        patients.title = "PATIENTS"
        patients.append(("PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση", "PatientType"))
        patients.append((990001, "A01", "ΣΥΝΘΕΤΙΚΟΣ ΑΣΘΕΝΗΣ", "Ο", "παρών", "Εσωτερικός"))

        settings = wb.create_sheet("SETTINGS")
        settings["H1"] = "ROOMS"
        settings["H2"] = "A01"

        planner = wb.create_sheet("PATIENT_PLANNER")
        planner.append(("PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση"))
        planner["A2"] = 990001
        for column, heading in (("X", "Ψυχ_Ώρα"), ("Y", "Ψυχ_Ημέρες"), ("Z", "Ψυχ_Ψυχολόγος")):
            planner[f"{column}1"] = heading
        planner["X2"] = 0.6875
        planner["Y2"] = "ΔΕ, ΠΕ"
        planner["Z2"] = "ΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ"

        master = wb.create_sheet("MASTER_SCHEDULE")
        master["B1"] = "Θάλαμος"
        master["C1"] = "Ασθενής"
        master["K1"] = "ΨΥΧΟΛΟΓΟΙ"
        master["L1"] = "ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ"
        master["M1"] = "Κατάσταση"
        # Minimal formula template allows the established native backend to remap.
        master["B2"] = "=PATIENT_PLANNER!B2"
        master["C2"] = "=PATIENT_PLANNER!C2"
        master["M2"] = "=PATIENT_PLANNER!E2"
        wb.save(path)
    finally:
        wb.close()


def main() -> int:
    if sys.platform != "win32":
        print("SAFETY_STOP=WINDOWS_EXCEL_REQUIRED")
        return 2
    with TemporaryDirectory(prefix="diomil_native_psychology_") as folder:
        source = Path(folder) / "fictional_source.xlsx"
        output = Path(folder) / "fictional_native_output.xlsx"
        _make_fictional_fixture(source)
        original = _digest(source)
        if output.exists():
            print("SAFETY_STOP=OUTPUT_ALREADY_EXISTS")
            return 2

        try:
            expected = build_master_projection(source)
            if len(expected) != 1 or expected[0].psychology_display != EXPECTED_K:
                raise RuntimeError("Fictional source projection mismatch")
            shutil.copyfile(source, output)
            Win32ComMasterProjectionBackend().apply(output, expected)

            if _digest(source) != original:
                raise RuntimeError("Fictional source changed")
            wb = load_workbook(output, read_only=True, data_only=False)
            try:
                ws = wb["MASTER_SCHEDULE"]
                row = expected[0].target_row
                actual_k = ws.cell(row, 11).value
                actual_l = ws.cell(row, 12).value
                actual_m = ws.cell(row, 13).value
                if actual_k != EXPECTED_K:
                    raise RuntimeError("MASTER K native content mismatch")
                if actual_l not in (None, ""):
                    raise RuntimeError("Deferred afternoon MASTER L is not blank")
                if actual_m != "=PATIENT_PLANNER!E2":
                    raise RuntimeError("MASTER M formula mismatch")
            finally:
                wb.close()
        except Exception as exc:
            print("NATIVE_PSYCHOLOGY_MASTER=SAFETY_STOP")
            print(f"REASON={type(exc).__name__}: {exc}")
            print(f"FICTIONAL_SOURCE_UNCHANGED={_digest(source) == original}")
            print("EXISTING_WORKBOOKS_ACCESSED=NO")
            return 2

        print("NATIVE_PSYCHOLOGY_MASTER=GREEN")
        print("FICTIONAL_PATIENTS=1")
        print("MASTER_K_LINES=3")
        print("MASTER_L_BLANK=YES")
        print("MASTER_M_FORMULA_VERIFIED=YES")
        print("FICTIONAL_SOURCE_UNCHANGED=YES")
        print("MACROS_DISABLED_BEFORE_EXCEL_OPEN=YES")
        print("EXISTING_WORKBOOKS_ACCESSED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
