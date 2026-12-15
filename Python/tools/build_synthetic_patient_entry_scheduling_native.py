"""Assemble the EXISTING patient-entry and scheduling VBA in a fresh fictional XLSM.

Never accepts a source XLSM, private workbook path or clinical data. This
is a native installation/readback *assembly* exercise, NOT a patient-write
or operational acceptance. The initial workbook is built from scratch.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[2]
PYTHON = ROOT / "Python"
if str(PYTHON) not in sys.path:
    sys.path.insert(0, str(PYTHON))

from openpyxl import Workbook

from rehab_excel.patient_registration_form_vba import install_patient_form, PATIENT_FORM_NAME
from rehab_excel.patient_registration_scheduling_slice import _scheduling_form_code
from rehab_excel.patient_registration_vertical_slice import _vertical_module_code
from rehab_excel.patient_registration_bridge_vba import BRIDGE_MODULE_NAME
from rehab_excel.patient_program_form_vba import (
    install_patient_program_ui, PATIENT_PROGRAM_FORM_NAME,
    PATIENT_PROGRAM_MODULE_NAME,
)
from rehab_excel.patient_program_master_render_vba import (
    install_patient_program_master_render_module, MASTER_RENDER_MODULE_NAME,
)


class SyntheticAssemblyStop(RuntimeError):
    pass


# Restrict every output to newly created repo-owned synthetic previews.
# Caller cannot select an unrelated private directory or an existing file.
ALLOWED_ROOT = (ROOT / "Excel" / "previews").resolve()
OUTPUT_PREFIX = "DIOMIL_SYNTHETIC_PATIENT_ENTRY_"


def validate_output(output: Path) -> Path:
    target = output.resolve()
    if (
        target.parent != ALLOWED_ROOT
        or not target.name.startswith(OUTPUT_PREFIX)
        or not target.name.lower().endswith(".xlsm")
        or target.exists()
        or output.is_symlink()
    ):
        raise SyntheticAssemblyStop("unsafe_or_existing_synthetic_output")
    return target


def create_fictional_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "SETTINGS"
    ws.append(["THERAPISTS_FTH", None, None, None, None, "STATUS", None, "ROOM"])
    ws.append(["Fictional Therapist", None, None, None, None, "Παρόν", None, "TEST-ROOM"])
    patients = wb.create_sheet("PATIENTS")
    patients.append(["PatientID", "Room", "Name", "Μολυσματικός", "Status",
                     "PatientType", "HospitalMRN", "ResponsibleDoctor"])
    planner = wb.create_sheet("PATIENT_PLANNER")
    planner.append([
        "PatientID", "Room", "Name", "Μολυσματικός", "Status",
        "ΦΘ_Ώρα", "ΦΘ_Ημέρες", "ΦΘ_Θεραπευτής",
        "Ρομποτικό_Ώρα", "Ρομποτικό_Ημέρες", "Ρομποτικό_Θεραπευτής",
        "Ανακλινόμενο_Ώρα", "Ανακλινόμενο_Ημέρες",
        "Πισίνα_Ώρα", "Πισίνα_Ημέρες",
        "Εργο_Ώρα", "Εργο_Ημέρες", "Εργο_Θεραπευτής",
        "Λογο_Ώρα", "Λογο_Ημέρες", "Λογο_Θεραπευτής",
        "ΕΦΑ_Ώρα", "ΕΦΑ_Ημέρες", "Ψυχ_Ώρα",
        "Ψυχ_Ημέρες", "Ψυχ_Ψυχολόγος",
    ])
    weekly = wb.create_sheet("PROGRAM_WEEKLY_SLOTS")
    weekly.append(["PatientID", "Treatment", "Weekday", "StartTime", "Therapist", "SourceCell"])
    master = wb.create_sheet("MASTER_SCHEDULE")
    master.append([
        None, "Θάλαμος", "Ασθενής", "ΦΥΣΙΚΟΘΕΡΑΠΕΙΑ",
        "ΡΟΜΠΟΤΙΚΟ", "ΠΙΣΙΝΑ", "ΑΝΑΚΛΙΝΟΜΕΝΟ",
        "ΕΡΓΟΘΕΡΑΠΕΙΑ", "ΛΟΓΟΘΕΡΑΠΕΙΑ",
        "ΕΦΑ", "ΨΥΧΟΛΟΓΟΙ", "ΑΠΟΓΕΥΜΑ", "Κατάσταση",
    ])
    wb.create_sheet("THERAPIST_DAILY")
    provenance = wb.create_sheet("_DIOMIL_SYNTHETIC_PROVENANCE")
    provenance["A1"] = "DIOMIL_FICTIONAL_PATIENT_ENTRY_TEST_ONLY"
    provenance["B1"] = "NO_CLINICAL_SOURCE"
    provenance.sheet_state = "veryHidden"
    wb.save(path)
    wb.close()


def _set_code(component, source: str) -> None:
    module = component.CodeModule
    count = int(module.CountOfLines)
    if count:
        module.DeleteLines(1, count)
    module.AddFromString(source)


def install_existing_components(book) -> None:
    project = book.VBProject
    if int(project.Protection) != 0:
        raise SyntheticAssemblyStop("synthetic_vba_project_protected")
    components = project.VBComponents
    def position(control, left, top):
        control.Left = left
        control.Top = top

    # These are the already existing source generators; NO duplicate logic.
    install_patient_form(project, position_control=position)
    _set_code(components(PATIENT_FORM_NAME), _scheduling_form_code())
    bridge = components.Add(1)
    bridge.Name = BRIDGE_MODULE_NAME
    bridge.CodeModule.AddFromString(_vertical_module_code())
    install_patient_program_ui(project, position_control=position)
    install_patient_program_master_render_module(project)


def validate_installed_sources(book) -> None:
    from tools.inspect_private_v5_patient_entry_wiring_readonly import (
        read_component_sources, classify_patient_path,
    )
    status = classify_patient_path(read_component_sources(book))
    required = {
        "PATIENT_FORM": "PRESENT",
        "PATIENT_REGISTRATION": "WIRED_SOURCE_ONLY",
        "REGISTRATION_BRIDGE": "PRESENT_EFFECTFUL",
        "PATIENT_SCHEDULING": "WIRED_SOURCE_ONLY",
        "REGISTRATION_TO_SCHEDULING": "PRESENT",
        "SCHEDULING_FORM_COMPONENT": "SAVE_HANDLER_PRESENT",
        "SCHEDULING_RUNTIME_COMPONENT": "ENTRYPOINT_PRESENT",
        "MASTER_RENDER_COMPONENT": "PRESENT",
    }
    if status != required:
        raise SyntheticAssemblyStop("synthetic_component_source_contract_incomplete")
    form = book.VBProject.VBComponents(PATIENT_PROGRAM_FORM_NAME)
    for name in ("lstTreatments", "lstGroups", "cmdSaveProgram"):
        try:
            form.Designer.Controls(name)
        except Exception:
            raise SyntheticAssemblyStop("synthetic_scheduling_form_designer_incomplete") from None


def build(output: Path, *, excel_factory=None) -> int:
    if sys.platform != "win32" and excel_factory is None:
        raise SyntheticAssemblyStop("windows_excel_required")
    output = validate_output(output)
    if not ALLOWED_ROOT.is_dir():
        raise SyntheticAssemblyStop("synthetic_preview_directory_missing")
    if excel_factory is None:
        import win32com.client  # type: ignore[import-not-found]
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = book = None
    with tempfile.TemporaryDirectory(prefix="DIOMIL_SYNTHETIC_ENTRY_", dir=ALLOWED_ROOT) as folder:
        xlsx = Path(folder) / "fictional_only.xlsx"
        create_fictional_xlsx(xlsx)
        try:
            app = excel_factory()
            app.AutomationSecurity = 3
            app.EnableEvents = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            app.ScreenUpdating = False
            app.Visible = False
            book = app.Workbooks.Open(
                str(xlsx), UpdateLinks=0, ReadOnly=False,
                AddToMru=False, IgnoreReadOnlyRecommended=True,
            )
            if bool(book.ReadOnly):
                raise SyntheticAssemblyStop("synthetic_fixture_readonly")
            book.SaveAs(str(output), FileFormat=52)
            install_existing_components(book)
            validate_installed_sources(book)
            book.Save()
            book.Close(SaveChanges=False)
            book = None
            reopened = app.Workbooks.Open(
                str(output), UpdateLinks=0, ReadOnly=True,
                AddToMru=False, IgnoreReadOnlyRecommended=True,
            )
            book = reopened
            if not bool(book.ReadOnly):
                raise SyntheticAssemblyStop("synthetic_reopen_not_readonly")
            validate_installed_sources(book)
        finally:
            try:
                if book is not None:
                    book.Close(SaveChanges=False)
            finally:
                if app is not None:
                    app.Quit()
    print("SYNTHETIC_PATIENT_ENTRY_SCHEDULING_ASSEMBLY=GREEN")
    print("FRESH_FICTIONAL_WORKBOOK=YES")
    print("COMPONENT_SOURCE_AND_DESIGNER_READBACK=GREEN")
    print("NATIVE_SAVE_CLOSE_REOPEN=GREEN")
    print("EXISTING_PRIVATE_WORKBOOKS_OPENED=NO")
    print("CLINICAL_PATIENTS_REGISTERED=NO")
    print("MACROS_EXECUTED=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        return build(args.output)
    except Exception as exc:
        # Never echo any paths, source, PII or COM exception messages.
        reason = str(exc) if isinstance(exc, SyntheticAssemblyStop) else type(exc).__name__
        print("SYNTHETIC_PATIENT_ENTRY_SCHEDULING_ASSEMBLY=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
