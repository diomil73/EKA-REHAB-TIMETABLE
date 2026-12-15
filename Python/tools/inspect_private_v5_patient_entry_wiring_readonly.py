"""Identify the *installed* V5 patient-entry pathway without executing VBA.

Source identity is hash-pinned to the existing private Ledger-only V5.
Only fixed, non-private readiness categories are printed. This is NOT a
compile, write, clinical, transaction, or operational acceptance check.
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

# Known code entry points, not a component-name-only approval.
FORM_NAME = "frmNewPatient"
BRIDGE_NAME = "modPatientRegistrationBridge"
SCHEDULE_FORM = "frmPatientScheduling"
SCHEDULE_RUNTIME = "PatientProgramRuntime"
MASTER_RUNTIME = "PatientProgramMasterRender"


def classify_patient_path(components: dict[str, tuple[int, str]]) -> dict[str, str]:
    """Categorize source markers only; never grant permission to invoke them."""
    form = components.get(FORM_NAME)
    bridge = components.get(BRIDGE_NAME)
    schedule = components.get(SCHEDULE_FORM)
    runtime = components.get(SCHEDULE_RUNTIME)
    master = components.get(MASTER_RUNTIME)

    statuses = {
        "PATIENT_FORM": "MISSING",
        "PATIENT_REGISTRATION": "NOT_WIRED",
        "PATIENT_SCHEDULING": "NOT_WIRED",
        "REGISTRATION_BRIDGE": "MISSING",
    }

    if form is not None:
        form_type, source = form
        statuses["PATIENT_FORM"] = (
            "PRESENT" if form_type == 3 else "WRONG_COMPONENT_TYPE"
        )
        if form_type == 3:
            if "patientId = RegisterPatientInWorkbook(" in source:
                statuses["PATIENT_REGISTRATION"] = "WIRED_SOURCE_ONLY"
            elif "Τα στοιχεία είναι έτοιμα για αποστολή" in source:
                statuses["PATIENT_REGISTRATION"] = "PREVIEW_ONLY"
            else:
                statuses["PATIENT_REGISTRATION"] = "UNRECOGNIZED"
            if (
                statuses["PATIENT_REGISTRATION"] == "WIRED_SOURCE_ONLY"
                and "OpenPatientScheduling patientId" in source
                and schedule is not None and schedule[0] == 3
                and runtime is not None and runtime[0] == 1
                and master is not None and master[0] == 1
                and "SavePatientProgramAtomic" in schedule[1]
                and "Public Sub OpenPatientScheduling" in runtime[1]
            ):
                statuses["PATIENT_SCHEDULING"] = "WIRED_SOURCE_ONLY"

    # Expose only fixed, non-private causes of the incomplete connection.
    # This is still a static readback, not native execution or permission to write.
    statuses["REGISTRATION_TO_SCHEDULING"] = (
        "PRESENT" if form is not None and form[0] == 3
        and "OpenPatientScheduling patientId" in form[1] else "MISSING"
    )
    statuses["SCHEDULING_FORM_COMPONENT"] = (
        "MISSING" if schedule is None else
        "WRONG_COMPONENT_TYPE" if schedule[0] != 3 else
        "SAVE_HANDLER_PRESENT" if "SavePatientProgramAtomic" in schedule[1]
        else "SAVE_HANDLER_MISSING"
    )
    statuses["SCHEDULING_RUNTIME_COMPONENT"] = (
        "MISSING" if runtime is None else
        "WRONG_COMPONENT_TYPE" if runtime[0] != 1 else
        "ENTRYPOINT_PRESENT" if "Public Sub OpenPatientScheduling" in runtime[1]
        else "ENTRYPOINT_MISSING"
    )
    statuses["MASTER_RENDER_COMPONENT"] = (
        "MISSING" if master is None else
        "PRESENT" if master[0] == 1 else "WRONG_COMPONENT_TYPE"
    )

    if bridge is not None:
        component_type, source = bridge
        if component_type != 1:
            statuses["REGISTRATION_BRIDGE"] = "WRONG_COMPONENT_TYPE"
        elif (
            "Public Function RegisterPatientInWorkbook(" in source
            and "ThisWorkbook.Save" in source
            and "RefreshPlannerRow" in source
            and "RebuildMasterFast" in source
        ):
            statuses["REGISTRATION_BRIDGE"] = "PRESENT_EFFECTFUL"
        else:
            statuses["REGISTRATION_BRIDGE"] = "UNRECOGNIZED"

    return statuses


def read_component_sources(workbook) -> dict[str, tuple[int, str]]:
    """Read only allowlisted VBA components, with duplicate-name fail-closed."""
    wanted = {FORM_NAME, BRIDGE_NAME, SCHEDULE_FORM, SCHEDULE_RUNTIME, MASTER_RUNTIME}
    result = {}
    modules = workbook.VBProject.VBComponents
    count = int(modules.Count)
    if count < 0 or count > 1000:
        raise NavigationSafetyStop("vba_component_inventory_invalid")
    for index in range(1, count + 1):
        component = modules.Item(index)
        name = str(component.Name)
        if name not in wanted:
            continue
        if name in result:
            raise NavigationSafetyStop("duplicate_patient_entry_component")
        lines = int(component.CodeModule.CountOfLines)
        if not 0 <= lines <= 100000:
            raise NavigationSafetyStop("invalid_patient_entry_module_size")
        source = str(component.CodeModule.Lines(1, lines)) if lines else ""
        result[name] = (int(component.Type), source)
    return result


def inspect(source: Path, private_root: Path, *, excel_factory=None, output=print) -> int:
    if sys.platform != "win32" and excel_factory is None:
        raise NavigationSafetyStop("windows_excel_required")
    candidate = validate_private_candidate(source, private_root)
    before = sha(candidate)

    if excel_factory is None:
        import win32com.client  # type: ignore[import-not-found]
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = book = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 3
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.AskToUpdateLinks = False
        app.Visible = False
        book = app.Workbooks.Open(
            str(candidate), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(book.ReadOnly):
            raise NavigationSafetyStop("workbook_not_readonly")
        statuses = classify_patient_path(read_component_sources(book))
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
        raise NavigationSafetyStop("candidate_hash_changed")

    output("V5_PATIENT_ENTRY_SOURCE_INSPECTION=COMPLETE")
    for key, value in statuses.items():
        output(f"{key}={value}")
    ready = (
        statuses["PATIENT_FORM"] == "PRESENT"
        and statuses["PATIENT_REGISTRATION"] == "WIRED_SOURCE_ONLY"
        and statuses["REGISTRATION_BRIDGE"] == "PRESENT_EFFECTFUL"
        and statuses["PATIENT_SCHEDULING"] == "WIRED_SOURCE_ONLY"
    )
    output("INTEGRATED_SOURCE_MARKERS=" + ("PRESENT" if ready else "INCOMPLETE"))
    output("SOURCE_HASH_UNCHANGED=YES")
    output("WORKBOOK_SAVED=NO")
    output("MACROS_EXECUTED=NO")
    output("PATIENTS_REGISTERED=NO")
    output("OPERATIONAL_ACCEPTANCE=NO")
    output("PRIVACY_ACCEPTANCE=NO")
    return 0 if ready else 3


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        return inspect(args.source, args.private_root)
    except Exception as exc:
        reason = str(exc) if isinstance(exc, NavigationSafetyStop) else type(exc).__name__
        print("V5_PATIENT_ENTRY_SOURCE_INSPECTION=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("OPERATIONAL_ACCEPTANCE=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
