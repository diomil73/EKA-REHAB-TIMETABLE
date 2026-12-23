"""Start a persistent, editable fictional pilot from the accepted canonical build.

Release 01: existing patient registration and edit forms, MASTER / therapist
navigation, Save & Exit. No Daily Apply, grouped programme save, replacement
or finalization is enabled. No real data. The normal Excel security policy
is not changed; automated installation and checks are macro-disabled.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from rehab_excel.daily_input_phase_handoff import _Evidence
from rehab_excel.daily_input_full_rollback_audit import _read_journal
from rehab_excel.vba_source_equivalence import equivalent_vba_readback

SOURCE = "DIOMIL_SYNTHETIC_OPEN_DAY_20261219_200206_032/fictional-application.xlsm"
PREFIX = "DIOMIL_FUNCTIONAL_PILOT_"
MENU_ALLOWED = {"cmdPatient", "cmdEditPatient", "cmdClose"}
MASTER_ALLOWED = {"ToolbarRegistryManagement", "ToolbarTherapistDaily", "ExitApplication"}
THERAPIST_ALLOWED = {"GoToMaster", "ExitApplication"}
MARKER_SHEET = "_DIOMIL_SYNTHETIC_PROVENANCE"
TEST_NAME = "DEMO PILOT 01"
TEST_EDITED = "DEMO PILOT 01 UPDATED"
TEST_DOCTOR = "DEMO DOCTOR 01"
TEST_MRN = "DEMO-PILOT-01"
ROOM = "A01"


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


def digest(data):
    return sha256(data).hexdigest()


def read_source(previews):
    evidence = _Evidence(previews)
    data = evidence.read(SOURCE)
    validate_package(data)
    require(not _read_journal(BytesIO(data)), "Pilot source must have empty protected journal")
    evidence.unchanged()
    return evidence, data


def validate_package(data):
    with ZipFile(BytesIO(data)) as archive:
        members = archive.namelist()
        require(len(members) == len(set(members)) and "xl/vbaProject.bin" in members,
                "Expected complete macro-enabled package")
        require(not any(n.casefold().startswith(("xl/externallinks/", "xl/querytables/",
                                                "xl/embeddings/", "xl/macrosheets/",
                                                "xl/model/"))
                        or n.casefold() == "xl/connections.xml" for n in members),
                "External or embedded refresh resource refused")
    book = load_workbook(BytesIO(data), read_only=True, keep_vba=False, keep_links=False)
    try:
        require({MARKER_SHEET, "PATIENTS", "PATIENT_PLANNER", "MASTER_SCHEDULE",
                 "THERAPIST_DAILY", "DAILY_INPUT_JOURNAL"} <= set(book.sheetnames),
                "Required native pilot sheets missing")
        marker = book[MARKER_SHEET]
        require(marker["A1"].value == "DIOMIL_FICTIONAL_OPEN_DAY_V1"
                and marker["B1"].value == "NO_CLINICAL_SOURCE", "Fictional marker required")
    finally:
        book.close()


def restrict_menu(source, control_names):
    """Hide/disable nonreleased commands in this pilot only; preserve existing handlers."""
    text = source.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    names = {n for n in control_names if n.casefold().startswith("cmd")}
    require(all(re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", n) for n in names)
            and {n.casefold() for n in MENU_ALLOWED} <= {n.casefold() for n in names},
            "Unexpected registration menu controls")
    pattern = re.compile(r"(?im)^Private Sub UserForm_Initialize\(\)[ \t]*\n.*?^End Sub[ \t]*$", re.S)
    matches = list(pattern.finditer(text))
    require(len(matches) == 1, "Registration menu initialization not unique")
    body = matches[0].group()
    additions = ['    Me.Caption = "DIOMIL - FICTIONAL PILOT 01"']
    allow = {n.casefold() for n in MENU_ALLOWED}
    for name in sorted(names):
        if name.casefold() not in allow:
            additions.extend((f'    Me.Controls("{name}").Enabled = False',
                              f'    Me.Controls("{name}").Visible = False'))
    patched = re.sub(r"(?im)^End Sub[ \t]*$", "\n".join(additions) + "\nEnd Sub", body)
    return text[:matches[0].start()] + patched + text[matches[0].end():]


def allowed_action(action, allowed):
    name = str(action or "").rsplit("!", 1)[-1].strip("' ")
    return not name or name.casefold() in {v.casefold() for v in allowed}


def bind_pilot_action(action, allowed, workbook_name):
    """Return exact current-pilot macro binding or None for an unreleased action."""
    name = str(action or "").rsplit("!", 1)[-1].strip("' ")
    if not name:
        return ""
    matches = [macro for macro in allowed if name.casefold() == macro.casefold()]
    if not matches:
        return None
    require(re.fullmatch(PREFIX + r"[0-9a-f]{12}\.xlsm", workbook_name) is not None,
            "Unexpected active pilot workbook name")
    return "'" + workbook_name + "'!" + matches[0]


def verify_pilot_action(action, allowed, workbook_name):
    raw = str(action or "")
    if not raw:
        return True
    if raw.count("!") != 1:
        return False
    scope, macro = raw.split("!")
    if scope.startswith("'") and scope.endswith("'"):
        scope = scope[1:-1]
    return (scope.casefold() == workbook_name.casefold()
            and macro.casefold() in {item.casefold() for item in allowed})


def code_text(project, name):
    module = project.VBComponents(name).CodeModule
    return str(module.Lines(1, module.CountOfLines))


def procedure(source, name):
    text = source.replace("\r\n", "\n").replace("\r", "\n")
    pattern = re.compile(r"(?im)^Private Sub " + re.escape(name)
                         + r"\(\)[ \t]*\n.*?^End Sub[ \t]*$", re.S)
    matches = list(pattern.finditer(text))
    require(len(matches) == 1, "Expected exactly one " + name)
    return matches[0].group()


def approved_new_patient_form():
    from rehab_excel.patient_registration_form_vba import PATIENT_FORM_CODE
    from rehab_excel.patient_registration_vertical_slice import _vertical_form_code
    old = procedure(PATIENT_FORM_CODE, "cmdSave_Click")
    return PATIENT_FORM_CODE.replace(old, _vertical_form_code().strip(), 1)


def form_equivalent(expected, actual):
    """Allow only native line-margin formatting and outer blank lines.

    Preserve literal content and all non-margin code, including continuation
    boundaries, internal spaces and comments. The approved handler is installed
    explicitly, never accepted on the basis of an old mismatching source.
    """
    def normalize(source):
        lines = source.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        return "\n".join(line.strip() for line in lines).strip("\n")
    return equivalent_vba_readback(normalize(expected), normalize(actual))


def install_approved_new_patient_form(project, evidence_path):
    """Replace only the new-patient code in the isolated pilot, retain evidence."""
    component = project.VBComponents("frmNewPatient")
    expected = approved_new_patient_form()
    old = code_text(project, "frmNewPatient")
    # Existing designer must carry the known approved controls, with no unknown
    # command buttons. Reuse it rather than reconstructing controls or layout.
    required = {"lblTitle", "lblPatientType", "cboPatientType", "lblPatientID",
                "txtPatientID", "lblHospitalMRN", "txtHospitalMRN", "lblDisplayName",
                "txtDisplayName", "lblResponsibleDoctor", "txtResponsibleDoctor",
                "lblRoom", "cboRoom", "lblInfectious", "chkInfectious", "lblStatus",
                "cboStatus", "lblInfo", "lblRequired", "cmdCancel", "cmdSave"}
    controls = component.Designer.Controls
    require(int(controls.Count) == len(required),
            "Unexpected new-patient form designer; no automatic replacement")
    for name in required:
        require(str(controls(name).Name).casefold() == name.casefold(),
                "Required new-patient designer control missing")
    record = {"old_form_source": old, "approved_form_source": expected,
              "old_sha256": digest(old.encode("utf-8")),
              "approved_sha256": digest(expected.encode("utf-8"))}
    with evidence_path.open("x", encoding="utf-8") as stream:
        json.dump(record, stream, ensure_ascii=False, indent=2)
    print("ORIGINAL_NEW_PATIENT_SOURCE_PRESERVED=" + str(evidence_path), flush=True)
    module = component.CodeModule
    module.DeleteLines(1, module.CountOfLines)
    module.AddFromString(expected)
    require(form_equivalent(expected, code_text(project, "frmNewPatient")),
            "Approved new-patient form failed native code readback")
    print("APPROVED_NEW_PATIENT_FORM_REINSTALLED=GREEN", flush=True)


def pilot_edit_source(source):
    """Existing write remains identical; defer only its unfinished scheduling form launch."""
    old = procedure(source, "cmdSave_Click")
    marker = '    MsgBox "Οι αλλαγές αποθηκεύτηκαν επιτυχώς."'
    index = old.find(marker)
    require(index > 0 and "UpdatePatientInWorkbook" in old[:index]
            and "OpenPatientScheduling patientId" in old[index:],
            "Unexpected edit flow continuation")
    tail = r'''    On Error Resume Next
    Unload frmRegistrationMenu
    On Error GoTo SaveError
    Unload Me
    GoToMaster
    MsgBox "Οι αλλαγές αποθηκεύτηκαν επιτυχώς.", vbInformation, "Επεξεργασία ασθενή"
    Exit Sub

SaveError:
    MsgBox "Η ενημέρωση δεν ολοκληρώθηκε: " & Err.Description, vbCritical, "Επεξεργασία ασθενή"
End Sub'''
    return source.replace(old, old[:index] + tail, 1)


def pilot_bridge_source(source):
    # The historical fast rebuild writes time-only formulas. Reuse the existing
    # weekly-aware renderer for every patient before the existing owner Save.
    marker = '    ws.Range("A" & CStr(headerRow + 1) & ":M" & CStr(Application.Max(headerRow + 1, targetRow - 1))).Calculate'
    require(source.count(marker) == 1, "MASTER rebuild refresh anchor missing")
    return source.replace(marker, marker + r'''
    For rowIndex = 1 To patientCount
        plannerRow = patientRows(rowIndex)
        ThisWorkbook.Worksheets("PATIENT_PLANNER").Range("A" & plannerRow & ":E" & plannerRow).Calculate
        RefreshMasterPatientProgram CStr(patients.Cells(plannerRow, 1).Value2)
    Next rowIndex''', 1)


def assert_patient_code(book, *, pilot=False, check_new_form=True):
    # Same approved implementation already installed by the canonical six-step build.
    from rehab_excel.patient_registration_vertical_slice import _vertical_module_code
    from rehab_excel.patient_edit_form_vba import PATIENT_EDIT_FORM_CODE
    project = book.VBProject
    expected_edit = pilot_edit_source(PATIENT_EDIT_FORM_CODE) if pilot else PATIENT_EDIT_FORM_CODE
    expected_bridge = pilot_bridge_source(_vertical_module_code()) if pilot else _vertical_module_code()
    for name, expected in (("modPatientRegistrationBridge", expected_bridge),
                           ("frmEditPatient", expected_edit)):
        require(equivalent_vba_readback(expected, code_text(project, name)),
                "Installed patient operation differs from approved source: " + name)
    if check_new_form:
        require(form_equivalent(approved_new_patient_form(), code_text(project, "frmNewPatient")),
                "Installed full new-patient form differs from approved source")
    require("dailyinputjournalapplyenabled = false" in
            code_text(project, "modDailyInputJournal").casefold(), "Daily Apply lock missing")
    if pilot:
        from rehab_excel.patient_program_master_render_vba import MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE
        require(equivalent_vba_readback(MASTER_RENDER_MODULE_CODE, code_text(project, MASTER_RENDER_MODULE_NAME)),
                "Installed existing MASTER program renderer differs")
    for component, controls in (("frmNewPatient", ("cmdSave", "txtResponsibleDoctor")),
                                ("frmEditPatient", ("cmdSave",))):
        for name in controls:
            project.VBComponents(component).Designer.Controls(name)


def open_native(path, *, read_only, action):
    import win32com.client
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        excel.Visible = False
        require(int(excel.AutomationSecurity) == 3 and not bool(excel.EnableEvents),
                "Macro-disabled verification not established")
        book = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=read_only,
                                    AddToMru=False, IgnoreReadOnlyRecommended=True)
        require(bool(book.ReadOnly) == read_only, "Unexpected workbook open mode")
        return action(book)
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            excel.Quit()


def install_pilot_surface(book, evidence_path):
    # First verify all unaffected patient write/guard components. The old
    # new-patient handler is explicitly replaced, not accepted or executed.
    assert_patient_code(book, check_new_form=False)
    project = book.VBProject
    install_approved_new_patient_form(project, evidence_path)
    from rehab_excel.patient_edit_form_vba import PATIENT_EDIT_FORM_CODE
    from rehab_excel.patient_registration_vertical_slice import _vertical_module_code
    from rehab_excel.patient_program_master_render_vba import install_patient_program_master_render_module
    install_patient_program_master_render_module(project)
    bridge = project.VBComponents("modPatientRegistrationBridge").CodeModule
    bridge.DeleteLines(1, bridge.CountOfLines)
    bridge.AddFromString(pilot_bridge_source(_vertical_module_code()))
    edit_module = project.VBComponents("frmEditPatient").CodeModule
    edit_module.DeleteLines(1, edit_module.CountOfLines)
    edit_module.AddFromString(pilot_edit_source(PATIENT_EDIT_FORM_CODE))
    component = project.VBComponents("frmRegistrationMenu")
    controls = tuple(str(c.Name) for c in component.Designer.Controls)
    patched = restrict_menu(code_text(project, "frmRegistrationMenu"), controls)
    module = component.CodeModule
    module.DeleteLines(1, module.CountOfLines)
    module.AddFromString(patched)
    require(equivalent_vba_readback(patched, code_text(project, "frmRegistrationMenu")),
            "Pilot menu native readback mismatch")
    # Keep only released navigation on the landing and therapist screens.
    for name, allowed in (("MASTER_SCHEDULE", MASTER_ALLOWED), ("THERAPIST_DAILY", THERAPIST_ALLOWED)):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count) + 1):
            shape = sheet.Shapes(i)
            binding = bind_pilot_action(shape.OnAction, allowed, str(book.Name))
            if binding is None:
                shape.Visible = 0
            elif binding:
                shape.OnAction = binding
                shape.Visible = -1
    inspect_pilot_surface(book, patched)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(bool(book.Saved), "Pilot initialization failed to save")
    return patched


def inspect_pilot_surface(book, menu, *, day_actions=None):
    assert_patient_code(book, pilot=True)
    require(equivalent_vba_readback(menu, code_text(book.VBProject, "frmRegistrationMenu")),
            "Pilot menu changed after Save")
    master, daily = (MASTER_ALLOWED, THERAPIST_ALLOWED) if day_actions is None else day_actions
    for name, allowed in (("MASTER_SCHEDULE", master), ("THERAPIST_DAILY", daily)):
        sheet = book.Worksheets(name)
        visible_actions = set()
        for i in range(1, int(sheet.Shapes.Count) + 1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) != 0:
                require(verify_pilot_action(shape.OnAction, allowed, str(book.Name)),
                        "Unreleased or incorrectly bound toolbar action visible")
                if shape.OnAction:
                    visible_actions.add(str(shape.OnAction).rsplit("!", 1)[-1].casefold())
        require(visible_actions == {macro.casefold() for macro in allowed},
                "A released toolbar action is missing or hidden: " + name)


def patients(path):
    from rehab_excel.patient_registry_source import read_patient_registry
    return read_patient_registry(path)


def check_registry(records, original, expected_name, *, mrn_on_edit=False):
    require(not mrn_on_edit or expected_name == TEST_NAME,
            "A deferred MRN is only valid for the initial registration")
    require(len(records) == 2 and len({r.patient_id for r in records}) == 2,
            "Expected one new unique fictional patient")
    require(original in records, "Original fictional patient changed")
    new = next(r for r in records if r.patient_id != original.patient_id)
    comparisons = {
        "display_name": (new.display_name, expected_name),
        "hospital_mrn": (new.hospital_mrn, None if mrn_on_edit else TEST_MRN),
        "responsible_doctor": (new.responsible_doctor, TEST_DOCTOR),
        "room": (new.room, ROOM),
        "infectious": (new.infectious, False),
        "is_outpatient": (new.is_outpatient, False),
        "status": (new.status, "παρών"),
    }
    mismatches = [field for field, (actual, expected) in comparisons.items() if actual != expected]
    if mismatches:
        # Only the two-patient fictional exercise reaches this point.
        # ASCII escaping also distinguishes visually similar Greek/Latin letters.
        for field in mismatches:
            actual, expected = comparisons[field]
            print(f"REGISTRY_FIELD_MISMATCH={field} ACTUAL={ascii(actual)} EXPECTED={ascii(expected)}", flush=True)
    require(not mismatches, "Fictional patient registry fields did not persist: " + ", ".join(mismatches))
    return new.patient_id


def id_text(value):
    return str(int(value)) if isinstance(value, float) and value.is_integer() else str(value)


def native_mrn(book, patient_id, expected):
    """Distinguish a real blank from a missing header, stale cache or formula."""
    sheet = book.Worksheets("PATIENTS")
    last_col = int(sheet.Cells(1, sheet.Columns.Count).End(-4159).Column)
    aliases = {"hospitalmrn", "ΑΜ Νοσοκομείου".casefold(), "ΑΜΝοσοκομείου".casefold()}
    columns = [i for i in range(1, last_col + 1)
               if str(sheet.Cells(1, i).Value2).strip().casefold() in aliases]
    require(len(columns) == 1 and not sheet.Cells(1, columns[0]).HasFormula,
            "Missing or ambiguous PATIENTS hospital MRN header")
    last_row = int(sheet.Cells(sheet.Rows.Count, 1).End(-4162).Row)
    rows = [r for r in range(2, last_row + 1)
            if id_text(sheet.Cells(r, 1).Value2) == id_text(patient_id)]
    require(len(rows) == 1, "Native PATIENTS identity missing or ambiguous")
    cell = sheet.Cells(rows[0], columns[0])
    actual = cell.Value2
    require(not cell.HasFormula and (actual in (None, "") if expected is None else actual == expected),
            "Native PATIENTS MRN literal differs from the expected saved value")


def check_projection_rows(planner_rows, master_cells, patient_id, name):
    matching = [r for r in planner_rows if id_text(r[0]) == id_text(patient_id)]
    require(len(matching) == 1 and matching[0][1] == ROOM and matching[0][2] == name,
            "Patient planner did not reflect the saved patient")
    master_matches = [v for v in master_cells if isinstance(v, str) and name in v]
    require(len(master_matches) == 1 and TEST_DOCTOR in master_matches[0],
            "MASTER did not reflect the saved patient and doctor")


def native_projection(book, patient_id, name):
    planner = book.Worksheets("PATIENT_PLANNER")
    master = book.Worksheets("MASTER_SCHEDULE")
    last = max(2, int(planner.Cells(planner.Rows.Count, 1).End(-4162).Row))
    # Same header contract as FindMasterHeaderRow in the registration VBA.
    headers = [i for i in range(1, 11)
               if str(master.Cells(i, 2).Value2).strip().casefold() == "Θάλαμος".casefold()
               and str(master.Cells(i, 3).Value2).strip().casefold() == "Ασθενής".casefold()]
    require(len(headers) == 1, "MASTER header missing or ambiguous")
    first = headers[0] + 1
    last_master = int(master.Cells(master.Rows.Count, 3).End(-4162).Row)
    require(last_master > first, "Expected two saved MASTER patient rows")
    rows = planner.Range(f"A2:C{last}").Value2
    cells = tuple(row[0] for row in master.Range(f"C{first}:C{last_master}").Value2)
    check_projection_rows(rows, cells, patient_id, name)
    existing = [i for i in range(first, last_master + 1)
                if "FICTIONAL PATIENT A" in str(master.Cells(i, 3).Value2 or "")]
    require(len(existing) == 1, "Original scheduled patient missing from MASTER")
    for col, clock, provider in ((4, "08:30", "FICTIONAL PT"), (8, "09:15", "FICTIONAL OT")):
        display = str(master.Cells(existing[0], col).Value2 or "")
        require(clock in display and provider in display, "Original MASTER treatment lost")


def verify_result(path, original, expected_name, menu, original_schedule, *, mrn_on_edit=False):
    from rehab_excel.application_contract import assert_application_contract
    from rehab_excel.reader import read_base_schedule
    before = path.read_bytes()
    validate_package(before)
    require(not _read_journal(path), "Unexpected positive journal phase")
    patient_id = check_registry(patients(path), original, expected_name, mrn_on_edit=mrn_on_edit)
    require(tuple(read_base_schedule(path)) == original_schedule, "Existing weekly schedule changed")
    # Native independent macro-disabled readback rather than the form success popup.
    assert_application_contract(path)
    def inspect(book):
        inspect_pilot_surface(book, menu)
        native_mrn(book, patient_id, None if mrn_on_edit else TEST_MRN)
        native_projection(book, patient_id, expected_name)
    open_native(path, read_only=True, action=inspect)
    require(path.read_bytes() == before, "Read-only verification modified the pilot")
    return patient_id


def launch_and_wait(path, instruction):
    print("\n" + instruction, flush=True)
    print("Open ONLY the fictional pilot; use normal Excel per-file macro permission if needed.", flush=True)
    os.startfile(str(path))
    input("After saving and closing the pilot workbook, press Enter here: ")


def select_uninstalled_pilot(previews, data):
    """Resume only a stopped, byte-exact original copy with no release manifest."""
    eligible = []
    for path in sorted(previews.glob(PREFIX + "*.xlsm")):
        if not re.fullmatch(PREFIX + r"[0-9a-f]{12}\.xlsm", path.name):
            continue
        if path.is_symlink() or path.with_suffix(".json").exists():
            continue
        try:
            candidate = _Evidence(previews)
            raw = candidate.read(path.name)
            candidate.unchanged()
        except (OSError, ValueError):
            continue
        if raw == data:
            eligible.append(path)
    require(bool(eligible), "No byte-exact uninstalled stopped pilot found; preserve all files")
    # Every eligible file is byte-identical to the original and has no release
    # manifest. If the failed command was pasted twice, select one deterministically
    # and keep the remaining identical uninstalled copies completely untouched.
    print("BYTE_EXACT_STOPPED_PILOTS_FOUND=" + str(len(eligible)), flush=True)
    return eligible[0]


def run(previews, exercise, *, resume_uninstalled=False):
    from rehab_excel.application_contract import assert_application_contract
    from rehab_excel.reader import read_base_schedule
    evidence, data = read_source(previews)
    source = previews / SOURCE
    original = patients(source)
    require(len(original) == 1 and original[0].patient_id == "DEMO-P1", "Unexpected fictional baseline")
    original_schedule = tuple(read_base_schedule(source))
    require(len(original_schedule) == 2, "Unexpected fictional original programme")
    assert_application_contract(source)
    if resume_uninstalled:
        path = select_uninstalled_pilot(previews, data)
        name = path.stem
        # Preserve the exact pre-correction workbook, independently of the
        # canonical source. The chosen candidate is still empty of user edits.
        backup = previews / (name + "-preinstall-evidence-" + uuid4().hex[:8] + ".xlsm")
        with backup.open("xb") as stream:
            stream.write(data)
        require(backup.read_bytes() == data, "Stopped pilot evidence copy mismatch")
        print("STOPPED_PILOT_ORIGINAL_PRESERVED=" + str(backup), flush=True)
    else:
        name = PREFIX + uuid4().hex[:12]
        path = previews / (name + ".xlsm")
        with path.open("xb") as stream:
            stream.write(data)
    manifest = previews / (name + ".json")
    form_evidence = previews / (name + "-new-patient-source-" + uuid4().hex[:8] + ".json")
    print("FUNCTIONAL_PILOT_FILE=" + str(path), flush=True)
    try:
        require(path.read_bytes() == data, "Pilot copy mismatch")
        menu = open_native(path, read_only=False, action=lambda book: install_pilot_surface(book, form_evidence))
        assert_application_contract(path)
        open_native(path, read_only=True, action=lambda book: inspect_pilot_surface(book, menu))
        require(not _read_journal(path) and patients(path) == original,
                "Pilot installation altered existing business facts")
        validate_package(path.read_bytes())
        with manifest.open("x", encoding="utf-8") as stream:
            json.dump({"release": 1, "fictional_only": True, "workbook": path.name,
                       "source_locator": SOURCE, "source_sha256": digest(data),
                       "release_initial_sha256": digest(path.read_bytes()),
                       "enabled": ["patient_create", "patient_edit", "master_navigation",
                                   "therapist_navigation", "save_exit"],
                       "blocked": ["daily_apply", "grouped_save", "replacement", "close_day"],
                       "ui_acceptance": "PENDING"}, stream, indent=2)
        print("FUNCTIONAL_PILOT_FILE=" + str(path), flush=True)
        print("FUNCTIONAL_PILOT_INSTALL_AND_NATIVE_REOPEN=GREEN", flush=True)
        if exercise:
            launch_and_wait(path, "01: Registry > New patient: inpatient, name DEMO PILOT 01, "
                            "MRN DEMO-PILOT-01, room A01, doctor DEMO DOCTOR 01, "
                            "present status, not infectious. Save; return to MASTER; Save & Exit.")
            new_id = verify_result(path, original[0], TEST_NAME, menu, original_schedule)
            print("PATIENT_CREATE_NATIVE_READBACK=GREEN", flush=True)
            launch_and_wait(path, "02: Registry > Edit patient: select DEMO PILOT 01, "
                            "rename to DEMO PILOT 01 UPDATED; keep remaining fields. "
                            "Save; inspect MASTER; Save & Exit.")
            require(verify_result(path, original[0], TEST_EDITED, menu, original_schedule) == new_id,
                    "Patient edit changed stable identity")
            print("PATIENT_EDIT_NATIVE_READBACK=GREEN", flush=True)
            receipt = previews / (name + "-exercise-accepted.json")
            with receipt.open("x", encoding="utf-8") as stream:
                json.dump({"workbook": path.name, "sha256": digest(path.read_bytes()),
                           "patient_create": "GREEN", "patient_edit": "GREEN",
                           "production_acceptance": False}, stream, indent=2)
            print("FUNCTIONAL_PILOT_FIRST_TWO_WRITES=GREEN", flush=True)
        print("KEEP_THIS_PILOT_FOR_NEXT_RELEASE=YES", flush=True)
    finally:
        evidence.unchanged()
        print("ORIGINAL_BUILD_UNCHANGED=YES", flush=True)


def resume_exercise(previews, filename, *, mrn_on_edit=False):
    """Continue an installed, unaccepted R01 on the same saved workbook."""
    from rehab_excel.application_contract import assert_application_contract
    from rehab_excel.reader import read_base_schedule
    require(re.fullmatch(PREFIX + r"[0-9a-f]{12}\.xlsm", filename) is not None,
            "Specify the exact installed fictional pilot filename")
    evidence, raw = read_source(previews)
    source = previews / SOURCE
    path = previews / filename
    name = path.stem
    receipt = previews / (name + "-exercise-accepted.json")
    require(not receipt.exists() and not receipt.is_symlink(), "Pilot exercise already accepted")
    meta = json.loads(evidence.read(name + ".json", limit=64 * 1024))
    require(meta.get("release") == 1 and meta.get("fictional_only") is True
            and meta.get("workbook") == filename and meta.get("source_locator") == SOURCE
            and meta.get("source_sha256") == digest(raw) and meta.get("ui_acceptance") == "PENDING",
            "Installed pilot manifest does not bind canonical fictional source")
    snapshot = _Evidence(previews)
    saved = snapshot.read(filename)
    validate_package(saved)
    require(not _read_journal(BytesIO(saved)), "Pilot journal must be empty")
    original = patients(source)
    require(len(original) == 1 and original[0].patient_id == "DEMO-P1", "Unexpected fictional baseline")
    original_schedule = tuple(read_base_schedule(source))
    require(len(original_schedule) == 2, "Unexpected fictional original programme")
    print("RESUMING_EXISTING_PILOT=" + str(path), flush=True)
    print("INSTALLATION_REPEATED=NO", flush=True)
    try:
        # Diagnose persisted fields before another Excel launch or any write.
        new_id = check_registry(patients(path), original[0], TEST_NAME, mrn_on_edit=mrn_on_edit)
        snapshot.unchanged()
        def expected_menu(book):
            component = book.VBProject.VBComponents("frmRegistrationMenu")
            return restrict_menu(code_text(book.VBProject, "frmRegistrationMenu"),
                                 tuple(str(c.Name) for c in component.Designer.Controls))
        assert_application_contract(source)
        menu = open_native(source, read_only=True, action=expected_menu)
        require(verify_result(path, original[0], TEST_NAME, menu, original_schedule,
                              mrn_on_edit=mrn_on_edit) == new_id,
                "Patient identity changed during readback")
        snapshot.unchanged()
        print("PATIENT_CREATE_NATIVE_READBACK=GREEN", flush=True)
        # Keep the actual first-write evidence before manual editing.
        backup = previews / (name + "-preedit-evidence-" + uuid4().hex[:8] + ".xlsm")
        with backup.open("xb") as stream:
            stream.write(saved)
        require(backup.read_bytes() == saved, "Pre-edit evidence copy mismatch")
        print("FIRST_WRITE_EVIDENCE_PRESERVED=" + str(backup), flush=True)
        instruction = "02: Registry > Edit patient: select DEMO PILOT 01. "
        if mrn_on_edit:
            print("INITIAL_OPTIONAL_MRN_BLANK_NATIVE=GREEN", flush=True)
            instruction += "Enter DEMO-PILOT-01 in the blank Hospital MRN field. "
        instruction += ("Rename to DEMO PILOT 01 UPDATED. Keep all other fields. "
                        "Save, inspect MASTER, then Save & Exit.")
        snapshot.unchanged()
        launch_and_wait(path, instruction)
        require(verify_result(path, original[0], TEST_EDITED, menu, original_schedule) == new_id,
                "Patient edit changed stable identity")
        print("PATIENT_EDIT_NATIVE_READBACK=GREEN", flush=True)
        require(backup.read_bytes() == saved, "First-write evidence changed during edit")
        evidence.unchanged()
        if mrn_on_edit:
            print("DEFERRED_MRN_NATIVE_READBACK=GREEN", flush=True)
        with receipt.open("x", encoding="utf-8") as stream:
            json.dump({"workbook": filename, "mrn_on_edit": mrn_on_edit,
                       "preedit_sha256": digest(saved), "preedit_evidence": backup.name,
                       "sha256": digest(path.read_bytes()),
                       "patient_create": "GREEN", "patient_edit": "GREEN",
                       "production_acceptance": False}, stream, indent=2)
        print("FUNCTIONAL_PILOT_FIRST_TWO_WRITES=GREEN", flush=True)
        print("KEEP_THIS_PILOT_FOR_NEXT_RELEASE=YES", flush=True)
    finally:
        evidence.unchanged()
        print("ORIGINAL_BUILD_UNCHANGED=YES", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--exercise", action="store_true")
    resume = parser.add_mutually_exclusive_group()
    resume.add_argument("--resume-uninstalled", action="store_true")
    resume.add_argument("--resume-exercise", metavar="PILOT_FILENAME")
    parser.add_argument("--mrn-on-edit", action="store_true",
                        help="Resume a confirmed blank initial hospital MRN and require it on edit")
    args = parser.parse_args()
    if args.mrn_on_edit and not args.resume_exercise:
        parser.error("--mrn-on-edit requires --resume-exercise")
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        previews = ROOT / "Excel" / "previews"
        if args.resume_exercise:
            resume_exercise(previews, args.resume_exercise, mrn_on_edit=args.mrn_on_edit)
        else:
            run(previews, args.exercise, resume_uninstalled=args.resume_uninstalled)
        return 0
    except Exception:
        traceback.print_exc()
        print("FUNCTIONAL_PILOT=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
