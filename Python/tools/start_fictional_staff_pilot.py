"""Extend the accepted fictional R02 workbook with staff registration and departure."""
import argparse
from dataclasses import replace
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools import start_fictional_program_pilot as r2
from tools import pilot_staff_forms as forms
from tools import pilot_staff_check as staff
from rehab_excel.student_registry import STUDENT_REGISTRY_HEADERS, read_students
from rehab_excel.reader import read_settings
from rehab_excel.application_contract import assert_application_contract
from rehab_core.students import student_display_state

r1 = r2.r1
require = r2.require
FORMS = (forms.THERAPIST_FORM_NAME, forms.STUDENT_FORM_NAME)
FILENAME = r1.PREFIX + r"[0-9a-f]{12}\.xlsm"


def bind_parent(root, filename):
    require(re.fullmatch(FILENAME, filename), "Exact fictional R02 filename required")
    meta = Path(filename).stem
    probe = r2._Evidence(root)
    manifest = json.loads(probe.read(meta + ".json", 65536))
    parent = manifest["parent"]
    evidence, r01 = r2.select_parent(root, parent)
    require(manifest == dict(release=2, workbook=filename, fictional_only=True, parent=parent,
                             parent_sha256=r1.digest(r01), production_acceptance=False)
            and json.loads(evidence.read(meta + ".json", 65536)) == manifest, "R02 ancestry mismatch")
    receipt = json.loads(evidence.read(meta + "-exercise-accepted.json", 65536))
    raw = evidence.read(filename)
    require(all(receipt.get(k) == v for k, v in manifest.items())
            and all(receipt.get(k) is True for k in ("pt_create", "pt_move", "ot_create", "stable_id"))
            and receipt.get("sha256") == r1.digest(raw), "R02 acceptance or workbook changed")
    path = root / filename
    r1.validate_package(raw)
    people = r1.patients(path)
    require(people == r1.patients(root / parent) and not r2._read_journal(path)
            and not read_students(path), "Unexpected R02 registry or journal")
    pid = r1.check_registry(people, r1.patients(root / r1.SOURCE)[0], r1.TEST_EDITED)
    entries = r2.schedule(path)
    key = r2.verify_saved_state(entries, r2.schedule(root / parent), pid, 2)
    ot = next(e.base_entry_id for e in entries if e.patient_id == pid and e.treatment == "Εργο")
    require(receipt.get("pt_id", key) == key and receipt.get("ot_id", ot) == ot, "R02 assignment mismatch")
    settings = read_settings(path)
    require(settings.therapist_names == staff.Staff().therapists and settings.day_patterns == r2.DAYS
            and settings.rooms == r2.ROOMS and settings.occupational_therapist_names == ("FICTIONAL OT",),
            "Unexpected R02 settings")
    r2.inspect_initial_cells(path, pid, entries)
    assert_application_contract(path)

    def inspect(book):
        menu = r1.code_text(book.VBProject, r2.MENU)
        r2.inspect_form(book, r2.form_source(sys.executable), menu)
        verify_projection(book, pid, entries)
        forms.check_menu_controls(menu_controls(book.VBProject), installed=False)
        return menu
    menu = r1.open_native(path, read_only=True, action=inspect)
    evidence.unchanged()
    print("R02_ACCEPTED_PARENT_AND_MASTER=GREEN", flush=True)
    return evidence, raw, people, pid, entries, settings, menu


def verify_projection(book, pid, entries):
    r1.native_mrn(book, pid, r1.TEST_MRN)
    r1.native_projection(book, pid, r1.TEST_EDITED)
    r2.verify_master(book, entries, pid)


def menu_controls(project):
    return tuple(str(c.Name) for c in project.VBComponents(r2.MENU).Designer.Controls)


def install_staff_buttons(project, menu):
    before = menu_controls(project)
    forms.check_menu_controls(before, installed=False)
    component = project.VBComponents(r2.MENU)
    designer = component.Designer
    for name, caption, *_ in forms.BUTTONS:
        button = designer.Controls.Add("Forms.CommandButton.1", name, True)
        button.Caption = caption
    expected = set(before) | {name for name, *_ in forms.BUTTONS}
    require(set(menu_controls(project)) == expected, "Unexpected staff menu designer change")
    replace_code(component, menu)


def check_staff_code(book, menu):
    project = book.VBProject
    forms.check_menu_controls(menu_controls(project), installed=True)
    for name, source in ((forms.MODULE, forms.worker_source(sys.executable)),
                         (FORMS[0], forms.form_source(False)), (FORMS[1], forms.form_source(True)),
                         (r2.MENU, menu)):
        require(r1.form_equivalent(source, r1.code_text(project, name)), "R03 VBA mismatch in " + name)
    for name in FORMS:
        controls = project.VBComponents(name).Designer.Controls
        for control in ("txtDisplayName", "cmdSave", "cmdCancel", "cmdLeave", "cmdDemo", "cboLeave"):
            controls(control)
        require(int(controls("cboLeave").Style) == 2, "Unrestricted departure control")
    for control in ("txtStudentID", "txtPlacementStart", "txtPlacementEnd", "cboSupervisor",
                    "chkReplacement", "chkRobotic"):
        project.VBComponents(FORMS[1]).Designer.Controls(control)


def replace_code(component, source):
    module = component.CodeModule
    if module.CountOfLines:
        module.DeleteLines(1, module.CountOfLines)
    module.AddFromString(source)


def install(book, old, menu):
    project = book.VBProject
    r1.assert_patient_code(book, pilot=True)
    require(r1.form_equivalent(old, r1.code_text(project, r2.MENU)), "Unexpected menu in copy")
    names = {str(book.Worksheets(i).Name) for i in range(1, int(book.Worksheets.Count)+1)}
    require(staff.LOG not in names, "Existing R03 log")
    for name, headers in (("STUDENTS", STUDENT_REGISTRY_HEADERS), (staff.LOG, staff.HEADERS)):
        if name in names:
            ws = book.Worksheets(name)
            require(tuple(ws.Cells(1, c).Value2 for c in range(1,len(headers)+1)) == headers,
                    "Unexpected existing " + name)
        else:
            ws = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
            ws.Name = name
            for col, header in enumerate(headers, 1):
                ws.Cells(1, col).Value2 = header
        ws.Visible = 2
    print("STAGE=R03_FORMS_AND_WORKER", flush=True)
    worker = project.VBComponents.Add(1)
    worker.Name = forms.MODULE
    replace_code(worker, forms.worker_source(sys.executable))
    for name in FORMS:
        component = project.VBComponents(name)
        designer = component.Designer
        for kind, field in forms.EXTRA:
            ctl = designer.Controls.Add("Forms." + kind + ".1", field, True)
            if kind == "ComboBox":
                ctl.Style = 2
            ctl.Font.Size = 10
        replace_code(component, forms.form_source(name == FORMS[1]))
    print("STAGE=R03_ADD_DEDICATED_MENU_BUTTONS", flush=True)
    install_staff_buttons(project, menu)
    for name, allowed in (("MASTER_SCHEDULE", r1.MASTER_ALLOWED), ("THERAPIST_DAILY", r1.THERAPIST_ALLOWED)):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count)+1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) != 0 and shape.OnAction:
                binding = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(binding, "Unexpected visible action")
                shape.OnAction = binding
    check_staff_code(book, menu)
    r2.inspect_form(book, r2.form_source(sys.executable), menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R03 installation save failed")


def native_staff(book, state, history, settings):
    roster = book.Worksheets("SETTINGS")
    require(int(roster.Cells(roster.Rows.Count, 1).End(-4162).Row) == len(state.therapists)+1
            and all(roster.Cells(i, 1).Value2 == value for i, value in enumerate(state.therapists, 2)),
            "Native therapist readback failed")
    students = book.Worksheets("STUDENTS")
    require(int(students.Cells(students.Rows.Count, 1).End(-4162).Row) == len(state.students)+1,
            "Student count mismatch")
    for i, s in enumerate(state.students, 2):
        actual = tuple(students.Cells(i, j).Value2 for j in range(1,8))
        expected = staff.student_cells(s, settings)
        require(tuple("" if x is None else x for x in actual) == expected, "Native student row mismatch")
    log = book.Worksheets(staff.LOG)
    require(int(log.Visible) == 2 and int(log.Cells(log.Rows.Count, 1).End(-4162).Row) == len(history)+1,
            "Native history mismatch")
    for i, (request, folder) in enumerate(history, 2):
        require(tuple(log.Cells(i, j).Value2 for j in range(1,5)) ==
                (staff.ANCHOR.isoformat(), request.split("|")[0], request, folder), "History mismatch")


def verify_exercise(history):
    actions = tuple(request for request, folder in history)
    if actions != staff.EXERCISE[:len(actions)]:
        print("R03_SAVED_ACTIONS=" + ",".join(a.split("|")[0] for a in actions), flush=True)
        raise RuntimeError("Exercise differs. Preserve all saved records without repeating the forms.")
    return len(actions)


def existing_successor(root, parent, digest):
    """Repeating the command must not fork a partially completed R03."""
    matches = []
    for path in root.glob(r1.PREFIX + "*.json"):
        filename = path.with_suffix(".xlsm").name
        if not re.fullmatch(FILENAME, filename):
            continue
        metadata = json.loads(r2._Evidence(root).read(path.name, 65536))
        if (metadata.get("release") == 3 and metadata.get("parent") == parent
                and metadata.get("parent_sha256") == digest):
            matches.append(filename)
    require(len(matches) <= 1, "Multiple R03 copies. Specify the exact --resume filename.")
    return matches[0] if matches else None


def run(root, filename, resume=None):
    evidence, data, people, pid, entries, settings, old_menu = bind_parent(root, filename)
    print("STAGE=R03_EXTEND_ACCEPTED_MENU", flush=True)
    menu = forms.menu_source(old_menu)
    if resume is None:
        resume = existing_successor(root, filename, r1.digest(data))
    require(resume is None or (re.fullmatch(FILENAME, resume) and resume != filename), "Invalid R03 file")
    path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
    manifest = path.with_suffix(".json")
    receipt = root / (path.stem + "-exercise-accepted.json")
    binding = dict(week=staff.ANCHOR.isoformat(), release=3, workbook=path.name, fictional_only=True,
                   parent=filename, parent_sha256=r1.digest(data), production_acceptance=False)
    print("R03_PILOT_FILE=" + str(path), flush=True)

    def verify(candidate, tracking, *, snapshot=False):
        locator = candidate.relative_to(root).as_posix()
        raw = tracking.read(locator)
        r1.validate_package(raw)
        require(not r2._read_journal(candidate) and r1.patients(candidate) == people
                and r2.schedule(candidate) == entries, "Programme, patients or journal changed")
        state, history, active = staff.read_staff(candidate)
        require(active == replace(settings, therapist_names=state.therapists), "Unrelated settings changed")
        if not snapshot:
            r2.inspect_initial_cells(candidate, pid, entries)
            assert_application_contract(candidate)

        def inspect(book):
            check_staff_code(book, menu)
            if not snapshot:
                r2.inspect_form(book, r2.form_source(sys.executable), menu)
            verify_projection(book, pid, entries)
            native_staff(book, state, history, active)
        r1.open_native(candidate, read_only=True, action=inspect)
        require(tracking.read(locator) == raw, "Workbook changed during readback")
        tracking.unchanged()
        evidence.unchanged()
        return state, history, raw

    try:
        require(not receipt.exists(), "R03 already accepted")
        if resume:
            require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R03 manifest differs")
            print("INSTALLATION_REPEATED=NO", flush=True)
        else:
            require(not manifest.exists(), "R03 manifest already present")
            with path.open("xb") as out:
                out.write(data)
            require(path.read_bytes() == data, "R02 copy changed")
            r1.open_native(path, read_only=False, action=lambda b: install(b, old_menu, menu))
            r2.write_json(manifest, binding)
            require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R03 manifest mismatch")
        print("STAGE=R03_NATIVE_READBACK", flush=True)
        current = r2._Evidence(root)
        state, history, raw = verify(path, current)
        count = verify_exercise(history)
        print(f"R03_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={count}", flush=True)
        if count < 4:
            instructions = (
                "1. Physiotherapists > Demo data > Save.",
                "2. Students > Demo data > Save (supervisor DEMO PT 02).",
                "3. Students > bottom list DEMO STUDENT 01 > end placement > Yes.",
                "4. Physiotherapists > bottom list DEMO PT 02 > retire > Yes.")
            current.unchanged()
            r1.launch_and_wait(path, "Registry. Complete all remaining actions in this file.\n"
                               + "\n".join(instructions[count:]) + "\nClose forms, MASTER, Save & Exit.")
            current = r2._Evidence(root)
            state, history, raw = verify(path, current)
            count = verify_exercise(history)
            print(f"R03_SAVED_STEPS={count}", flush=True)
            require(count == 4, "Incomplete. Resume this R03 file for remaining steps only.")
        snapshots = []
        for i, (request, folder) in enumerate(history):
            print(f"STAGE=VERIFY_BEFORE_ACTION_{i+1}", flush=True)
            before = root / folder / "before.xlsm"
            prior, events, saved = verify(before, current, snapshot=True)
            require(events == history[:i], "Disconnected history")
            if i == 2:
                require(student_display_state(prior.students[0], staff.ANCHOR).active, "Placement not active")
            require(current.read(folder + "/request.txt",4096).decode("utf-8-sig") == request
                    and current.read(folder + "/plan.txt",4096).decode("utf-8-sig") == staff.plan(before, request),
                    "Worker request or result mismatch")
            staged = current.read(folder + "/staged.xlsm")
            r1.validate_package(staged)
            staff.check_staged(before, root / folder / "staged.xlsm", request, folder)
            snapshots.append(dict(folder=folder, sha256=r1.digest(saved), staged_sha256=r1.digest(staged)))
        archived = state.students[0]
        require(state.therapists == settings.therapist_names and state.retired == (staff.PT,)
                and archived.supervisor_therapist_id == staff.PT and archived.is_active(staff.LAST_DAY)
                and not student_display_state(archived, staff.ANCHOR).active, "Departure history differs")
        current.unchanged()
        evidence.unchanged()
        r2.write_json(receipt, dict(**binding, sha256=r1.digest(raw), history=snapshots, pt_added=True,
                                    student_added=True, placement_ended=True, pt_retired=True))
        print("PT_AND_STUDENT_REGISTRATION_NATIVE=GREEN")
        print("PLACEMENT_END_AND_PT_RETIREMENT_NATIVE=GREEN")
        print("R01_R02_PATIENTS_PROGRAMME_MASTER_IDS=GREEN")
        print("R03_EXERCISE_ACCEPTED=YES")
        print("KEEP_R03_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R02_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r02", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r02, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R03=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
