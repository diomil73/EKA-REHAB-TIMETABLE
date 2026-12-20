"""Upgrade an accepted R01 copy and exercise real single-time PT and OT writes."""
import argparse
from datetime import time
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools import start_fictional_functional_pilot as r1
from tools.pilot_program_form import FORM, CONTROLS, form_source, menu_source
from tools.pilot_program_check import DAYS, ROOMS, KINDS, admit, Conflict
from rehab_excel.application_contract import assert_application_contract
from rehab_excel.reader import read_settings, read_base_schedule
from rehab_excel.stable_recurring_ids import bind_stable_assignment_ids
from rehab_excel.daily_input_phase_handoff import _Evidence
from rehab_excel.daily_input_full_rollback_audit import _read_journal

require = r1.require
PREFIX = r1.PREFIX
MENU = "frmRegistrationMenu"


def select_parent(root, filename):
    require(re.fullmatch(PREFIX + r"[0-9a-f]{12}\.xlsm", filename), "Exact R01 filename required")
    evidence, raw = r1.read_source(root)
    stem = Path(filename).stem
    manifest = json.loads(evidence.read(stem + ".json", 65536))
    accepted = json.loads(evidence.read(stem + "-exercise-accepted.json", 65536))
    data = evidence.read(filename)
    require(manifest.get("fictional_only") is True and manifest.get("release") == 1
            and manifest.get("source_locator") == r1.SOURCE
            and manifest.get("source_sha256") == r1.digest(raw)
            and manifest.get("workbook") == accepted.get("workbook") == filename
            and accepted.get("sha256") == r1.digest(data)
            and accepted.get("patient_create") == accepted.get("patient_edit") == "GREEN"
            and accepted.get("production_acceptance") is False,
            "Workbook differs from the accepted R01 receipt. Preserve your edits.")
    r1.validate_package(data)
    require(not _read_journal(root / filename), "Unexpected R01 journal")
    return evidence, data


def write_json(path, values):
    with path.open("x", encoding="utf-8") as stream:
        json.dump(values, stream, indent=2)


def install(book, menu, code, new_menu):
    project = book.VBProject
    r1.assert_patient_code(book, pilot=True)
    require(r1.form_equivalent(menu, r1.code_text(project, MENU)), "R01 menu mismatch")
    require(FORM.casefold() not in {str(c.Name).casefold() for c in (project.VBComponents.Item(i) for i in range(1, int(project.VBComponents.Count) + 1))},
            "Unexpected existing scheduling control")
    print("STAGE=ADD_PROGRAM_FORM", flush=True)
    form = project.VBComponents.Add(3)
    form.Name = FORM
    designer = form.Designer
    for kind, name, caption, x, y, width, height in CONTROLS:
        ctl = designer.Controls.Add("Forms." + kind + ".1", name, True)
        ctl.Left, ctl.Top, ctl.Width, ctl.Height = x, y, width, height
        ctl.Font.Size = 10
        if kind == "ComboBox":
            ctl.Style = 2
        else:
            ctl.Caption = caption
    form.CodeModule.AddFromString(code)
    component = project.VBComponents(MENU)
    component.Designer.Controls.Add("Forms.CommandButton.1", "cmdPilotProgramme", True)
    module = component.CodeModule
    module.DeleteLines(1, module.CountOfLines)
    module.AddFromString(new_menu)
    for name, allowed in (("MASTER_SCHEDULE", r1.MASTER_ALLOWED),
                          ("THERAPIST_DAILY", r1.THERAPIST_ALLOWED)):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count) + 1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) != 0 and shape.OnAction:
                action = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(action, "Unexpected visible action")
                shape.OnAction = action
    print("STAGE=EXTEND_FICTIONAL_SETTINGS", flush=True)
    ws = book.Worksheets("SETTINGS")
    for col, values in ((4, DAYS), (8, ROOMS)):
        require(ws.Cells(2, col).Value2 == values[0], "Unexpected first setting")
        for i, value in enumerate(values[1:], 3):
            cell = ws.Cells(i, col)
            require(not cell.HasFormula and cell.Value2 in (None, ""), "Existing setting would be overwritten")
            cell.Value2 = value
    inspect_form(book, code, new_menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R02 install not saved")


def inspect_form(book, code, new_menu):
    r1.inspect_pilot_surface(book, new_menu)
    project = book.VBProject
    require(r1.form_equivalent(code, r1.code_text(project, FORM)), "R02 form code readback failed")
    project.VBComponents(MENU).Designer.Controls("cmdPilotProgramme")
    controls = project.VBComponents(FORM).Designer.Controls
    require(int(controls.Count) == len(CONTROLS), "R02 form controls changed")
    for kind, name, *_ in CONTROLS:
        control = controls(name)
        if kind == "ComboBox":
            require(int(control.Style) == 2, "Programme dropdown must be list-only")


def schedule(path):
    return bind_stable_assignment_ids(path, tuple(read_base_schedule(path)))


def verify_entries(entries, original, pid, phase, previous_id=None):
    require(tuple(e for e in entries if e.patient_id != pid) == original,
            "The original programme or its assignment IDs changed")
    new = [e for e in entries if e.patient_id == pid]
    target = {0: {}, 1: {"ΦΘ": (time(10), "FICTIONAL PT")},
              3: {"ΦΘ": (time(10, 45), "FICTIONAL PT")},
              2: {"ΦΘ": (time(10, 45), "FICTIONAL PT"), "Εργο": (time(10), "FICTIONAL OT")}}[phase]
    require(len(new) == len(target) and
            {e.treatment: (e.start_time, e.therapist_id) for e in new} == target
            and all(e.day_pattern == DAYS[0] for e in new), "Unexpected saved schedule for this exercise")
    if phase:
        key = next(e.base_entry_id for e in new if e.treatment == "ΦΘ")
        require(phase == 1 or key == previous_id, "The PT edit lost its prior assignment identity")
        return key


def verify_master(book, entries, pid):
    master = book.Worksheets("MASTER_SCHEDULE")
    last = int(master.Cells(master.Rows.Count, 3).End(-4162).Row)
    rows = [r for r in range(1, last + 1)
            if str(master.Cells(r, 3).Value2 or "").split("\n")[0].strip() == r1.TEST_EDITED]
    require(len(rows) == 1, "Edited patient missing or duplicated in MASTER")
    for treatment, col in zip(KINDS, (4, 8)):
        expected = [e for e in entries if e.patient_id == pid and e.treatment == treatment]
        cell = str(master.Cells(rows[0], col).Value2 or "").strip()
        if expected:
            item = expected[0]
            require(cell.splitlines() == [item.start_time.strftime("%H:%M"), item.day_pattern, item.therapist_id],
                    "MASTER time/days/provider mismatch for " + treatment)
        else:
            require(not cell, "Unexpected treatment in MASTER")


def run(root, filename, resume=None):
    evidence, data = select_parent(root, filename)
    parent = root / filename
    people = r1.patients(parent)
    pid = r1.check_registry(people, r1.patients(root / r1.SOURCE)[0], r1.TEST_EDITED)
    original = schedule(parent)
    require(len(original) == 2 and all(e.patient_id == "DEMO-P1" for e in original),
            "Unexpected R01 baseline")
    def parent_menu(book):
        menu = r1.code_text(book.VBProject, MENU)
        r1.inspect_pilot_surface(book, menu)
        component = book.VBProject.VBComponents(MENU)
        for ctl in component.Designer.Controls:
            if str(ctl.Name).casefold().startswith("cmd") and str(ctl.Name) not in r1.MENU_ALLOWED:
                require('me.controls("' + str(ctl.Name).casefold() + '").visible = false' in menu.casefold(),
                        "R01 menu restriction missing")
        return menu
    assert_application_contract(parent)
    menu = r1.open_native(parent, read_only=True, action=parent_menu)
    new_menu = menu_source(menu)
    code = form_source(sys.executable)
    if resume is not None:
        require(re.fullmatch(PREFIX + r"[0-9a-f]{12}\.xlsm", resume) and resume != filename,
                "Invalid R02 filename")
    path = root / (resume or PREFIX + uuid4().hex[:12] + ".xlsm")
    print("R02_PILOT_FILE=" + str(path), flush=True)
    manifest = path.with_suffix(".json")
    first = root / (path.stem + "-PT-accepted.json")
    receipt = root / (path.stem + "-exercise-accepted.json")
    binding = dict(release=2, workbook=path.name, fictional_only=True,
                   parent=filename, parent_sha256=r1.digest(data), production_acceptance=False)
    require(not receipt.exists(), "R02 already accepted")
    try:
        if not resume:
            with path.open("xb") as stream:
                stream.write(data)
            require(path.read_bytes() == data, "R01 copy mismatch")
            r1.open_native(path, read_only=False, action=lambda b: install(b, menu, code, new_menu))
            write_json(manifest, binding)
        else:
            require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R02 binding changed")

        def verify(phase, previous_id=None):
            print("STAGE=READBACK_" + str(phase), flush=True)
            checkpoint = _Evidence(root)
            raw = checkpoint.read(path.name)
            r1.validate_package(raw)
            require(not _read_journal(path) and r1.patients(path) == people, "Patient or journal changed")
            settings = read_settings(path)
            require(settings.rooms == ROOMS and settings.day_patterns == DAYS,
                    "Unexpected room or day choices")
            entries = schedule(path)
            key = verify_entries(entries, original, pid, phase, previous_id)
            assert_application_contract(path)
            def inspect(book):
                inspect_form(book, code, new_menu)
                r1.native_mrn(book, pid, r1.TEST_MRN)
                r1.native_projection(book, pid, r1.TEST_EDITED)
                verify_master(book, entries, pid)
            r1.open_native(path, read_only=True, action=inspect)
            checkpoint.unchanged()
            evidence.unchanged()
            return key, raw

        if not first.exists():
            initial = _Evidence(root)
            r1.validate_package(initial.read(path.name))
            if schedule(path) == original:
                verify(0)
                row = next(i for i, p in enumerate(people, 2) if p.patient_id == pid)
                try:
                    admit(path, row, 0, 0, 0, 0)
                except Conflict:
                    print("OCCUPIED_PT_REJECTED=GREEN", flush=True)
                else:
                    raise RuntimeError("Occupied PT time was not blocked")
                admit(path, row, 0, 0, 2, 0)
                print("R02_INSTALL_AND_SCHEDULER=GREEN", flush=True)
                r1.launch_and_wait(path, "01: Registry > Programme. DEMO PILOT 01 UPDATED, PT, first days, 10:00. Save, close form, inspect MASTER, Save & Exit.")
            key, raw = verify(1)
            backup = root / (path.stem + "-PT-" + uuid4().hex[:8] + ".xlsm")
            with backup.open("xb") as stream:
                stream.write(raw)
            require(backup.read_bytes() == raw, "PT evidence copy failed")
            write_json(first, dict(assignment=key, sha256=r1.digest(raw), backup=backup.name))
        saved = json.loads(evidence.read(first.name, 65536))
        backup_data = evidence.read(saved["backup"])
        require(r1.digest(backup_data) == saved["sha256"], "PT checkpoint changed")
        key = verify_entries(schedule(root / saved["backup"]), original, pid, 1)
        require(key == saved["assignment"], "PT evidence identity mismatch")
        print("PT_PLACEMENT_NATIVE_READBACK=GREEN", flush=True)
        current = _Evidence(root)
        active = current.read(path.name)
        r1.validate_package(active)
        if active == backup_data or schedule(path) == schedule(root / saved["backup"]):
            if active != backup_data:
                prior, _ = verify(1)
                require(prior == key, "PT evidence identity mismatch")
            r1.launch_and_wait(path, "02: Same patient and days. Move PT to 10:45 and save. Select OT (Ergo), 10:00, same days, save. Close form, inspect MASTER, Save & Exit.")
        elif resume:
            current_entries = schedule(path)
            moved = [e for e in current_entries if e.patient_id == pid]
            if len(moved) == 1 and moved[0].base_entry_id == key and moved[0].start_time == time(10, 45):
                verify(3, key)
                r1.launch_and_wait(path, "02b: PT already moved. Add OT (Ergo) at 10:00 on first days only. Save & Exit.")
        _, raw = verify(2, key)
        write_json(receipt, dict(**binding, sha256=r1.digest(raw), pt_create=True,
                                pt_move=True, ot_create=True, stable_id=True))
        print("PT_MOVE_AND_OT_NATIVE_READBACK=GREEN")
        print("ORIGINAL_PROGRAMME_AND_STABLE_IDS=GREEN")
        print("KEEP_R02_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R01_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r01", required=True)
    parser.add_argument("--resume", help="R02 workbook filename to recheck after an interrupted exercise")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r01, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R02=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
