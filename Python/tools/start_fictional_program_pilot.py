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

from openpyxl import load_workbook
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


def inspect_form(book, code, new_menu, *, day_actions=None):
    r1.inspect_pilot_surface(book, new_menu, day_actions=day_actions)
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


def target_schedule(phase):
    return {0: {}, 1: {"ΦΘ": (time(10), "FICTIONAL PT")},
            3: {"ΦΘ": (time(10, 45), "FICTIONAL PT")},
            2: {"ΦΘ": (time(10, 45), "FICTIONAL PT"), "Εργο": (time(10), "FICTIONAL OT")}}[phase]


def describe_entries(entries, pid, phase):
    """Report differences in this synthetic exercise, without patient identifiers."""
    rows = [e for e in entries if e.patient_id == pid]
    target = target_schedule(phase)
    print(f"R02_PHASE={phase} SAVED_COUNT={len(rows)} EXPECTED_COUNT={len(target)}", flush=True)
    for treatment in dict.fromkeys((*target, *(e.treatment for e in rows))):
        code = {"ΦΘ": "PT", "Εργο": "OT"}.get(treatment, "OTHER")
        matches = [e for e in rows if e.treatment == treatment]
        if not matches:
            print("R02_MISSING=" + code, flush=True)
        for e in matches:
            pattern = DAYS.index(e.day_pattern) + 1 if e.day_pattern in DAYS else "UNKNOWN"
            provider = e.therapist_id if e.therapist_id in ("FICTIONAL PT", "FICTIONAL OT") else "OTHER_OR_EMPTY"
            print(f"R02_SAVED={code} CLOCK={e.start_time:%H:%M} DAYS_OPTION={pattern} PROVIDER={provider}", flush=True)
        if treatment not in target:
            print("R02_EXTRA=" + code, flush=True)
        elif len(matches) == 1:
            e = matches[0]
            clock, label = target[treatment]
            for field, differs in (("CLOCK", e.start_time != clock), ("DAYS", e.day_pattern != DAYS[0]),
                                   ("PROVIDER", e.therapist_id != label)):
                if differs:
                    print(f"R02_MISMATCH={code}.{field}", flush=True)


def first_action(entries, original, pid, settings):
    """Classify the prior state without treating a different choice as a pass."""
    require(tuple(e for e in entries if e.patient_id != pid) == original,
            "The original programme or its assignment IDs changed")
    new = [e for e in entries if e.patient_id == pid]
    if not new:
        return "ADD_PT"
    require(len(new) == 1 and new[0].treatment == "ΦΘ" and new[0].therapist_id == "FICTIONAL PT"
            and new[0].day_pattern in DAYS and new[0].start_time in settings.standard_timeslots,
            "Unrecognized first phase. Preserve the existing programme")
    return "CONTINUE" if (new[0].start_time, new[0].day_pattern) == (time(10), DAYS[0]) else "EDIT_PT"


def inspect_initial_cells(path, pid, entries):
    """Require the parsed first slot (or absence) to agree with the source cells and ID table."""

    from rehab_excel.reader import _as_time
    from rehab_excel.stable_recurring_ids import REGISTRY_SHEET
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        planner = wb["PATIENT_PLANNER"]
        header = tuple(cell.value for cell in planner[1])
        rows = [r for r in planner.iter_rows(min_row=2, values_only=True) if r1.id_text(r[0]) == pid]
        require(len(rows) == 1 and rows[0][2] == r1.TEST_EDITED, "Missing or ambiguous planner patient")
        for kind, code in zip(KINDS, ("PT", "OT")):
            fields = [kind + "_" + suffix for suffix in ("Ώρα", "Ημέρες", "Θεραπευτής")]
            require(all(header.count(key) == 1 for key in fields), "Ambiguous planner headers")
            values = [rows[0][header.index(key)] for key in fields]
            filled = [v not in (None, "") for v in values]
            state = "FULL" if all(filled) else "PARTIAL" if any(filled) else "EMPTY"
            print("R02_PLANNER_" + code + "=" + state, flush=True)
            actual = [(_as_time(values[0]), values[1], values[2])] if all(filled) else []
            expected = [(e.start_time, e.day_pattern, e.therapist_id) for e in entries
                        if e.patient_id == pid and e.treatment == kind]
            require(state != "PARTIAL" and actual == expected, "Planner cells differ from scheduling reader")
        registry = [(str(i), k) for i, patient, k in
                    wb[REGISTRY_SHEET].iter_rows(min_row=2, max_col=3, values_only=True)
                    if r1.id_text(patient) == pid]
        print("R02_ASSIGNMENTS=" + str(len(registry)), flush=True)
        require(sorted(registry) == sorted((e.base_entry_id, e.treatment) for e in entries
                                           if e.patient_id == pid), "Orphan or duplicate assignment")
    finally:
        wb.close()


def bridge_attempts(root):
    # Folder names alone cannot prove which earlier run created them.
    return {p.name for p in root.glob("R02_*") if re.fullmatch(r"R02_[A-Za-z0-9._-]+", p.name)
            and not p.is_symlink() and p.is_dir()}


def report_attempts(root, prior):
    attempts = sorted(bridge_attempts(root) - prior)
    print("R02_NEW_CHECK_FOLDERS=" + str(len(attempts)), flush=True)
    for folder in attempts:
        directory = root / folder
        print("R02_CHECK=" + folder + " SNAPSHOT=" + str(int((directory / "before.xlsm").is_file()))
              + " KEY=" + str(int((directory / "assignment.txt").is_file())), flush=True)
        diagnostic = directory / "check-status.txt"
        if diagnostic.is_file():
            info = _Evidence(root).read(folder + "/check-status.txt", 1024).decode("ascii")
            if re.fullmatch(r"[a-zA-Z0-9_.= -]+", info):
                print("R02_BRIDGE=" + info, flush=True)


def verify_saved_state(entries, original, pid, phase):
    """Verify one state. This alone says nothing about a preceding edit."""
    require(tuple(e for e in entries if e.patient_id != pid) == original,
            "The original programme or its assignment IDs changed")
    new = [e for e in entries if e.patient_id == pid]
    target = target_schedule(phase)
    if not (len(new) == len(target) and
            {e.treatment: (e.start_time, e.therapist_id) for e in new} == target
            and all(e.day_pattern == DAYS[0] for e in new)):
        describe_entries(entries, pid, phase)
        raise RuntimeError("Unexpected saved schedule for this exercise")
    if phase:
        return next(e.base_entry_id for e in new if e.treatment == "ΦΘ")


def verify_entries(entries, original, pid, phase, previous_id=None):
    key = verify_saved_state(entries, original, pid, phase)
    if phase in (2, 3):
        require(previous_id and key == previous_id, "The PT edit lost its prior assignment identity")
    return key


def move_witnesses(root, evidence, original, pid, pt, ot):
    """Find the two pre-write states by identity, never by folder order or age."""
    matches = {1: [], 3: []}
    for folder in sorted(bridge_attempts(root)):
        base = root / folder
        if not (base / "assignment.txt").is_file() or not (base / "before.xlsm").is_file():
            continue
        issued = evidence.read(folder + "/assignment.txt", 128)
        if issued not in (pt.encode("ascii"), ot.encode("ascii")):
            continue
        if (base / "check-status.txt").exists():
            if evidence.read(folder + "/check-status.txt", 1024) != b"ADMITTED":
                continue
        locator = folder + "/before.xlsm"
        raw = evidence.read(locator)
        r1.validate_package(raw)
        entries = schedule(root / locator)
        rows = [e for e in entries if e.patient_id == pid]
        # The initial PT creation also issued the PT key, with no PT yet.
        if len(rows) != 1 or rows[0].base_entry_id != pt:
            continue
        phase = 1 if issued == pt.encode("ascii") else 3
        if rows[0].start_time != target_schedule(phase)["ΦΘ"][0]:
            continue
        verify_entries(entries, original, pid, phase, pt)
        matches[phase].append(dict(phase=phase, locator=locator, sha256=r1.digest(raw),
                                   issued=issued.decode("ascii")))
    print(f"R02_BEFORE_PT_MOVE={len(matches[1])} R02_BEFORE_OT={len(matches[3])}", flush=True)
    if len(matches[1]) == len(matches[3]) == 1:
        return [matches[1][0], matches[3][0]]
    return []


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


def run(root, filename, resume=None, *, recover_first=False, verify_final=False):
    require(not verify_final or (resume and not recover_first), "Final readback requires only --resume")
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

        def verify(phase, previous_id=None, *, candidate=path):
            print("STAGE=READBACK_" + str(phase), flush=True)
            checkpoint = _Evidence(root)
            raw = checkpoint.read(candidate.relative_to(root).as_posix())
            r1.validate_package(raw)
            require(not _read_journal(candidate) and r1.patients(candidate) == people, "Patient or journal changed")
            settings = read_settings(candidate)
            require(settings.rooms == ROOMS and settings.day_patterns == DAYS,
                    "Unexpected room or day choices")
            entries = schedule(candidate)
            if phase == "FINAL":
                key = verify_saved_state(entries, original, pid, 2)
                describe_entries(entries, pid, 2)
            elif phase == "PRE_EDIT":
                require(first_action(entries, original, pid, settings) == "EDIT_PT",
                        "Only one known PT selection can be adjusted")
                key = next(e.base_entry_id for e in entries if e.patient_id == pid)
            else:
                key = verify_entries(entries, original, pid, phase, previous_id)
            if phase in (0, 1, "PRE_EDIT", "FINAL") or candidate != path:
                inspect_initial_cells(candidate, pid, entries)
            assert_application_contract(candidate)
            def inspect(book):
                if candidate == path:
                    inspect_form(book, code, new_menu)
                else:
                    # SaveCopyAs retains toolbar links to the original pilot filename.
                    r1.assert_patient_code(book, pilot=True)
                    for component, source in ((MENU, new_menu), (FORM, code)):
                        require(r1.form_equivalent(source, r1.code_text(book.VBProject, component)),
                                "Unexpected R02 snapshot code")
                r1.native_mrn(book, pid, r1.TEST_MRN)
                r1.native_projection(book, pid, r1.TEST_EDITED)
                verify_master(book, entries, pid)
                print("R02_MASTER_MATCHES_PLANNER=GREEN", flush=True)
            r1.open_native(candidate, read_only=True, action=inspect)
            checkpoint.unchanged()
            evidence.unchanged()
            return key, raw

        def final_readback():
            print("INSTALLATION_REPEATED=NO", flush=True)
            raw = evidence.read(path.name)
            pt, verified = verify("FINAL")
            require(raw == verified, "R02 changed during readback")
            entries = schedule(path)
            ot = next(e.base_entry_id for e in entries if e.patient_id == pid and e.treatment == "Εργο")
            require(pt and ot and pt != ot, "Missing or duplicate treatment identity")
            print("R02_FINAL_NATIVE_READBACK=GREEN", flush=True)
            if first.exists():
                saved = json.loads(evidence.read(first.name, 65536))
                require(saved["assignment"] == pt and re.fullmatch(
                    re.escape(path.stem) + r"-PT-[0-9a-f]{8}\.xlsm", saved["backup"]),
                    "PT checkpoint binding differs")
                history = [dict(phase=1, locator=saved["backup"], sha256=saved["sha256"])]
            else:
                history = move_witnesses(root, evidence, original, pid, pt, ot)
            for item in history:
                locator = item["locator"]
                require(r1.digest(evidence.read(locator)) == item["sha256"], "PT checkpoint changed")
                prior, snapshot = verify(item["phase"], pt, candidate=root / locator)
                require(prior == pt and r1.digest(snapshot) == item["sha256"], "PT history mismatch")
            require(evidence.read(path.name) == raw, "R02 changed during history check")
            evidence.unchanged()
            result = dict(**binding, sha256=r1.digest(raw), pt_id=pt, ot_id=ot,
                          final_native_readback=True, history=history)
            if history:
                write_json(receipt, dict(**result, pt_create=True, pt_move=True, ot_create=True, stable_id=True))
                print("PT_MOVE_AND_OT_NATIVE_READBACK=GREEN")
                print("ORIGINAL_PROGRAMME_AND_STABLE_IDS=GREEN")
                print("R02_EXERCISE_ACCEPTED=YES")
            else:
                report = root / (path.stem + "-final-state-" + result["sha256"][:12] + ".json")
                if report.exists():
                    require(json.loads(evidence.read(report.name, 65536)) == result, "Final report differs")
                else:
                    write_json(report, result)
                print("PT_MOVE_HISTORY=NOT_PROVEN")
                print("R02_EXERCISE_ACCEPTED=NO")
            print("EXCEL_SAVE_PERFORMED=NO")
            print("KEEP_R02_PILOT=" + str(path))

        if verify_final:
            return final_readback()

        if not first.exists():
            initial = _Evidence(root)
            before = initial.read(path.name)
            r1.validate_package(before)
            entries = schedule(path)
            prior_key = None
            if resume and sum(e.patient_id == pid for e in entries) == 2:
                initial.unchanged()
                return final_readback()
            if resume:
                print("INSTALLATION_REPEATED=NO", flush=True)
                describe_entries(entries, pid, 1)
            if recover_first:
                require(resume and not _read_journal(path) and r1.patients(path) == people,
                        "Expected unchanged installed R02 patients and journal")
                action = first_action(entries, original, pid, read_settings(path))
                print("R02_NEXT=" + action, flush=True)
            else:
                action = "ADD_PT" if entries == original else "CONTINUE"
            if action != "CONTINUE":
                prior_key, preserved = verify(0 if action == "ADD_PT" else "PRE_EDIT")
                require(preserved == before, "Pilot changed before first action")
                row = next(i for i, p in enumerate(people, 2) if p.patient_id == pid)
                try:
                    admit(path, row, 0, 0, 0, 0)
                except Conflict:
                    print("OCCUPIED_PT_REJECTED=GREEN", flush=True)
                else:
                    raise RuntimeError("Occupied PT time was not blocked")
                proposed_id = admit(path, row, 0, 0, 2, 0)
                require(not prior_key or prior_key == proposed_id, "Edited PT identity differs")
                if resume:
                    stop = root / (path.stem + "-before-retry-" + uuid4().hex[:8] + ".xlsm")
                    with stop.open("xb") as stream:
                        stream.write(before)
                    require(stop.read_bytes() == before, "Stopped R02 backup differs")
                    print("R02_ORIGINAL_STOP_PRESERVED=" + stop.name, flush=True)
                else:
                    print("R02_INSTALL_AND_SCHEDULER=GREEN", flush=True)
                initial.unchanged()
                attempts = bridge_attempts(root)
                if resume:
                    print("R02_PRIOR_CHECK_FOLDERS_UNATTRIBUTED=" + str(len(attempts)), flush=True)
                print("R02_ACTION=" + action, flush=True)
                r1.launch_and_wait(path, "01: Registry > Programme. DEMO PILOT 01 UPDATED, PT, days option 1 (Mon-Tue), 10:00, FICTIONAL PT. Save programme, close form, inspect MASTER, Save & Exit.")
                report_attempts(root, attempts)
                if resume:
                    require(stop.read_bytes() == before, "Stopped R02 backup changed")
            key, raw = verify(1)
            require(not prior_key or prior_key == key, "PT correction changed assignment identity")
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
            attempts = bridge_attempts(root)
            r1.launch_and_wait(path, "02: Same patient and days. Move PT to 10:45 and save. Select OT (Ergo), 10:00, same days, save. Close form, inspect MASTER, Save & Exit.")
            report_attempts(root, attempts)
        elif resume:
            current_entries = schedule(path)
            moved = [e for e in current_entries if e.patient_id == pid]
            if len(moved) == 1 and moved[0].base_entry_id == key and moved[0].start_time == time(10, 45):
                verify(3, key)
                attempts = bridge_attempts(root)
                r1.launch_and_wait(path, "02b: PT already moved. Add OT (Ergo) at 10:00 on first days only. Save & Exit.")
                report_attempts(root, attempts)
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
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--recover-first", action="store_true",
                        help="Check stopped R02, preserve it and open the form only for a missing or shifted PT")
    mode.add_argument("--verify-final", action="store_true",
                      help="Read saved PT and OT and look for prior PT evidence without launching the editor")
    args = parser.parse_args()
    if (args.recover_first or args.verify_final) and not args.resume:
        parser.error("Recovery and final readback require --resume")
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r01, args.resume,
            recover_first=args.recover_first, verify_final=args.verify_final)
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
