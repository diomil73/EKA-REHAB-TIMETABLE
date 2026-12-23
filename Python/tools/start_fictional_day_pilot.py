"""Add the dated therapist schedule to a verified R03 pilot. No production Apply."""
import argparse
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools import start_fictional_staff_pilot as r3
from tools import pilot_day_check as day
from tools import pilot_day_controls as controls
from rehab_excel.daily_input_therapist_projection_native import verify_therapist_daily_native_readonly

r1, r2, require = r3.r1, r3.r2, r3.require
STEPS = (("TODAY", "MASTER > Daily programme (Monday, 4)"),
         ("TOMORROW", "Tomorrow (Tuesday, 4)"),
         ("REFRESH", "Refresh Tuesday (4)"),
         ("WED", "Wednesday (0)"),
         ("TODAY", "Today (Monday, 4)"))


def progress(events):
    completed = 0
    for date, action, _, count in events:
        index = tuple(d.isoformat() for d in day.DATES).index(date)
        require(count == ("4" if index < 2 else "0"), "Unexpected R03 daily session count")
        if completed < len(STEPS) and action == STEPS[completed][0]:
            if action != "REFRESH" or index == 1:
                completed += 1
    if completed == len(STEPS) and events[-1][0] != day.DATES[0].isoformat():
        completed -= 1
    return completed


def bind_parent(root, filename):
    require(re.fullmatch(r3.FILENAME, filename), "Exact fictional R03 filename required")
    stem = Path(filename).stem
    manifest = json.loads(r2._Evidence(root).read(stem + ".json", 65536))
    parent = manifest["parent"]
    evidence, raw, people, pid, entries, settings, old_menu = r3.bind_parent(root, parent)
    require(manifest == dict(week=day.DATES[0].isoformat(), release=3, workbook=filename,
                            fictional_only=True, parent=parent, parent_sha256=r1.digest(raw),
                            production_acceptance=False)
            and json.loads(evidence.read(stem + ".json", 65536)) == manifest, "R03 manifest differs")
    receipt = json.loads(evidence.read(stem + "-exercise-accepted.json", 65536))
    data = evidence.read(filename)
    require(all(receipt.get(k) == v for k, v in manifest.items())
            and all(receipt.get(k) is True for k in ("pt_added", "student_added", "placement_ended", "pt_retired"))
            and receipt.get("sha256") == r1.digest(data), "R03 receipt or workbook changed")
    r1.validate_package(data)
    path = root / filename
    facts = day.facts(path)
    require(facts[:2] == (tuple(people), tuple(entries)) and r3.verify_exercise(facts[3]) == 4
            and facts[4] == settings and not facts[5], "Unexpected R03 patient, staff or programme data")
    menu = r3.forms.menu_source(old_menu)
    require(day.project(path, facts, 0).totals == (4, 4, 0, 0, 0), "Unexpected R03 week")
    evidence.unchanged()
    print("R03_ACCEPTED_WEEK_MASTER_AND_STAFF=GREEN", flush=True)
    return evidence, data, facts, menu, pid


def install(book, menu):
    r3.check_staff_code(book, menu)
    project = book.VBProject
    log = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
    log.Name = day.LOG
    for i, header in enumerate(day.HEADERS, 1):
        log.Cells(1, i).Value2 = header
    log.Visible = 2
    module = project.VBComponents.Add(1)
    module.Name = controls.MODULE
    r3.replace_code(module, controls.source(sys.executable))
    for name, old, released in (("MASTER_SCHEDULE", r1.MASTER_ALLOWED, controls.ALLOWED[0]),
                                (day.SHEET, r1.THERAPIST_ALLOWED, controls.ALLOWED[1])):
        ws = book.Worksheets(name)
        for i in range(1, int(ws.Shapes.Count) + 1):
            shape = ws.Shapes(i)
            if int(shape.Visible) and shape.OnAction:
                original = r1.bind_pilot_action(shape.OnAction, old, str(book.Name))
                require(original, "Unknown prior pilot action")
                macro = original.rsplit("!", 1)[1]
                if macro == "ToolbarTherapistDaily":
                    macro = controls.MACROS[0]
                binding = r1.bind_pilot_action(macro, released, str(book.Name))
                require(binding, "Unexpected R04 navigation")
                shape.OnAction = binding
    controls.layout(book.Worksheets(day.SHEET), str(book.Name))
    inspect_code(book, menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R04 installation save failed")


def inspect_code(book, menu):
    r2.inspect_form(book, r2.form_source(sys.executable), menu, day_actions=controls.ALLOWED)
    require(r1.form_equivalent(controls.source(sys.executable), r1.code_text(book.VBProject, controls.MODULE)),
            "R04 module differs after installation")
    for i, action in enumerate(controls.MACROS):
        shape = book.Worksheets(day.SHEET).Shapes("R04Button" + str(i))
        require(int(shape.Visible) and r1.verify_pilot_action(shape.OnAction, {action}, str(book.Name))
                and shape.OnAction, "Wrong daily button binding")


def successor(root, parent, digest):
    matches = []
    for path in root.glob(r1.PREFIX + "*.json"):
        filename = path.with_suffix(".xlsm").name
        if re.fullmatch(r3.FILENAME, filename):
            info = json.loads(r2._Evidence(root).read(path.name, 65536))
            if (info.get("release"), info.get("parent"), info.get("parent_sha256")) == (4, parent, digest):
                matches.append(filename)
    require(len(matches) <= 1, "Several R04 copies. Specify --resume with the exact R04 filename")
    return matches[0] if matches else None


def verify_saved(path, facts, menu, pid, tracking):
    raw = tracking.read(path.name)
    r1.validate_package(raw)
    require(day.facts(path) == facts, "Underlying R03 data changed during exercise")
    events = day.history(path)
    view = day.project(path, facts, day.resolve("REFRESH", events)) if events else None
    r2.assert_application_contract(path)

    def inspect(book):
        r3.check_staff_code(book, menu)
        inspect_code(book, menu)
        r3.native_staff(book, *facts[2:5])
        r3.verify_projection(book, pid, facts[1])
        if view:
            ws = book.Worksheets(day.SHEET)
            names = ["R04Label0", "R04Label1"] + ["R04Button" + str(i) for i in range(5)]
            require(tuple(str(ws.Shapes(n).TextFrame2.TextRange.Text) for n in names)
                    == view.fields()[2:], "Saved date, counts or labels differ")
    r1.open_native(path, read_only=True, action=inspect)
    if view:
        require(events[-1][-1] == str(view.count), "Saved count differs")
        day.check_saved(path, view)
        result = verify_therapist_daily_native_readonly(path, expected_provider_headers=day.ROSTER,
                                                       expected_cells=view.cells)
        require(result.workbook_sha256 == r1.digest(raw) and result.occupied_grid_cells == view.count,
                "Final native grid changed")
    tracking.unchanged()
    return events, raw


def verify_events(root, events, facts, evidence):
    snapshots = []
    for i, (date, action, folder, count) in enumerate(events):
        print(f"R04_CHECK={i+1} {action} {date} SESSIONS={count}", flush=True)
        prefix = folder + "/"
        before, staged = (root / folder / n for n in ("before.xlsm", "staged.xlsm"))
        a, b = evidence.read(prefix + before.name), evidence.read(prefix + staged.name)
        for path, raw, history in ((before, a, events[:i]), (staged, b, events[:i+1])):
            r1.validate_package(raw)
            require(day.history(path) == history and day.facts(path) == facts,
                    "Disconnected history or source change")
        expected = day.project(before, facts, day.resolve(action, events[:i]))
        require((date, count) == (expected.date, str(expected.count))
                and evidence.read(prefix + "request.txt", 64).decode("utf-8-sig") == action
                and evidence.read(prefix + "plan.txt", 65536).decode("utf-8-sig") == expected.wire(),
                "Saved action or calculated programme differs")
        day.check_saved(staged, expected)
        snapshots.append(dict(folder=folder, date=date, action=action,
                              before_sha256=r1.digest(a), staged_sha256=r1.digest(b)))
    evidence.unchanged()
    return snapshots


def run(root, filename, resume=None):
    evidence, data, facts, menu, pid = bind_parent(root, filename)
    try:
        resume = resume or successor(root, filename, r1.digest(data))
        require(not resume or (re.fullmatch(r3.FILENAME, resume) and resume != filename), "Invalid resume file")
        path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
        binding = dict(week=day.DATES[0].isoformat(), release=4, workbook=path.name, fictional_only=True,
                       parent=filename, parent_sha256=r1.digest(data), production_acceptance=False)
        manifest = path.with_suffix(".json")
        receipt = root / (path.stem + "-exercise-accepted.json")
        print("R04_PILOT_FILE=" + str(path), flush=True)
        require(not receipt.exists(), "R04 already accepted. Keep that workbook")
        if not resume:
            require(not manifest.exists(), "R04 manifest already present")
            with path.open("xb") as stream:
                stream.write(data)
            require(path.read_bytes() == data, "Copy differs from R03")
            print("STAGE=R04_INSTALL_DAY_CONTROLS", flush=True)
            r1.open_native(path, read_only=False, action=lambda book: install(book, menu))
            r2.write_json(manifest, binding)
        else:
            print("INSTALLATION_REPEATED=NO")
        require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R04 manifest differs")
        tracking = r2._Evidence(root)
        events, raw = verify_saved(path, facts, menu, pid, tracking)
        completed = progress(events)
        print(f"R04_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={completed}", flush=True)
        if completed < len(STEPS):
            evidence.unchanged()
            steps = [s for _, s in STEPS[completed:]]
            if completed and completed != 4:
                steps.insert(0, "MASTER > Daily programme")
                if completed == 2:
                    steps.insert(1, "Tomorrow")
            elif completed == 4:
                steps[0] = "MASTER > Daily programme (Monday, 4)"
            r1.launch_and_wait(path, "One session. " + " > ".join(steps) + " > MASTER > Save & Exit.")
            tracking = r2._Evidence(root)
            events, raw = verify_saved(path, facts, menu, pid, tracking)
            completed = progress(events)
            print(f"R04_SAVED_STEPS={completed}", flush=True)
            require(completed == len(STEPS), "Partial exercise. Repeat the command to continue from saved state")
        snapshots = verify_events(root, events, facts, tracking)
        tracking.unchanged()
        evidence.unchanged()
        r2.write_json(receipt, dict(**binding, sha256=r1.digest(raw), history=snapshots,
                                    dated_views=True, refresh=True, empty_day=True, return_today=True))
        print("R04_DATED_VIEWS_AND_REFRESH=GREEN")
        print("R04_EMPTY_DAY_AND_FINAL_NATIVE_RETURN=GREEN")
        print("R01_R02_R03_REGISTRY_PROGRAMME_STAFF_MASTER_IDS=GREEN")
        print("R04_EXERCISE_ACCEPTED=YES")
        print("KEEP_R04_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R03_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r03", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r03, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R04=SAFETY_STOP")
        print("PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO")
        print("PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
