"""Install R04C on a separate copy of the accepted fictional PT move pilot."""
import argparse
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_move_pilot as parent
from tools import pilot_day_patient as patient

r1, r2, r3, day = parent.r1, parent.r2, parent.r3, parent.day
require, controls = parent.require, parent.controls
from tools import pilot_patient_panel as panel
ALLOWED = (parent.ALLOWED[0], parent.ALLOWED[1] | panel.MACROS)
STEPS = ("TRANSFER|B6|DAY", "TOMORROW", "DEPT|B5|HERE", "TODAY", "UNDO|10000000",
         "ASOF24", "REFRESH", "UNDO|10000000")


def source():
    return panel.source(parent.source())


def inspect(book, menu):
    parent.inspect(book, menu, allowed=ALLOWED, code=source(), extra=panel.EXTRA)


def layout(sheet, name):
    def button(key, label, macro, left, top, width):
        controls._add_navigation_button(sheet, name=key, caption=label,
            macro=r1.bind_pilot_action(macro, ALLOWED[1], name), left=left, top=top, width=width)
    for i, ((_, label), (key, macro)) in enumerate(zip(panel.BUTTONS, panel.EXTRA)):
        button(key, label, macro, (674, 574, 674)[i], float(sheet.Range("A9").Top)+6+(38 if i else 0), 96)
    zone = sheet.Range("A20:G30")
    require(zone.HasFormula in (False, 0) and zone.MergeCells in (False, 0)
            and not any(v is not None for row in zone.Value2 for v in row), "Occupied patient panel")
    zone.NumberFormat = "@"
    zone.RowHeight = 32
    zone.WrapText = True
    sheet.Range("A20:G20").Interior.Color = 0xDDEEE0
    sheet.Range("A21:G21").Interior.Color = 0xE2DFEC
    sheet.Range("A21:G21").Value2 = (("Επιλ.", "Ασθενής", "Από", "Προς", "Αιτία", "Κατάσταση", "Ενέργεια"),)
    for first in (2, 12):
        clocks = sheet.Range(f"A{first}:A{first+6}")
        clocks.Interior.Color = 0x784F21
        clocks.Font.Color = 0xFFFFFF
    for n in range(1, 9):
        for (prefix, macro), col, label in zip(panel.PANEL, "AG", ("-", "Επαναφορά")):
            cell = sheet.Range(col+str(21+n))
            button("R04C"+prefix+str(n), label, macro, float(cell.Left)+3,
                   float(cell.Top)+3, float(cell.Width)-6)
    for i, (macro, label) in enumerate(zip(panel.ACTIONS,
            ("Επαναφορά επιλεγμένων", "Επαναφορά όλων ημέρας", "Σήμερα = 24/11 (δοκιμή)"))):
        button("R04C"+macro, label, macro, 5+i*158, float(sheet.Range("A30").Top)+3, 153)


def install(book, menu):
    project = book.VBProject
    require(r1.form_equivalent(parent.source(), r1.code_text(project, controls.MODULE)), "Unexpected R04B")
    for name, allowed in zip(("MASTER_SCHEDULE", day.SHEET), parent.ALLOWED):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count)+1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) and shape.OnAction:
                binding = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(binding, "Unexpected R04B control")
                shape.OnAction = binding
    r3.replace_code(project.VBComponents(controls.MODULE), source())
    layout(sheet, str(book.Name))
    inspect(book, menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R04C installation save failed")


def bind(root, name):
    require(name == patient.PARENT, "Expected accepted R04B pilot")
    evidence, prior, facts, menu, pid, original = parent.bind(root, patient.moves.PARENT)
    stem = Path(name).stem
    manifest = dict(scope="PT_MOVE_2", release="4B", parent=patient.moves.PARENT,
                    parent_sha256=r1.digest(prior), fictional_only=True, production_acceptance=False,
                    workbook=name)
    require(json.loads(evidence.read(stem+".json", 65536)) == manifest, "Wrong R04B manifest")
    raw = evidence.read(name)
    receipt = json.loads(evidence.read(stem+"-exercise-accepted.json", 65536))
    require(receipt.get("sha256") == r1.digest(raw), "R04B digest mismatch")
    saved, snapshots, done = parent.verify(root/name, facts, menu, pid, original)
    expected = dict(**manifest, sha256=r1.digest(raw), history=snapshots, dated_move=True, weekly_unchanged=True)
    require(raw == saved and done == 4 and json.dumps(receipt, sort_keys=True) == json.dumps(expected, sort_keys=True),
            "Incomplete R04B acceptance")
    rows = patient.moves.history(root/name)
    evidence.unchanged()
    return evidence, raw, facts, menu, pid, rows


def progress(rows):
    done = 0
    for date, action, _, _ in rows:
        if action == STEPS[0]:
            done = 0
        if done < len(STEPS) and action == STEPS[done] and date == day.DATES[int(done in (1, 2, 5, 6, 7))].isoformat():
            done += 1
        elif action not in (*day.ACTIONS, "REFRESH"):
            done = 0
    return done


def verify(path, facts, menu, pid, original):
    raw, snapshots, rows, view = parent.verify_grid(path, facts, menu, pid, original,
                                                     engine=patient, inspector=inspect)
    recent = rows[len(original):]
    if recent:
        patient.check_panel(path, view)
    for i, (_, action, folder, _) in enumerate(recent, len(original)):
        if not patient.ACTION.fullmatch(action):
            continue
        staged = path.parent / folder / "staged.xlsm"
        patient.check_panel(staged, patient.project(staged, facts, rows[:i+1]))
    for date, action, _, _ in recent:
        print("R04C_EVENT=" + date + " " + action)
    done = progress(recent)
    if done == len(STEPS):
        _, week, active, changes = patient.replay(facts, rows)
        require(not active and week == patient.moves.replay(facts, original)[1],
                "Expected restored R04B schedule")
    return raw, snapshots, done


def run(root, name, resume):
    evidence, data, facts, menu, pid, original = bind(root, name)
    try:
        base = dict(scope="PT_PATIENT_1", release="4C", parent=name, parent_sha256=r1.digest(data),
                    fictional_only=True, production_acceptance=False)
        matches = []
        for candidate in root.glob(r1.PREFIX + "*.json"):
            filename = candidate.with_suffix(".xlsm").name
            if re.fullmatch(r3.FILENAME, filename):
                meta = json.loads(r2._Evidence(root).read(candidate.name, 65536))
                if meta == dict(base, workbook=filename):
                    matches.append(filename)
        if resume:
            require(resume in matches, "Unknown R04C copy")
        else:
            require(len(matches) <= 1, "Multiple copies. Specify --resume")
            resume = next(iter(matches), None)
        path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
        print("R04C_PILOT_FILE=" + str(path), flush=True)
        binding = dict(**base, workbook=path.name)
        receipt = root / (path.stem + "-exercise-accepted.json")
        manifest = path.with_suffix(".json")
        if not resume:
            require(not manifest.exists() and not receipt.exists(), "Manifest already exists")
            with path.open("xb") as stream:
                stream.write(data)
            require(path.read_bytes() == data, "Copy differs")
            r1.open_native(path, read_only=False, action=lambda book: install(book, menu))
            r2.write_json(manifest, binding)
        require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R04C manifest differs")
        raw, snapshots, done = verify(path, facts, menu, pid, original)
        print(f"R04C_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={done}/8", flush=True)
        if done < len(STEPS):
            require(not receipt.exists(), "Previously accepted file differs")
            evidence.unchanged()
            start = done
            prefix = "Tomorrow > " if done == 2 else ""
            r1.launch_and_wait(path, "Daily programme > " + prefix + " > ".join(STEPS[start:]) + " > MASTER > Save & Exit")
            raw, snapshots, done = verify(path, facts, menu, pid, original)
        require(done == len(STEPS), "Partial R04C. Preserve all evidence.")
        evidence.unchanged()
        changes = patient.replay(facts, patient.history(path))[3]
        records = json.loads(json.dumps([row for edit in changes for row in edit.records()], default=str))
        result = dict(**binding, patient_events=records, sha256=r1.digest(raw), history=snapshots, patient_absence=True,
                      session_cancellation=True, restored=True, weekly_unchanged=True)
        if receipt.exists():
            require(json.loads(evidence.read(receipt.name, 65536)) == result, "R04C receipt differs")
        else:
            r2.write_json(receipt, result)
        print("R04C_PATIENT_EXERCISE_ACCEPTED=YES")
        print("KEEP_R04C_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R04B_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r04b", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r04b, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R04C=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
