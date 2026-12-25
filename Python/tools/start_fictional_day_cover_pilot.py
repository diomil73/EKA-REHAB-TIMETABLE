"""R05A isolated same-time coverage exercise with a fictional, view-only substitute."""
import argparse
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_interval_pilot as r4e
from tools import pilot_day_cover as engine

r4d, r1, r2, r3, day = r4e.r4d, r4e.r1, r4e.r2, r4e.r3, r4e.day
parent, patient, controls, require = r4e.parent, r4e.patient, r4e.controls, r4e.require
STEPS = ("WINDOW|B1|08:30-11:30", "COVER|B5", "REFRESH", "RETURN|B1|10:45", "CLEAR|B1|DAY")
EXPECTED = (2,1,1,1,0)
BUTTON, MACRO = "R05ACover", "PilotCoverSession"
ALLOWED = (r4d.ALLOWED[0], r4d.ALLOWED[1] | {MACRO})
VBA = '''
Public Sub PilotCoverSession()
    Dim chosen As Range
    If dayBusy Then Exit Sub
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If ActiveSheet.Name <> "THERAPIST_DAILY" Then Exit Sub
    Set chosen = ActiveCell
    If Intersect(chosen, ActiveSheet.Range("B2:J8,B12:J18")) Is Nothing Then GoTo PickPending
    If chosen.HasFormula Or Len(CStr(chosen.Value2)) = 0 Then GoTo PickPending
    RenderPilotDay "COVER|" & chosen.Address(False, False)
    Exit Sub
PickPending:
    MsgBox "Επιλέξτε πρώτα εκκρεμή συνεδρία ΦΘ.", vbInformation
End Sub
'''


def source():
    code = r4e.source()
    require(code.count("pilot_day_interval.py") == 1, "R04E bridge changed")
    return code.replace("pilot_day_interval.py", "pilot_day_cover.py").rstrip()+"\n\n"+VBA.strip()


def inspect(book, menu):
    parent.inspect(book, menu, allowed=ALLOWED, code=source(),
                   extra=r4d.r4c.panel.EXTRA + r4d.EXTRA + ((BUTTON, MACRO),))
    sheet = book.Worksheets(day.SHEET)
    r4d.check_day_toolbar(sheet)
    shape = sheet.Shapes(BUTTON)
    require(shape.Top >= sheet.Range("A20").Top and shape.Top+shape.Height <= sheet.Range("A21").Top
            and shape.Left >= sheet.Range("C20").Left and shape.Left+shape.Width <= sheet.Range("E20").Left,
            "Cover control outside panel")


def install(book, menu):
    project = book.VBProject
    require(r1.form_equivalent(r4e.source(), r1.code_text(project, controls.MODULE)), "Unexpected R04E")
    for name, allowed in zip(("MASTER_SCHEDULE", day.SHEET), r4d.ALLOWED):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count)+1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) and shape.OnAction:
                binding = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(binding, "Unexpected R04E control")
                shape.OnAction = binding
    r3.replace_code(project.VBComponents(controls.MODULE), source())
    r4d.layout_day_toolbar(sheet)
    target = sheet.Range("D1")
    require(not target.HasFormula and not target.Value2, "Occupied demo column")
    target.Value2 = engine.COVER
    cell = sheet.Range("C20")
    controls._add_navigation_button(sheet, name=BUTTON, caption="Αναπλήρωση ΦΘ",
            macro=r1.bind_pilot_action(MACRO, ALLOWED[1], str(book.Name)),
            left=float(cell.Left)+3, top=float(cell.Top)+4, width=140)
    r4d._position(sheet.Shapes(BUTTON), "Top", float(cell.Top)+4)
    inspect(book, menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R05A install save failed")


def bind(root, name):
    require(name == engine.PARENT, "Expected accepted R04E pilot")
    evidence, prior, facts, menu, pid, original = r4e.bind(root, engine.interval.PARENT)
    manifest = dict(scope="PT_WINDOW_1", release="4E", parent=engine.interval.PARENT,
                    parent_sha256=r1.digest(prior), fictional_only=True, production_acceptance=False,
                    workbook=name)
    stem = Path(name).stem
    require(json.loads(evidence.read(stem+".json", 65536)) == manifest, "Wrong R04E manifest")
    raw = evidence.read(name)
    receipt = json.loads(evidence.read(stem+"-exercise-accepted.json", 65536))
    require(receipt.get("sha256") == r1.digest(raw), "R04E digest mismatch")
    saved, snapshots, done = r4e.verify(root/name, facts, menu, pid, original)
    rows = engine.interval.history(root/name)
    audit = engine.interval.replay(facts, rows)[3]
    events = [dict(date=date.isoformat(), provider=provider, action=action,
                   sessions=[s.session_id for s in targets]) for date, provider, action, targets in audit]
    expected = dict(**manifest, therapist_events=events, sha256=r1.digest(raw), history=snapshots,
                    therapist_returned=True, weekly_unchanged=True)
    require(raw == saved and done == 4 and json.dumps(receipt, sort_keys=True) == json.dumps(expected, sort_keys=True),
            "Incomplete R04E acceptance")
    evidence.unchanged()
    return evidence, raw, facts, menu, pid, rows


def verify(path, facts, menu, pid, original):
    raw, snapshots, rows, view = parent.verify_grid(path, facts, menu, pid, original,
                                                     engine=engine, inspector=inspect)
    patient.check_panel(path, view)
    done = 0
    evidence = r2._Evidence(path.parent)
    for i, (date, action, folder, _) in enumerate(rows[len(original):], len(original)):
        require(not engine.interval.base.EDIT.fullmatch(action), "Legacy action not allowed")
        staged = path.parent / folder / "staged.xlsm"
        state = engine.project(staged, facts, rows[:i+1])
        patient.check_panel(staged, state)
        message = engine.preview(facts, rows[:i], action)
        if message:
            actual = evidence.read(folder+"/preview.txt", 4096).decode("utf-8-sig")
            require(actual == message, "Saved confirmation differs from dated preview")
        covers = engine.replay(facts, rows[:i+1])[0]
        print(f"R05A_EVENT={date} {action} PENDING={state.pending_count} COVERS={len(covers)}")
        if action == STEPS[0]:
            done = 0
        if done < len(STEPS) and action == STEPS[done] and date == day.DATES[1].isoformat():
            require(state.pending_count == EXPECTED[done] and len(covers) == int(done in (1,2)),
                    "Unexpected coverage or pending count")
            done += 1
        elif action not in (*day.ACTIONS, "REFRESH"):
            done = 0
    if done == len(STEPS):
        clean = engine.plain(rows)
        _, windows, pending, _ = engine.interval.replay(facts, clean)
        _, week, active, _ = patient.replay(facts, engine.interval.base.stripped(engine.interval.normalized(clean)))
        before = patient.replay(facts, engine.interval.base.stripped(engine.interval.normalized(original)))[1]
        require(not windows and not pending and not active and not engine.replay(facts, rows)[0]
                and week == before, "Schedule differs after coverage review")
    evidence.unchanged()
    return raw, snapshots, done


def operator_guide(provider, done):
    steps = (provider+" → Απουσία ΦΘ → 08:30-11:30 → Ναι",
             "Εκκρεμής ΦΘ 10:45 → Αναπλήρωση ΦΘ κάτω από το πρόγραμμα → έλεγχος πρότασης → Ναι",
             "Ανανέωση → η αναπλήρωση παραμένει",
             provider+" → Επιστροφή ΦΘ → 1 → 10:45 → έλεγχος αλλαγής → Ναι",
             provider+" → Επιστροφή ΦΘ → 2 → Ναι")
    return "\n".join(("MASTER → Ημερήσιο πρόγραμμα → Τρίτη 24/11", *steps[done:], "MASTER → Save & Exit"))


def run(root, name, resume):
    evidence, data, facts, menu, pid, original = bind(root, name)
    try:
        base = dict(scope="PT_COVER_1", release="5A", parent=name, parent_sha256=r1.digest(data),
                    fictional_only=True, production_acceptance=False)
        matches = []
        for candidate in root.glob(r1.PREFIX + "*.json"):
            filename = candidate.with_suffix(".xlsm").name
            if re.fullmatch(r3.FILENAME, filename):
                meta = json.loads(r2._Evidence(root).read(candidate.name, 65536))
                if meta == dict(base, workbook=filename):
                    matches.append(filename)
        if resume:
            require(resume in matches, "Unknown R05A copy")
        else:
            require(len(matches) <= 1, "Multiple copies. Specify --resume")
            resume = next(iter(matches), None)
        path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
        print("R05A_PILOT_FILE=" + str(path), flush=True)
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
        require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R05A manifest differs")
        raw, snapshots, done = verify(path, facts, menu, pid, original)
        print(f"R05A_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={done}/5", flush=True)
        if done < len(STEPS):
            require(not receipt.exists(), "Previously accepted file differs")
            evidence.unchanged()
            provider = day.team_headers(facts[2], day.DATES[1])[0][0]
            r1.launch_and_wait(path, operator_guide(provider, done))
            raw, snapshots, done = verify(path, facts, menu, pid, original)
        require(done == len(STEPS), "Partial R05A. Preserve all evidence.")
        evidence.unchanged()
        audit = engine.replay(facts, engine.history(path))[1]
        events = [dict(decision=decision, session=a.target_session_id, date=a.replacement_date.isoformat(),
                       provider=a.replacement_therapist_id, clock=a.replacement_time.isoformat())
                  for decision,a in audit]
        result = dict(**binding, cover_events=events, sha256=r1.digest(raw), history=snapshots,
                      reviewed_return=True, weekly_unchanged=True)
        if receipt.exists():
            require(json.loads(evidence.read(receipt.name, 65536)) == result, "R05A receipt differs")
        else:
            r2.write_json(receipt, result)
        print("R05A_COVER_EXERCISE_ACCEPTED=YES")
        print("KEEP_R05A_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R04E_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r04e", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r04e, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R05A=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
