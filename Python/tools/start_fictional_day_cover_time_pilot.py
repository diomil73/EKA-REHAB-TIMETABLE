"""R05B isolated alternate-time coverage exercise with a fictional, view-only substitute."""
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
from tools import pilot_day_cover_time as engine
from tools import start_fictional_day_cover_pilot as r05a

r4d, r1, r2, r3, day = r4e.r4d, r4e.r1, r4e.r2, r4e.r3, r4e.day
parent, patient, controls, require = r4e.parent, r4e.patient, r4e.controls, r4e.require
STEPS = ("WINDOW|B1|08:30-11:30", "COVER|B5|11:30", "REFRESH", "RETURN|B1|10:45", "CLEAR|B1|DAY")
EXPECTED = (2,1,1,1,0)
DATES = (1,) * len(STEPS)
COVERS = (0,1,1,0,0)
SCOPE, VERSION, PREVIOUS = "PT_COVER_TIME_1", "5B", "R05A"
ACCEPTED = "R05B_COVER_TIME_EXERCISE_ACCEPTED=YES"
BUTTON, MACRO = r05a.BUTTON, r05a.MACRO
ALLOWED = r05a.ALLOWED
PICK = r"""
    If Left$(dayAction, 8) = "OPTIONS|" Then
        Dim coverClock As String
        coverClock = Trim$(InputBox(ReadUtf8Text(folder & "\options.txt"), "Αναπλήρωση ΦΘ"))
        If Len(coverClock) = 0 Then GoTo Done
        If Not (coverClock Like "##:##") Then Err.Raise 5, , "Δώστε ώρα σε μορφή ΩΩ:ΛΛ."
        dayAction = "COVER|" & Mid$(dayAction, 9) & "|" & coverClock
        WriteUtf8Text folder & "\request.txt", dayAction
        rc = CreateObject("WScript.Shell").Run(commandLine, 0, True)
        If rc <> 0 Then
            If fso.FileExists(folder & "\error.txt") Then Err.Raise 5, , ReadUtf8Text(folder & "\error.txt")
            Err.Raise 5, , "Αποτυχία ελέγχου αναπλήρωσης."
        End If
    End If
"""


def source():
    code = r05a.source()
    marker = r'    parts = Split(ReadUtf8Text(folder & "\plan.txt"), vbTab)'
    for old, new in (("pilot_day_cover.py", "pilot_day_cover_time.py"),
                     ('RenderPilotDay "COVER|"', 'RenderPilotDay "OPTIONS|"'),
                     (marker, PICK.lstrip("\n") + marker)):
        require(code.count(old) == 1, "R05A bridge changed")
        code = code.replace(old, new)
    return code


def inspect(book, menu, *, build=source):
    parent.inspect(book, menu, allowed=ALLOWED, code=build(),
                   extra=r4d.r4c.panel.EXTRA + r4d.EXTRA + ((BUTTON, MACRO),))
    sheet = book.Worksheets(day.SHEET)
    r4d.check_day_toolbar(sheet)
    shape = sheet.Shapes(BUTTON)
    require(shape.Top >= sheet.Range("A20").Top and shape.Top+shape.Height <= sheet.Range("A21").Top
            and shape.Left >= sheet.Range("C20").Left and shape.Left+shape.Width <= sheet.Range("E20").Left,
            "Cover control outside panel")


def install(book, menu, *, prior=r05a, build=source, inspector=inspect):
    project = book.VBProject
    require(r1.form_equivalent(prior.source(), r1.code_text(project, controls.MODULE)), "Unexpected parent")
    for name, allowed in zip(("MASTER_SCHEDULE", day.SHEET), r05a.ALLOWED):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count)+1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) and shape.OnAction:
                binding = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(binding, "Unexpected parent control")
                shape.OnAction = binding
    r3.replace_code(project.VBComponents(controls.MODULE), build())
    r4d.layout_day_toolbar(sheet)
    inspector(book, menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "Cover install save failed")


def bind(root, name, *, previous=r05a, expected_name=engine.PARENT,
         grandparent=engine.cover.PARENT, scope="PT_COVER_1", version="5A"):

    require(name == expected_name, "Expected accepted parent pilot")
    evidence, prior, facts, menu, pid, original = previous.bind(root, grandparent)
    manifest = dict(scope=scope, release=version, parent=grandparent,
                    parent_sha256=r1.digest(prior), fictional_only=True, production_acceptance=False,
                    workbook=name)
    stem = Path(name).stem
    require(json.loads(evidence.read(stem+".json", 65536)) == manifest, "Wrong parent manifest")
    raw = evidence.read(name)
    receipt = json.loads(evidence.read(stem+"-exercise-accepted.json", 65536))
    require(receipt.get("sha256") == r1.digest(raw), "Parent digest mismatch")
    saved, snapshots, done = previous.verify(root/name, facts, menu, pid, original)
    rows = engine.history(root/name)
    audit = engine.replay(facts, rows)[1]
    events = [dict(decision=decision, session=a.target_session_id, date=a.replacement_date.isoformat(),
                   provider=a.replacement_therapist_id, clock=a.replacement_time.isoformat())
              for decision,a in audit]
    expected = dict(**manifest, cover_events=events, sha256=r1.digest(raw), history=snapshots,
                    reviewed_return=True, weekly_unchanged=True)
    require(raw == saved and done == len(previous.STEPS) and json.dumps(receipt, sort_keys=True) == json.dumps(expected, sort_keys=True),
            "Incomplete parent acceptance")
    evidence.unchanged()
    return evidence, raw, facts, menu, pid, rows


def verify(path, facts, menu, pid, original, *, spec=None):
    spec = spec or sys.modules[__name__]
    steps = spec.STEPS
    raw, snapshots, rows, view = parent.verify_grid(path, facts, menu, pid, original,
                                                     engine=engine, inspector=spec.inspect)
    patient.check_panel(path, view)
    done = 0
    evidence = r2._Evidence(path.parent)
    for i, (date, action, folder, _) in enumerate(rows[len(original):], len(original)):
        require(not engine.interval.base.EDIT.fullmatch(action), "Legacy action not allowed")
        staged = path.parent / folder / "staged.xlsm"
        state = engine.project(staged, facts, rows[:i+1])
        patient.check_panel(staged, state)
        if action.startswith("COVER|"):
            parts = action.split("|")
            require(len(parts) == 3, "Missing cover time")
            prompt = engine.choices(facts, rows[:i], "OPTIONS|" + parts[1])
            require(evidence.read(folder+"/options.txt", 4096).decode("utf-8-sig") == prompt,
                    "Saved time choices differ")
        message = engine.preview(facts, rows[:i], action)
        if message:
            actual = evidence.read(folder+"/preview.txt", 4096).decode("utf-8-sig")
            require(actual == message, "Saved confirmation differs from dated preview")
        covers = engine.replay(facts, rows[:i+1])[0]
        print(f"R0{spec.VERSION}_EVENT={date} {action} PENDING={state.pending_count} COVERS={len(covers)}")
        if action == steps[0]:
            done = 0
        if done < len(steps) and action == steps[done] and date == day.DATES[spec.DATES[done]].isoformat():
            require(state.pending_count == spec.EXPECTED[done]
                    and len(covers) == spec.COVERS[done]
                    and state.route_labels == (spec.COVERS[done] if spec.DATES[done] == 1 else 0),
                    "Unexpected coverage or pending count")
            done += 1
        elif action not in (*day.ACTIONS, "REFRESH"):
            done = 0
    if done == len(steps):
        clean = engine.plain(rows)
        _, windows, pending, _ = engine.interval.replay(facts, clean)
        _, week, active, _ = patient.replay(facts, engine.interval.base.stripped(engine.interval.normalized(clean)))
        before = patient.replay(facts, engine.interval.base.stripped(engine.interval.normalized(engine.plain(original))))[1]
        require(not windows and not pending and not active and not engine.replay(facts, rows)[0]
                and week == before, "Schedule differs after coverage review")
    evidence.unchanged()
    return raw, snapshots, done


def operator_guide(provider, done):
    steps = (provider+" → Απουσία ΦΘ → 08:30-11:30 → Ναι",
             "Εκκρεμής ΦΘ 10:45 → Αναπλήρωση ΦΘ κάτω από το πρόγραμμα → 11:30 → έλεγχος πρότασης → Ναι",
             "Ανανέωση → η αναπλήρωση παραμένει στις 11:30",
             provider+" → Επιστροφή ΦΘ → 1 → 10:45 → έλεγχος αλλαγής → Ναι",
             provider+" → Επιστροφή ΦΘ → 2 → Ναι")
    return "\n".join(("MASTER → Ημερήσιο πρόγραμμα → Τρίτη 24/11", *steps[done:], "MASTER → Save & Exit"))


def run(root, name, resume, *, spec=None):
    spec = spec or sys.modules[__name__]
    label = "R0" + spec.VERSION
    evidence, data, facts, menu, pid, original = spec.bind(root, name)
    try:
        base = dict(scope=spec.SCOPE, release=spec.VERSION, parent=name, parent_sha256=r1.digest(data),
                    fictional_only=True, production_acceptance=False)
        matches = []
        for candidate in root.glob(r1.PREFIX + "*.json"):
            filename = candidate.with_suffix(".xlsm").name
            if re.fullmatch(r3.FILENAME, filename):
                meta = json.loads(r2._Evidence(root).read(candidate.name, 65536))
                if meta == dict(base, workbook=filename):
                    matches.append(filename)
        if resume:
            require(resume in matches, f"Unknown {label} copy")
        else:
            require(len(matches) <= 1, "Multiple copies. Specify --resume")
            resume = next(iter(matches), None)
        path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
        print(f"{label}_PILOT_FILE=" + str(path), flush=True)
        binding = dict(**base, workbook=path.name)
        receipt = root / (path.stem + "-exercise-accepted.json")
        manifest = path.with_suffix(".json")
        if not resume:
            require(not manifest.exists() and not receipt.exists(), "Manifest already exists")
            with path.open("xb") as stream:
                stream.write(data)
            require(path.read_bytes() == data, "Copy differs")
            r1.open_native(path, read_only=False, action=lambda book: spec.install(book, menu))
            r2.write_json(manifest, binding)
        require(json.loads(evidence.read(manifest.name, 65536)) == binding, f"{label} manifest differs")
        raw, snapshots, done = spec.verify(path, facts, menu, pid, original)
        print(f"{label}_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={done}/{len(spec.STEPS)}", flush=True)
        if done < len(spec.STEPS):
            require(not receipt.exists(), "Previously accepted file differs")
            evidence.unchanged()
            provider = day.team_headers(facts[2], day.DATES[1])[0][0]
            r1.launch_and_wait(path, spec.operator_guide(provider, done))
            raw, snapshots, done = spec.verify(path, facts, menu, pid, original)
        require(done == len(spec.STEPS), f"Partial {label}. Preserve all evidence.")
        evidence.unchanged()
        audit = engine.replay(facts, engine.history(path))[1]
        events = [dict(decision=decision, session=a.target_session_id, date=a.replacement_date.isoformat(),
                       provider=a.replacement_therapist_id, clock=a.replacement_time.isoformat())
                  for decision,a in audit]
        result = dict(**binding, cover_events=events, sha256=r1.digest(raw), history=snapshots,
                      reviewed_return=True, weekly_unchanged=True)
        if receipt.exists():
            require(json.loads(evidence.read(receipt.name, 65536)) == result, f"{label} receipt differs")
        else:
            r2.write_json(receipt, result)
        print(spec.ACCEPTED)
        print(f"KEEP_{label}_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print(f"ACCEPTED_{spec.PREVIOUS}_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r05a", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r05a, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R05B=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
