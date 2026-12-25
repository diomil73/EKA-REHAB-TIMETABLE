"""Install R04D in a separate fictional workbook. No production Apply or replacement."""
import argparse
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_patient_pilot as r4c
from tools import pilot_day_therapist as engine

parent, patient, day = r4c.parent, r4c.patient, r4c.day
r1, r2, r3, controls, require = r4c.r1, r4c.r2, r4c.r3, r4c.controls, r4c.require
EXTRA = (("R04DAway", "PilotPTAway"), ("R04DBack", "PilotPTBack"),
         ("R04DHistory", "PilotPTChanges"))
ALLOWED = (r4c.ALLOWED[0], r4c.ALLOWED[1] | {macro for _, macro in EXTRA})
STEPS = ("AWAY|B1", "WED", "TODAY", "REFRESH", "BACK|B1")
VBA = '''
Private Sub PilotPTStatus(ByVal operation As String)
    Dim chosen As Range
    If dayBusy Then Exit Sub
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If ActiveSheet.Name <> "THERAPIST_DAILY" Then Exit Sub
    Set chosen = ActiveCell
    If Intersect(chosen, ActiveSheet.Range("B1:J1,B11:J11")) Is Nothing Then GoTo PickHeader
    If chosen.HasFormula Or Len(CStr(chosen.Value2)) = 0 Then GoTo PickHeader
    RenderPilotDay operation & "|" & chosen.Address(False, False)
    Exit Sub
PickHeader:
    MsgBox "Επιλέξτε το όνομα του φυσικοθεραπευτή στην κεφαλίδα.", vbInformation
End Sub

Public Sub PilotPTAway()
    PilotPTStatus "AWAY"
End Sub

Public Sub PilotPTBack()
    PilotPTStatus "BACK"
End Sub

Public Sub PilotPTChanges()
    If dayBusy Then Exit Sub
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If ActiveSheet.Name <> "THERAPIST_DAILY" Then Exit Sub
    Application.Goto ActiveSheet.Range("A20"), True
End Sub
'''


def source():
    code = r4c.source()
    require(code.count("pilot_day_patient.py") == 1, "Unexpected R04C source")
    return code.replace("pilot_day_patient.py", "pilot_day_therapist.py") + "\n" + VBA


def inspect(book, menu):
    parent.inspect(book, menu, allowed=ALLOWED, code=source(), extra=r4c.panel.EXTRA + EXTRA)


# Only apply on a fresh child copy, never on a previously accepted workbook.
TOOLBAR_ROWS = (
    tuple((f"R04Button{i}", 77) for i in range(5)) +
    (("R04Button5", 78), ("R04DHistory", 73), ("R04BMove", 100), ("R04CABSENT", 96), ("R04DAway", 90)),
    (("R04Label0", 150), ("R04Label1", 117), ("R04Check", 115),
     ("ekaToolbar_BackToMaster", 80), ("ekaToolbar_ExitApp", 80),
     ("R04CCANCEL", 96), ("R04CRESTORE", 96), ("R04DBack", 90)),
)


def _toolbar_rows(sheet):
    top, middle, bottom = (float(sheet.Range(cell).Top) for cell in ("A9", "A10", "A11"))
    require(middle - top >= 28 and bottom - middle >= 28,
            f"Daily toolbar rows too short: {top:.2f}/{middle:.2f}/{bottom:.2f}")
    return ((top, middle), (middle, bottom))


def _position(shape, axis, target):
    # Some Excel configurations round absolute assignments on scaled sheets.
    setattr(shape, axis, target)
    for _ in range(2):
        delta = target - float(getattr(shape, axis))
        if abs(delta) <= 0.75:
            return
        getattr(shape, "Increment" + axis)(delta)


def layout_day_toolbar(sheet):
    sheet.Activate()
    for address in ("A9", "A10"):
        row = sheet.Range(address).EntireRow
        row.Hidden = False
        row.RowHeight = 38
    for (top, bottom), buttons in zip(_toolbar_rows(sheet), TOOLBAR_ROWS):
        left = 4
        for name, width in buttons:
            shape = sheet.Shapes(name)
            shape.Placement = 3
            shape.Visible = -1
            shape.LockAspectRatio = 0
            shape.Width = width
            shape.Height = 24
            _position(shape, "Left", left)
            _position(shape, "Top", (top + bottom - float(shape.Height)) / 2)
            left += width + 4
    check_day_toolbar(sheet)


def check_day_toolbar(sheet):
    sheet.Activate()
    bounds = []
    for (top, bottom), buttons in zip(_toolbar_rows(sheet), TOOLBAR_ROWS):
        for name, width in buttons:
            shape = sheet.Shapes(name)
            x, y = float(shape.Left), float(shape.Top)
            w, h = float(shape.Width), float(shape.Height)
            right, base = x + w, y + h
            require(shape.Visible and top <= y < base <= bottom and 0 <= x < right <= 865
                    and abs(w-width) <= 1 and abs(h-24) <= 1,
                    f"Invalid daily control bounds: {name} visible={shape.Visible} "
                    f"x={x:.2f} y={y:.2f} width={w:.2f} height={h:.2f} "
                    f"row_top={top:.2f} row_bottom={bottom:.2f}")
            for other, x0, y0, x1, y1 in bounds:
                require(right <= x0 or x1 <= x or base <= y0 or y1 <= y,
                        f"Daily controls overlap: {other} / {name}")
            bounds.append((name, x, y, right, base))


def install(book, menu):
    project = book.VBProject
    require(r1.form_equivalent(r4c.source(), r1.code_text(project, controls.MODULE)), "Unexpected R04C")
    for name, allowed in zip(("MASTER_SCHEDULE", day.SHEET), r4c.ALLOWED):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count)+1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) and shape.OnAction:
                binding = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(binding, "Unexpected R04C control")
                shape.OnAction = binding
    r3.replace_code(project.VBComponents(controls.MODULE), source())
    sheet.Shapes("R04CRESTORE").TextFrame2.TextRange.Text = "Αναίρεση κελιού"
    for i in range(1, 9):
        sheet.Shapes("R04CUndo"+str(i)).TextFrame2.TextRange.Text = "Αναίρεση γραμμής"
    sheet.Shapes("R04CPatientAll").TextFrame2.TextRange.Text = "Όλες οι αλλαγές ασθενών"
    for (name, macro), caption in zip(EXTRA,
            ("Απουσία ΦΘ", "Επιστροφή ΦΘ", "Ιστορικό")):
        controls._add_navigation_button(sheet, name=name, caption=caption,
            macro=r1.bind_pilot_action(macro, ALLOWED[1], str(book.Name)),
            left=4, top=float(sheet.Range("A9").Top)+6, width=90)
    layout_day_toolbar(sheet)
    inspect(book, menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R04D install save failed")


def bind(root, name):
    require(name == engine.PARENT, "Expected accepted R04C pilot")
    evidence, prior, facts, menu, pid, original = r4c.bind(root, patient.PARENT)
    manifest = dict(scope="PT_PATIENT_1", release="4C", parent=patient.PARENT,
                    parent_sha256=r1.digest(prior), fictional_only=True, production_acceptance=False,
                    workbook=name)
    stem = Path(name).stem
    require(json.loads(evidence.read(stem+".json", 65536)) == manifest, "Wrong R04C manifest")
    raw = evidence.read(name)
    receipt = json.loads(evidence.read(stem+"-exercise-accepted.json", 65536))
    require(receipt.get("sha256") == r1.digest(raw), "R04C digest mismatch")
    saved, snapshots, done = r4c.verify(root/name, facts, menu, pid, original)
    rows = patient.history(root/name)
    changes = patient.replay(facts, rows)[3]
    records = json.loads(json.dumps([row for edit in changes for row in edit.records()], default=str))
    expected = dict(**manifest, patient_events=records, sha256=r1.digest(raw), history=snapshots,
                    patient_absence=True, session_cancellation=True, restored=True, weekly_unchanged=True)
    require(raw == saved and done == 8 and json.dumps(receipt, sort_keys=True) == json.dumps(expected, sort_keys=True),
            "Incomplete R04C acceptance")
    evidence.unchanged()
    return evidence, raw, facts, menu, pid, rows


def progress(rows):
    done = 0
    for date, action, _, _ in rows:
        if action == STEPS[0]:
            done = 0
        if done < len(STEPS) and action == STEPS[done] and date == day.DATES[int(done != 1)].isoformat():
            done += 1
        elif action not in (*day.ACTIONS, "REFRESH"):
            done = 0
    return done


def verify(path, facts, menu, pid, original):
    raw, snapshots, rows, view = parent.verify_grid(path, facts, menu, pid, original,
                                                     engine=engine, inspector=inspect)
    patient.check_panel(path, view)
    recent = rows[len(original):]
    done = progress(recent)
    for i, (date, action, folder, _) in enumerate(recent, len(original)):
        staged = path.parent / folder / "staged.xlsm"
        state = engine.project(staged, facts, rows[:i+1])
        patient.check_panel(staged, state)
        print(f"R04D_EVENT={date} {action} PENDING={state.pending_count}")
        if action == "AWAY|B1" and date == day.DATES[1].isoformat():
            require(state.pending_count == 2, "Expected two pending Tuesday sessions")
    if done == len(STEPS):
        _, away, pending, audit = engine.replay(facts, rows)
        _, week, active, _ = patient.replay(facts, engine.stripped(rows))
        require(not away and not pending and not active and week == patient.replay(facts, original)[1],
                "Schedule differs after return")
    return raw, snapshots, done


def operator_guide(provider, done):
    header = f'Πατήστε το όνομα «{provider}» στην πρώτη μπλε κεφαλίδα δεξιά από τις ώρες'
    steps = (header + " → Απουσία ΦΘ → Ναι",
             "Δευτέρα (23/11) → καμία εκκρεμότητα",
             "Σήμερα (24/11) → δύο εκκρεμότητες",
             "Ανανέωση → παραμένουν δύο",
             header + " → Επιστροφή ΦΘ → Ναι")
    return "\n".join(("MASTER → Ημερήσιο πρόγραμμα", *steps[done:], "MASTER → Save & Exit"))


def run(root, name, resume):
    evidence, data, facts, menu, pid, original = bind(root, name)
    try:
        base = dict(scope="PT_AWAY_1", release="4D", parent=name, parent_sha256=r1.digest(data),
                    fictional_only=True, production_acceptance=False)
        matches = []
        for candidate in root.glob(r1.PREFIX + "*.json"):
            filename = candidate.with_suffix(".xlsm").name
            if re.fullmatch(r3.FILENAME, filename):
                meta = json.loads(r2._Evidence(root).read(candidate.name, 65536))
                if meta == dict(base, workbook=filename):
                    matches.append(filename)
        if resume:
            require(resume in matches, "Unknown R04D copy")
        else:
            require(len(matches) <= 1, "Multiple copies. Specify --resume")
            resume = next(iter(matches), None)
        path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
        print("R04D_PILOT_FILE=" + str(path), flush=True)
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
        require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R04D manifest differs")
        raw, snapshots, done = verify(path, facts, menu, pid, original)
        print(f"R04D_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={done}/5", flush=True)
        if done < len(STEPS):
            require(not receipt.exists(), "Previously accepted file differs")
            evidence.unchanged()
            provider = day.team_headers(facts[2], day.DATES[1])[0][0]
            r1.launch_and_wait(path, operator_guide(provider, done))
            raw, snapshots, done = verify(path, facts, menu, pid, original)
        require(done == len(STEPS), "Partial R04D. Preserve all evidence.")
        evidence.unchanged()
        audit = engine.replay(facts, engine.history(path))[3]
        events = [dict(date=date.isoformat(), provider=provider, action=action,
                       sessions=[s.session_id for s in targets]) for date, provider, action, targets in audit]
        result = dict(**binding, therapist_events=events, sha256=r1.digest(raw), history=snapshots,
                      therapist_returned=True, weekly_unchanged=True)
        if receipt.exists():
            require(json.loads(evidence.read(receipt.name, 65536)) == result, "R04D receipt differs")
        else:
            r2.write_json(receipt, result)
        print("R04D_THERAPIST_EXERCISE_ACCEPTED=YES")
        print("KEEP_R04D_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R04C_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r04c", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r04c, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R04D=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
