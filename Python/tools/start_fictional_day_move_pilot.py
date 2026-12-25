"""Extend a verified fictional R04 copy with isolated one-day PT time changes."""
import argparse
import json
from pathlib import Path
import re
import sys
import traceback
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools import start_fictional_day_pilot as r4
from tools import pilot_day_move as moves

r1, r2, r3, day, controls = r4.r1, r4.r2, r4.r3, r4.day, r4.controls
require = r4.require
PARENT = moves.PARENT
R03 = "DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm"
MACRO = "PilotMoveTodayOnly"
ALLOWED = (controls.ALLOWED[0], controls.ALLOWED[1] | {MACRO})
STEPS = ("MOVE|B5|11:30", "TOMORROW", "TODAY", "REFRESH")

VBA = r'''
Public Sub PilotMoveTodayOnly()
    Dim chosen As Range, newClock As String, prompt As String
    If dayBusy Then Exit Sub
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If ActiveSheet.Name <> "THERAPIST_DAILY" Then Exit Sub
    Set chosen = ActiveCell
    If Intersect(chosen, ActiveSheet.Range("B2:J8,B12:J18")) Is Nothing Then GoTo PickCell
    If chosen.HasFormula Or Len(CStr(chosen.Value2)) = 0 Then GoTo PickCell
    prompt = "Μόνο για την ημέρα που βλέπετε" & vbCrLf & _
             ActiveSheet.Shapes("R04Label0").TextFrame2.TextRange.Text & vbCrLf & _
             CStr(chosen.Value2) & vbCrLf & "Νέα ώρα (ΩΩ:ΛΛ)" & vbCrLf & _
             "08:30, 09:15, 10:00, 10:45, 11:30, 12:15, 13:00"
    newClock = Trim$(InputBox(prompt, "Αλλαγή ώρας ΦΘ"))
    If Len(newClock) = 0 Then Exit Sub
    If Not (newClock Like "##:##") Then
        MsgBox "Χρησιμοποιήστε μορφή ΩΩ:ΛΛ.", vbExclamation
        Exit Sub
    End If
    RenderPilotDay "MOVE|" & chosen.Address(False, False) & "|" & newClock
    Exit Sub
PickCell:
    MsgBox "Επιλέξτε πρώτα το κελί της συνεδρίας ΦΘ.", vbInformation
End Sub
'''


def source():
    code = controls.source(sys.executable)
    require(code.count("pilot_day_check.py") == 1, "R04 bridge changed")
    return code.replace("pilot_day_check.py", "pilot_day_move.py") + "\n" + VBA.strip()


def bind(root, name):
    require(name == PARENT, "Expected the accepted PT_TEAM_1 pilot")
    evidence, parent, facts, menu, pid = r4.bind_parent(root, R03)
    stem = Path(name).stem
    manifest = dict(scope=day.PT_SCOPE, week=day.DATES[0].isoformat(), release=4,
                    workbook=name, fictional_only=True, parent=R03,
                    parent_sha256=r1.digest(parent), production_acceptance=False)
    require(json.loads(evidence.read(stem + ".json", 65536)) == manifest, "Wrong R04 manifest")
    receipt = json.loads(evidence.read(stem + "-exercise-accepted.json", 65536))
    data = evidence.read(name)
    require(receipt.get("sha256") == r1.digest(data), "R04 digest mismatch")
    rows, raw = r4.verify_saved(root / name, facts, menu, pid, evidence)
    require(raw == data and r4.progress(rows) == len(r4.STEPS), "Incomplete R04")
    snapshots = r4.verify_events(root, rows, facts, evidence)
    expected = dict(**manifest, sha256=r1.digest(raw), history=snapshots, dated_views=True,
                    refresh=True, empty_day=True, return_today=True)
    require(json.dumps(receipt, sort_keys=True) == json.dumps(expected, sort_keys=True),
            "R04 acceptance receipt differs")
    evidence.unchanged()
    return evidence, data, facts, menu, pid, rows


def verify_module(expected, actual, release):
    """Keep strict literal/structure checks. Report location without dumping workbook code."""
    if r1.form_equivalent(expected, actual):
        return

    def lines(source):
        return [s.strip() for s in source.replace("\r\n", "\n").replace("\r", "\n").strip().split("\n")]

    left, right = lines(expected), lines(actual)
    for i in range(max(len(left), len(right))):
        old = left[i] if i < len(left) else ""
        new = right[i] if i < len(right) else ""
        if not r1.form_equivalent(old, new):
            pos = next((j for j, (a, b) in enumerate(zip(old, new)) if a.casefold() != b.casefold()),
                       min(len(old), len(new)))
            if old.casefold() == new.casefold():
                pos = next((j for j, (a, b) in enumerate(zip(old, new)) if a != b), pos)

            def point(line):
                return f"U+{ord(line[pos]):04X}" if pos < len(line) else "EOL"

            raise RuntimeError(f"{release} VBA readback mismatch MODULE={controls.MODULE} "
                               f"LINE={i+1} COLUMN={pos+1} EXPECTED={point(old)} ACTUAL={point(new)} "
                               f"LINES={len(left)}/{len(right)}")
    raise RuntimeError(f"{release} VBA readback mismatch MODULE={controls.MODULE} LINES={len(left)}/{len(right)}")


def inspect(book, menu, *, allowed=ALLOWED, code=None, extra=()):
    r3.check_staff_code(book, menu)
    r2.inspect_form(book, r2.form_source(sys.executable), menu, day_actions=allowed)
    verify_module(code or source(), r1.code_text(book.VBProject, controls.MODULE),
                  "R04C" if code is not None else "R04B")
    sheet = book.Worksheets(day.SHEET)
    buttons = [("R04Button" + str(i), m) for i, m in enumerate(controls.MACROS)]
    for name, macro in buttons + [("R04Check", controls.CHECK), ("R04BMove", MACRO)] + list(extra):
        shape = sheet.Shapes(name)
        require(int(shape.Visible) and shape.OnAction and
                r1.verify_pilot_action(shape.OnAction, {macro}, str(book.Name)), "Wrong button " + name)


def daily_clocks(sheet, *, install=False):
    """Use literal display labels only in this fictional grid, independent of Excel locale."""
    for _, first, last in day.THERAPIST_DAILY_BLOCKS:
        for row, clock in zip(range(first, last + 1), day.THERAPIST_DAILY_TIMES, strict=True):
            address = f"A{row}"
            cell = sheet.Range(address)
            label = clock.strftime("%H:%M")
            require(not cell.HasFormula and day._excel_time(cell.Value2) == clock,
                    f"Unexpected clock at {address}")
            if install:
                cell.NumberFormat = "@"
                cell.Value2 = label
            require(cell.Value2 == label and cell.Text == label,
                    f"Clock display at {address}: expected {label}, got {cell.Text!r}")


def report_steps(rows, prefix):
    for date, action, _, _ in rows:
        print(f"{prefix}_EVENT={date} {action}", flush=True)
    done = progress(rows)
    print(f"{prefix}_COMPLETED={done}/4 NEXT={STEPS[done] if done < 4 else 'DONE'}", flush=True)
    return done


def install(book, menu):
    project = book.VBProject
    require(r1.form_equivalent(controls.source(sys.executable), r1.code_text(project, controls.MODULE)),
            "Unexpected R04 code")
    for name, allowed in zip(("MASTER_SCHEDULE", day.SHEET), controls.ALLOWED):
        sheet = book.Worksheets(name)
        for i in range(1, int(sheet.Shapes.Count)+1):
            shape = sheet.Shapes(i)
            if int(shape.Visible) and shape.OnAction:
                binding = r1.bind_pilot_action(shape.OnAction, allowed, str(book.Name))
                require(binding, "Unexpected R04 control")
                shape.OnAction = binding
    daily_clocks(sheet, install=True)
    r3.replace_code(project.VBComponents(controls.MODULE), source())
    controls._add_navigation_button(sheet, name="R04BMove", caption="Αλλαγή ώρας",
        macro=r1.bind_pilot_action(MACRO, ALLOWED[1], str(book.Name)),
        left=570, top=float(sheet.Range("A9").Top)+6, width=100)
    inspect(book, menu)
    book.Worksheets("MASTER_SCHEDULE").Activate()
    book.Save()
    require(book.Saved, "R04B installation save failed")


def progress(rows):
    completed = 0
    days = (0, 1, 0, 0)
    for date, action, _, _ in rows:
        if action.startswith("MOVE|"):
            completed = 0
        if (completed < len(STEPS) and action == STEPS[completed]
                and date == day.DATES[days[completed]].isoformat()):
            completed += 1
        elif action == "TODAY" and completed in (1, 3):
            continue  # re-entering the daily view after a partial Save & Exit
        elif action != "REFRESH":
            completed = 0
    return completed


def verify_grid(path, facts, menu, pid, original, *, engine=moves, inspector=inspect):
    evidence = r2._Evidence(path.parent)
    raw = evidence.read(path.name)
    r1.validate_package(raw)
    require(day.facts(path, pt_team=True) == facts, "Underlying schedule, registry or staff changed")
    rows = engine.history(path)
    require(rows[:len(original)] == original, "R04 history changed")
    view = engine.project(path, facts, rows)
    day.check_saved(path, view)
    r2.assert_application_contract(path)

    def check(book):
        inspector(book, menu)
        r3.native_staff(book, *facts[2:5])
        r3.verify_projection(book, pid, facts[1])
        sheet = book.Worksheets(day.SHEET)
        daily_clocks(sheet)
        names = ["R04Label0", "R04Label1"] + ["R04Button" + str(i) for i in range(5)]
        require(tuple(str(sheet.Shapes(n).TextFrame2.TextRange.Text) for n in names)
                == view.fields()[2:], "R04B date labels differ")
    r1.open_native(path, read_only=True, action=check)
    result = r4.verify_therapist_daily_native_readonly(path, expected_provider_headers=view.headers,
                                                       expected_cells=view.cells)
    occupied = view.count + getattr(view, "route_labels", 0)
    require(result.workbook_sha256 == r1.digest(raw) and result.occupied_grid_cells == occupied,
            "Final saved projection differs")
    snapshots = []
    for i in range(len(original), len(rows)):
        date, action, folder, count = rows[i]
        prefix = folder + "/"
        before, staged = (path.parent / folder / n for n in ("before.xlsm", "staged.xlsm"))
        a, b = evidence.read(prefix+"before.xlsm"), evidence.read(prefix+"staged.xlsm")
        for file, binary, events in ((before, a, rows[:i]), (staged, b, rows[:i+1])):
            r1.validate_package(binary)
            require(engine.history(file) == events and day.facts(file, pt_team=True) == facts,
                    "Unexpected changes in R04B evidence")
            day.check_saved(file, engine.project(file, facts, events))
        expected = engine.project(before, facts, rows[:i], action)
        require((date, count) == (expected.date, str(expected.count))
                and evidence.read(prefix+"request.txt", 64).decode("utf-8-sig") == action
                and evidence.read(prefix+"plan.txt", 65536).decode("utf-8-sig") == expected.wire(),
                "Saved move or calculated programme differs")
        snapshots.append(dict(folder=folder, date=date, action=action,
                              before_sha256=r1.digest(a), staged_sha256=r1.digest(b)))
    evidence.unchanged()
    return raw, snapshots, rows, view


def verify(path, facts, menu, pid, original):
    raw, snapshots, rows, view = verify_grid(path, facts, menu, pid, original)
    done = report_steps(rows[len(original):], "R04B")
    if done == len(STEPS):
        _, week = moves.replay(facts, rows)
        baseline = day.week(facts[1], facts[0], facts[5], team=facts[2])
        require(week[1:] == baseline[1:] and week[0] == moves.move(
                baseline[0], day.DATES[0], view.headers, "B5", "11:30"), "Other changes found")
    return raw, snapshots, done


def run(root, name, resume):
    evidence, data, facts, menu, pid, original = bind(root, name)
    try:
        base = dict(scope="PT_MOVE_2", release="4B", parent=name, parent_sha256=r1.digest(data),
                    fictional_only=True, production_acceptance=False)
        matches = []
        for candidate in root.glob(r1.PREFIX + "*.json"):
            filename = candidate.with_suffix(".xlsm").name
            if re.fullmatch(r3.FILENAME, filename):
                meta = json.loads(r2._Evidence(root).read(candidate.name, 65536))
                if meta == dict(base, scope="PT_MOVE_1", workbook=filename):
                    # Read only the old log for diagnosis. Never use it to authorize the new copy.
                    print("PRESERVED_R04B=" + filename, flush=True)
                    old = r2._Evidence(root)
                    old.read(filename)
                    rows = moves.history(root / filename)
                    old.unchanged()
                    require(rows[:len(original)] == original, "Old R04 history differs")
                    report_steps(rows[len(original):], "PREVIOUS_R04B")
                if meta.get("scope") == base["scope"] and meta.get("parent") == name:
                    matches.append(filename)
        if resume:
            require(resume in matches, "Unknown R04B copy")
        else:
            require(len(matches) <= 1, "Multiple copies. Specify --resume")
            resume = next(iter(matches), None)
        path = root / (resume or r1.PREFIX + uuid4().hex[:12] + ".xlsm")
        print("R04B_PILOT_FILE=" + str(path), flush=True)
        binding = dict(**base, workbook=path.name)
        receipt = root / (path.stem + "-exercise-accepted.json")
        manifest = path.with_suffix(".json")
        require(not receipt.exists(), "R04B already accepted. Preserve it.")
        if not resume:
            require(not manifest.exists(), "Manifest already exists")
            with path.open("xb") as stream:
                stream.write(data)
            require(path.read_bytes() == data, "Copy differs")
            r1.open_native(path, read_only=False, action=lambda book: install(book, menu))
            r2.write_json(manifest, binding)
        require(json.loads(evidence.read(manifest.name, 65536)) == binding, "R04B manifest differs")
        raw, snapshots, done = verify(path, facts, menu, pid, original)
        print(f"R04B_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS={done}", flush=True)
        print("R04B_CLOCK_DISPLAY=OK A5=10:45 A6=11:30", flush=True)
        if done < len(STEPS):
            evidence.unchanged()
            instructions = ("B5 > Change time 11:30 > Tomorrow > Today > Refresh",
                            "Tomorrow > Today > Refresh", "Refresh", "Refresh")
            r1.launch_and_wait(path, "Daily programme > " + instructions[done] + " > MASTER > Save & Exit")
            raw, snapshots, done = verify(path, facts, menu, pid, original)
        require(done == len(STEPS), "Partial R04B. Keep all evidence.")
        evidence.unchanged()
        r2.write_json(receipt, dict(**binding, sha256=r1.digest(raw), history=snapshots,
                                    dated_move=True, weekly_unchanged=True))
        print("R04B_MOVE_EXERCISE_ACCEPTED=YES")
        print("KEEP_R04B_PILOT=" + str(path))
    finally:
        evidence.unchanged()
        print("ACCEPTED_R04_UNCHANGED=YES")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r04", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        run(ROOT / "Excel" / "previews", args.from_r04, args.resume)
        return 0
    except Exception:
        traceback.print_exc()
        print("R04B=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
