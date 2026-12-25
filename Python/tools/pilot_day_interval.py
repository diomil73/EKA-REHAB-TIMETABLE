"""Fictional R04E morning PT absence windows and early return."""
from dataclasses import replace
from datetime import time
import json
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import pilot_day_therapist as base
from rehab_core.patient_schedule import _duration_minutes, _intervals_overlap

day, require, patient, moves = base.day, base.require, base.patient, base.moves
PARENT = "DIOMIL_FUNCTIONAL_PILOT_6e1c43927586.xlsm"
CLOCK = r"(?:[01][0-9]|2[0-3]):[0-5][0-9]"
EDIT = re.compile(rf"(WINDOW|RETURN|CLEAR)\|([B-J](?:1|11))\|(DAY|{CLOCK}(?:-{CLOCK})?)")


def normalized(rows):
    return tuple((d, "REFRESH" if EDIT.fullmatch(a) else a, f, n) for d, a, f, n in rows)


def history(path):
    return moves.history(path, normalize=lambda rows: patient.normalize(base.stripped(normalized(rows))))


def check_parent(evidence, root, rows):
    base.check_parent(evidence, root, rows)
    receipt = json.loads(evidence.read(Path(PARENT).stem+"-exercise-accepted.json", 65536))
    require(receipt.get("scope") == "PT_AWAY_1" and receipt.get("parent") == base.PARENT
            and receipt.get("workbook") == PARENT and receipt.get("fictional_only") is True
            and receipt.get("production_acceptance") is False and receipt.get("therapist_returned") is True
            and receipt.get("sha256") == day.r1.digest(evidence.read(PARENT)), "R04D receipt changed")
    prior = base.history(root / PARENT)
    require(prior and rows[:len(prior)] == prior, "R04D events changed")


def change(old, op, value):
    if op == "WINDOW":
        require(old is None, "Υπάρχει ήδη απουσία για τον ΦΘ αυτή την ημέρα.")
        if value == "DAY":
            return time.min, time(23,59)
        require("-" in value, "Χρειάζονται ώρα έναρξης και λήξης.")
        start, end = map(time.fromisoformat, value.split("-"))
        require(start < end, "Η λήξη πρέπει να είναι μετά την έναρξη.")
        return start, end
    require(old is not None, "Δεν υπάρχει απουσία για αυτή την ημέρα.")
    if op == "CLEAR":
        require(value == "DAY", "Invalid correction")
        return None
    require(op == "RETURN" and re.fullmatch(CLOCK, value), "Δώστε ώρα επιστροφής.")
    at = time.fromisoformat(value)
    require(old[0] < at < old[1], "Η πρόωρη επιστροφή πρέπει να είναι μέσα στο διάστημα.")
    return old[0], at


def overlaps(session, window):
    if window is None:
        return False
    start, end = window
    minutes = (end.hour-start.hour)*60 + end.minute-start.minute
    return _intervals_overlap(start, minutes, session.start_time, _duration_minutes(session.treatment))


def replay(facts, rows, request=None):
    events = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    clean = normalized(events)
    plain = base.stripped(clean)
    index, week, active, _ = patient.replay(facts, plain)
    require(index is not None, "Select a date first")
    windows, audit = {}, []
    for pos, (_, cmd, _, _) in enumerate(events):
        match = EDIT.fullmatch(cmd)
        if not match:
            continue
        i, current, marked, _ = patient.replay(facts, plain[:pos+1])
        date = day.DATES[i]
        op, cell, value = match.groups()
        provider = day.team_headers(facts[2], date)[0][ord(cell[0])-66 + (9 if cell.endswith("11") else 0)]
        require(provider and provider in facts[2].therapists, "Επιλέξτε όνομα φυσικοθεραπευτή.")
        key = (date, provider)
        old = windows.get(key)
        new = change(old, op, value)
        if new:
            windows[key] = new
        else:
            del windows[key]
        targets = tuple(s for s in current[i][1] if s.therapist_id == provider and s.session_id not in marked
                        and overlaps(s, old) != overlaps(s, new))
        audit.append((date, provider, cmd, targets))
    pending = tuple(s for s in week[index][1] if s.session_id not in active
                    and overlaps(s, windows.get((day.DATES[index], s.therapist_id))))
    return index, windows, pending, audit


def project(path, facts, rows, request=None):
    events = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    view = base.project(path, facts, normalized(events))
    i, windows, pending, _ = replay(facts, rows, request)
    marks = {patient.address(view.headers, s) for s in pending}
    require(not marks.intersection(view.struck), "Overlapping PT states")
    cells = tuple(replace(c, value="ΕΚΚΡΕΜΕΙ · "+c.value) if c.cell in marks else c for c in view.cells)
    return replace(view, cells=cells, struck=tuple(sorted(set(view.struck) | marks)),
                   pending_count=view.pending_count+len(pending),
                   away_count=view.away_count+sum(d == day.DATES[i] for d, _ in windows))


def preview(facts, rows, request):
    require(not base.EDIT.fullmatch(request), "Use the interval controls")
    if not EDIT.fullmatch(request):
        return base.preview(facts, normalized(rows), request)
    date, provider, cmd, targets = replay(facts, rows, request)[3][-1]
    op, _, value = cmd.split("|")
    title = {"WINDOW":"Απουσία ΦΘ", "RETURN":"Πρόωρη επιστροφή ΦΘ", "CLEAR":"Αναίρεση δήλωσης απουσίας"}[op]
    names = {p.patient_id:p.display_name for p in facts[0]}
    lines = [title, f"{provider} · {date:%d/%m/%Y}"]
    if op != "CLEAR":
        lines.append("Όλο το πρωινό πρόγραμμα" if value == "DAY" else value)
    lines.append("Σε εκκρεμότητα" if op == "WINDOW" else "Επανέρχονται στο πρόγραμμα")
    lines.extend(f"{s.start_time:%H:%M} {s.treatment} · {names[s.patient_id]}" for s in targets)
    if not targets:
        lines.append("Καμία μεταβολή συνεδρίας")
    if op == "RETURN":
        lines.append("Οι προηγούμενες εκκρεμότητες διατηρούνται.")
    lines.append("Επιβεβαίωση;")
    msg = "\r\n".join(lines)
    require(len(msg) < 800, "Preview too long")
    return msg


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
