"""R04C fictional dated absence and department cancellation, using R04B history."""
from dataclasses import dataclass, replace
import json
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools import pilot_day_move as moves
from tools import pilot_patient_effects as effects

day, require = moves.day, moves.require
PARENT = "DIOMIL_FUNCTIONAL_PILOT_d232e4263961.xlsm"
ACTION = re.compile(r"UNDO\|([01]{8})|(TRANSFER|LEAVE|MEDICAL|DEPT|NOSHOW|RESTORE)\|([B-J](?:[2-8]|1[2-8]))\|(HERE|LAST|DAY|PT|ROBOT|BOTH|[0-9]{2}:[0-9]{2}(?:-[0-9]{2}:[0-9]{2})?)")


# Only the persistent application can address a non-PT session directly.
SESSION = re.compile(r"SESSION\|((?:TRANSFER|LEAVE|MEDICAL)\|DAY|(?:MEDICAL|DEPT|NOSHOW|RESTORE)\|HERE)\|([^|]+)")


def fixed_actions(rows):
    anchor = 0
    for date, command, folder, count in rows:
        if command == "ASOF24":
            anchor = 1
            command = "TOMORROW"
        elif anchor and command == "WED":
            command = "TODAY"  # third button becomes Monday after the demo advances
        elif anchor and command in ("TODAY", "TOMORROW"):
            command = day.ACTIONS[anchor + int(command == "TOMORROW")]
        yield date, command, folder, count


def normalize(rows):
    for date, cmd, folder, count in fixed_actions(rows):
        yield date, "REFRESH" if moves.MOVE.fullmatch(cmd) or ACTION.fullmatch(cmd) else cmd, folder, count


def history(path):
    return moves.history(path, normalize=normalize)


def check_parent(evidence, root, rows):
    raw = evidence.read(PARENT)
    receipt = json.loads(evidence.read(Path(PARENT).stem+"-exercise-accepted.json", 65536))
    require(receipt.get("scope") == "PT_MOVE_2" and receipt.get("parent") == moves.PARENT
            and receipt.get("workbook") == PARENT and receipt.get("fictional_only") is True
            and receipt.get("production_acceptance") is False and receipt.get("dated_move") is True
            and receipt.get("sha256") == day.r1.digest(raw), "R04B receipt changed")
    prior = moves.history(root / PARENT)
    require(prior and rows[:len(prior)] == prior, "R04B events changed")


def address(headers, session):
    column = headers.index(session.therapist_id)
    row = 2 + day.THERAPIST_DAILY_TIMES.index(session.start_time) + 10*(column//9)
    return chr(66 + column % 9) + str(row)


def replay(facts, rows, request=None):
    week = list(day.week(facts[1], facts[0], facts[5], team=facts[2]))
    active, edits = {}, []
    index = None
    for date, command, _, count in fixed_actions(tuple(rows) + (((None, request, None, None),) if request is not None else ())):
        edit, movement = ACTION.fullmatch(command), moves.MOVE.fullmatch(command)
        direct = SESSION.fullmatch(command) if getattr(facts[2], "working", False) else None
        if not (edit or movement or direct or command == "REFRESH"):
            index = day.resolve(command, ())
        require(index is not None, "Select a date first")
        service = day.DATES[index]
        pair = week[index]
        if direct:
            action, scope = direct[1].split("|")
            anchor_id = direct[2]
            target = [e for e in pair[0] if e.base_entry_id+"@"+service.isoformat() == anchor_id]
            require(len(target) == 1, "Δεν βρέθηκε η ανάθεση της συνεδρίας.")
            schedule = effects.planned((e for e in pair[0] if e.patient_id == target[0].patient_id), service)
            anchor = next((s for s in schedule if s.session_id == anchor_id), None)
            require(anchor is not None, "Η συγκεκριμένη συνεδρία δεν έχει προγραμματιστεί.")
            edits.append(effects.decide(schedule, anchor, action, scope, active, len(edits)+1))
        elif edit and edit[1]:
            chosen = [n for n, flag in enumerate(edit[1]) if flag == "1"]
            changes = visible(edits, service)
            require(chosen and max(chosen) < len(changes), "Invalid selection")
            for n in chosen:
                old = changes[n]
                require(all(active.get(s.session_id) == old for s in old.sessions), "Change already restored")
                for s in old.sessions:
                    del active[s.session_id]
                edits.append(replace(old, operation="RESTORE", event=len(edits)+1))
        elif edit or movement:
            headers, _ = day.team_headers(facts[2], service)
            cell = edit[3] if edit else movement[1]
            found = [s for s in pair[1] if address(headers, s) == cell]
            require(len(found) == 1, "Επιλέξτε μία συνεδρία.")
            sid = found[0].session_id
            if movement:
                require(sid not in active, "Πρώτα κάντε επαναφορά.")
                week[index] = moves.move(pair, service, headers, *movement.groups())
                for effect in active.values():
                    if effect.scope == "TIME_WINDOW" and effect.sessions[0].patient_id == found[0].patient_id and effect.sessions[0].day == service:
                        raise ValueError("Αναιρέστε πρώτα την ιατρική αναβολή ώρας.")
            else:
                # Absences affect only the selected patient. Use the current
                # entries so a prior MOVE is respected on every replay.
                entries = (e for e in pair[0] if e.patient_id == found[0].patient_id)
                schedule = effects.planned(entries, service)
                anchor = next(s for s in schedule if s.session_id == sid)
                edits.append(effects.decide(schedule, anchor, edit[2], edit[4], active, len(edits)+1))
        if date is not None:
            require(date == service.isoformat() and count == str(len(pair[1])), "Unexpected day totals")
    return index, tuple(week), active, edits


def visible(edits, date, *, recent_only=False):
    result = [e for e in edits if e.operation != "RESTORE" and e.sessions[0].day == date]
    if recent_only:
        # Only the legacy display has eight rows. Replay keeps every event.
        return result[-8:]
    require(len(result) <= 8, "Το δοκιμαστικό πλαίσιο χωρά οκτώ αλλαγές ανά ημέρα.")
    return result


def panel(facts, edits, active, date):
    values = []
    for e in visible(edits, date, recent_only=getattr(facts[2], "reserve_demo_cover", False)):
        name = next(p.display_name for p in facts[0] if p.patient_id == e.sessions[0].patient_id)
        origin = ", ".join(f"{s.treatment} {s.start:%H:%M}" for s in e.sessions)
        status = "Ενεργή αλλαγή" if active.get(e.sessions[0].session_id) == e else "Επαναφέρθηκε"
        values.extend((name, origin, "Δεν εκτελείται" if status == "Ενεργή αλλαγή" else "Αρχική θέση",
                       effects.LABELS[e.operation], status))
    require(all(v.isprintable() and v and v[0] not in "=+-@'# " for v in values), "Unsafe history")
    return tuple(values + [""]*(40-len(values)))


@dataclass(frozen=True)
class PatientView(day.View):
    marked: int = 0
    history_fields: tuple = ()
    struck: tuple = ()
    advanced: bool = False

    def wire(self):
        return "\t".join((super().wire(), *self.history_fields, ",".join(self.struck), "R04C"))

    def fields(self):
        parts = list(super().fields())
        if self.advanced:
            parts[4:7] = [f"Σήμερα ({self.totals[1]})", f"Αύριο ({self.totals[2]})", f"Δευτέρα ({self.totals[0]})"]
        if self.marked:
            parts[3] = f"Ενεργές {self.count-self.marked} / {self.count} ΦΘ"
        return tuple(parts)


def project(path, facts, rows, request=None):
    i, week, active, edits = replay(facts, rows, request)
    require(i is not None, "Select date first")
    view = day.render(path, facts[0], facts[2], week, i, pt_team=True)
    marks = {address(view.headers, s): effects.LABELS[active[s.session_id].operation]
             for s in week[i][1] if s.session_id in active}
    cells = tuple(replace(c, value=marks[c.cell]+" · "+c.value) if c.cell in marks else c
                  for c in view.cells)
    return PatientView(i, view.totals, view.pt, cells, view.headers, view.student_positions, len(marks),
                       panel(facts, edits, active, day.DATES[i]), tuple(sorted(marks)),
                       request == "ASOF24" or any(row[1] == "ASOF24" for row in rows))


def preview(facts, rows, request):
    if not (ACTION.fullmatch(request) or (getattr(facts[2], "working", False) and SESSION.fullmatch(request))):
        return None
    before = len(replay(facts, rows)[3])
    changes = replay(facts, rows, request)[3][before:]
    lines = ["Πρωινό δοκιμαστικό πρόγραμμα"]
    for effect in changes:
        title = effects.LABELS[effect.operation]
        name = next(p.display_name for p in facts[0] if p.patient_id == effect.sessions[0].patient_id)
        lines.append(name + " · " + title)
        lines.extend(f"{s.day:%d/%m/%Y}   {s.start:%H:%M}   {s.treatment}" for s in effect.sessions)
    message = "\r\n".join(lines + ["Επιβεβαίωση αλλαγής;"])
    require(len(message) < 800, "Preview too long")
    return message


def check_panel(path, view):
    book = day.load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = book[day.SHEET]
        saved = tuple(v or "" for row in sheet.iter_rows(min_row=22, max_row=29, min_col=2,
                      max_col=6, values_only=True) for v in row)
        require(saved == view.history_fields and sheet["B20"].value == "Αλλαγές " + view.date,
                "Saved daily history or date differs")
        strikes = {c.coordinate for row in sheet.iter_rows(max_row=18, max_col=10)
                   for c in row if c.value and c.coordinate in day.ADDRESSES and c.font.strike}
        require(strikes == set(view.struck), "Incorrect strike-through on daily grid")
    finally:
        book.close()


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
