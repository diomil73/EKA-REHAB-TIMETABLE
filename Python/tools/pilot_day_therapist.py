"""Fictional R04D: date-only PT availability layered over the accepted patient history."""
from dataclasses import dataclass, replace
import json
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import pilot_day_patient as patient
from rehab_core.models import AbsenceKind, DailyAbsence
from rehab_core.daily_state import build_daily_session_states

day, require, moves = patient.day, patient.require, patient.moves
PARENT = "DIOMIL_FUNCTIONAL_PILOT_856371116bce.xlsm"
EDIT = re.compile(r"(AWAY|BACK)\|([B-J](?:1|11))")


def stripped(rows):
    return tuple((d, "REFRESH" if EDIT.fullmatch(a) else a, f, n) for d, a, f, n in rows)


def history(path):
    return moves.history(path, normalize=lambda rows: patient.normalize(stripped(rows)))


def check_parent(evidence, root, rows):
    patient.check_parent(evidence, root, rows)
    receipt = json.loads(evidence.read(Path(PARENT).stem+"-exercise-accepted.json", 65536))
    require(receipt.get("scope") == "PT_PATIENT_1" and receipt.get("parent") == patient.PARENT
            and receipt.get("workbook") == PARENT and receipt.get("fictional_only") is True
            and receipt.get("production_acceptance") is False and receipt.get("restored") is True
            and receipt.get("sha256") == day.r1.digest(evidence.read(PARENT)), "R04C receipt changed")
    prior = patient.history(root / PARENT)
    require(prior and rows[:len(prior)] == prior, "R04C events changed")


def replay(facts, rows, request=None):
    events = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    clean = stripped(events)
    index, week, active, _ = patient.replay(facts, clean)
    require(index is not None, "Select a date first")
    away, audit = {}, []
    for pos, (_, cmd, _, _) in enumerate(events):
        match = EDIT.fullmatch(cmd)
        if not match:
            continue
        i, current, marked, _ = patient.replay(facts, clean[:pos+1])
        date = day.DATES[i]
        headers = day.team_headers(facts[2], date)[0]
        cell = match[2]
        provider = headers[ord(cell[0])-66 + (9 if cell.endswith("11") else 0)]
        require(provider and provider in facts[2].therapists, "Επιλέξτε όνομα φυσικοθεραπευτή.")
        key = (date, provider)
        if match[1] == "AWAY":
            require(key not in away, "Ο φυσικοθεραπευτής έχει ήδη δηλωθεί απών.")
            away[key] = DailyAbsence(AbsenceKind.THERAPIST, provider, date)
        else:
            require(key in away, "Δεν υπάρχει απουσία για αυτή την ημερομηνία.")
            del away[key]
        targets = tuple(s for s in current[i][1] if s.therapist_id == provider and s.session_id not in marked)
        audit.append((date, provider, match[1], targets))
    sessions = tuple(s for s in week[index][1] if s.session_id not in active)
    states = build_daily_session_states(sessions, absences=tuple(away.values()), target_date=day.DATES[index])
    pending = tuple(s for s in states if s.needs_replacement)
    return index, away, pending, audit


@dataclass(frozen=True)
class TherapistView(patient.PatientView):
    pending_count: int = 0
    away_count: int = 0

    def fields(self):
        parts = list(super().fields())
        if self.away_count:
            parts[3] = f"Απόντες {self.away_count} · Εκκρεμείς {self.pending_count}"
        return tuple(parts)


def project(path, facts, rows, request=None):
    i, away, pending, _ = replay(facts, rows, request)
    commands = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    view = patient.project(path, facts, stripped(commands))
    ids = {s.session_id for s in pending}
    sessions = patient.replay(facts, stripped(commands))[1][i][1]
    marks = {patient.address(view.headers, s) for s in sessions if s.session_id in ids}
    require(len(marks) == len(ids) and not marks.intersection(view.struck), "Conflicting PT status")
    cells = tuple(replace(c, value="ΕΚΚΡΕΜΕΙ · "+c.value) if c.cell in marks else c for c in view.cells)
    view = replace(view, cells=cells, struck=tuple(sorted(set(view.struck) | marks)))
    return TherapistView(**vars(view), pending_count=len(ids), away_count=sum(d == day.DATES[i] for d, _ in away))


def preview(facts, rows, request):
    if not EDIT.fullmatch(request):
        return patient.preview(facts, stripped(rows), request)
    date, provider, action, targets = replay(facts, rows, request)[3][-1]
    names = {p.patient_id:p.display_name for p in facts[0]}
    title = "Ολοήμερη απουσία ΦΘ" if action == "AWAY" else "Επιστροφή ΦΘ για την ημέρα"
    lines = [title, f"{provider} · {date:%d/%m/%Y}"]
    lines.extend(f"{s.start_time:%H:%M} {s.treatment} · {names[s.patient_id]}" for s in targets)
    lines.append("Δεν ακυρώνονται συνεδρίες. Επιβεβαίωση;")
    msg = "\r\n".join(lines)
    require(len(msg) < 800, "Preview too long")
    return msg


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
