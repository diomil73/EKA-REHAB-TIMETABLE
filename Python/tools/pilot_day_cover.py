"""R05A: one explicit same-time fictional PT cover, reviewed again on return."""
from dataclasses import dataclass, replace
import json
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import pilot_day_interval as interval
from rehab_core.models import ReplacementAssignment, Therapist
from rehab_core.replacements import find_replacement_candidates

day, patient, moves, require = interval.day, interval.patient, interval.moves, interval.require
PARENT = "DIOMIL_FUNCTIONAL_PILOT_ce7190acf2e3.xlsm"
COVER = "DEMO COVER PT"
EDIT = re.compile(r"COVER\|([B-J](?:[2-8]|1[2-8]))")


def plain(rows):
    return tuple((d, "REFRESH" if EDIT.fullmatch(a) else a, f, n) for d, a, f, n in rows)


def history(path):
    return moves.history(path, normalize=lambda rows: patient.normalize(
        interval.base.stripped(interval.normalized(plain(rows)))))


def check_parent(evidence, root, rows):
    interval.check_parent(evidence, root, rows)
    receipt = json.loads(evidence.read(Path(PARENT).stem+"-exercise-accepted.json", 65536))
    require(receipt.get("scope") == "PT_WINDOW_1" and receipt.get("parent") == interval.PARENT
            and receipt.get("workbook") == PARENT and receipt.get("fictional_only") is True
            and receipt.get("production_acceptance") is False and receipt.get("therapist_returned") is True
            and receipt.get("sha256") == day.r1.digest(evidence.read(PARENT)), "R04E receipt changed")
    prior = interval.history(root / PARENT)
    require(prior and rows[:len(prior)] == prior, "R04E events changed")


def headers_for(facts, date):
    headers = list(day.team_headers(facts[2], date)[0])
    require(not headers[2] and COVER not in headers and COVER not in facts[2].retired,
            "Expected free demo cover column")
    headers[2] = COVER
    return tuple(headers)


def candidate(facts, pair, session, assigned):
    entries, sessions = pair
    require(session.treatment == "ΦΘ" and not session.robotic, "Μόνο απλή ΦΘ στο δοκιμαστικό σενάριο.")
    options = find_replacement_candidates(session, (Therapist(COVER, COVER),), sessions,
        patients=facts[0], replacements=tuple(assigned), timeslots=(session.start_time,),
        base_entries=entries)
    require(len(options) == 1 and options[0].exact_time_available and options[0].provider_id == COVER,
            "Δεν υπάρχει διαθέσιμη αναπλήρωση την ίδια ώρα.")
    return ReplacementAssignment("cover:"+session.session_id, session.session_id, session.patient_id,
        session.therapist_id, COVER, session.session_date, session.start_time, "Προσωρινή αναπλήρωση")


def replay(facts, rows, request=None):
    events = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    clean = plain(events)
    active, audit = {}, []
    for pos, (_, cmd, _, _) in enumerate(events):
        match = EDIT.fullmatch(cmd)
        if not match and not active:
            continue
        if not match and cmd in (*day.ACTIONS, "REFRESH", "ASOF24"):
            continue
        prefix = clean[:pos+1]
        i, _, pending, _ = interval.replay(facts, prefix)
        date = day.DATES[i]
        headers = headers_for(facts, date)
        _, week, _, _ = patient.replay(facts, interval.base.stripped(interval.normalized(prefix)))
        eligible = {s.session_id:s for s in pending}
        if match:
            source = [s for s in pending if patient.address(headers, s) == match[1]]
            require(len(source) == 1 and source[0].session_id not in active,
                    "Επιλέξτε εκκρεμή συνεδρία ΦΘ.")
            s = source[0]
            active[s.session_id] = candidate(facts, week[i], s, active.values())
            audit.append(("ACCEPT", active[s.session_id]))
        for sid, item in tuple(active.items()):
            if item.replacement_date != date:
                continue
            if sid not in eligible:
                require(cmd.startswith(("RETURN|", "CLEAR|")), "Επανεξετάστε πρώτα την αναπλήρωση.")
                audit.append(("RELEASE", active.pop(sid)))
            else:
                s = eligible[sid]
                others = [a for k,a in active.items() if k != sid]
                require(candidate(facts, week[i], s, others) == item, "Η αρχική συνεδρία άλλαξε.")
    return active, audit


@dataclass(frozen=True)
class CoverView(interval.base.TherapistView):
    # A pointer in the old column is visible, but is not a second booking.
    route_labels: int = 0


def project(path, facts, rows, request=None):
    events = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    view = interval.project(path, facts, plain(events))
    active, _ = replay(facts, events)
    date = day.DATES[view.index]
    headers = headers_for(facts, date)
    values = {c.cell:c.value for c in view.cells}
    struck = set(view.struck)
    count = 0
    for a in active.values():
        if a.replacement_date != date:
            continue
        row = 2 + day.THERAPIST_DAILY_TIMES.index(a.replacement_time)
        origin = chr(66+headers.index(a.original_therapist_id)) + str(row)
        dest = "D"+str(row)
        require(origin in struck and not values[dest] and values[origin].startswith("ΕΚΚΡΕΜΕΙ · "),
                "Unexpected coverage grid")
        values[dest] = "ΑΝΑΠΛ. · " + values[origin].removeprefix("ΕΚΚΡΕΜΕΙ · ")
        values[origin] = "Προς " + COVER
        count += 1
    view = replace(view, headers=headers, pending_count=view.pending_count-count,
                   cells=tuple(replace(c, value=values[c.cell]) for c in view.cells),
                   struck=tuple(sorted(struck)))
    return CoverView(**vars(view), route_labels=count)


def preview(facts, rows, request):
    require(not interval.base.EDIT.fullmatch(request), "Use interval controls")
    base = interval.preview(facts, plain(rows), request) if not EDIT.fullmatch(request) else None
    prior = len(replay(facts, rows)[1])
    changes = replay(facts, rows, request)[1][prior:]
    if not changes:
        return base
    names = {p.patient_id:p.display_name for p in facts[0]}
    lines = [base.removesuffix("Επιβεβαίωση;") if base else "Έγκριση προσωρινής αναπλήρωσης"]
    for op, a in changes:
        route = (a.original_therapist_id, COVER) if op == "ACCEPT" else (COVER, a.original_therapist_id)
        lines.append(f"{a.replacement_date:%d/%m/%Y} {a.replacement_time:%H:%M} · {names[a.patient_id]}")
        lines.append(" → ".join(route))
    lines.append("Επιβεβαίωση όλων των παραπάνω αλλαγών;")
    msg = "\r\n".join(lines)
    require(len(msg) < 800, "Preview too long")
    return msg


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
