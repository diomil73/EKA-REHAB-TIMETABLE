"""R05: explicit fictional PT cover, reviewed again on return."""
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
WITHDRAW = re.compile(r"WITHDRAW\|D([2-8])")
EDIT = re.compile(r"COVER\|([B-J](?:[2-8]|1[2-8]))(?:\|([0-9]{2}:[0-9]{2}))?")


def plain(rows):
    return tuple((d, "REFRESH" if EDIT.fullmatch(a) or WITHDRAW.fullmatch(a) else a, f, n) for d, a, f, n in rows)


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


@dataclass(frozen=True)
class CoverAssignment(ReplacementAssignment):
    original_clock: str = ""


def available_times(facts, pair, session, assigned, effects):
    from datetime import time
    entries, sessions = pair
    require(session.treatment == "ΦΘ" and not session.robotic, "Μόνο απλή ΦΘ στο δοκιμαστικό σενάριο.")
    options = find_replacement_candidates(session, (Therapist(COVER, COVER),), sessions,
        patients=facts[0], replacements=tuple(assigned), timeslots=day.THERAPIST_DAILY_TIMES,
        base_entries=entries)
    if not options:
        return ()
    require(len(options) == 1 and options[0].provider_id == COVER, "Unexpected provider")
    windows = [tuple(map(time.fromisoformat, e.selector.split("-"))) for e in effects
               if e.scope == "TIME_WINDOW" and e.sessions[0].patient_id == session.patient_id
               and e.sessions[0].day == session.session_date]
    return tuple(t for t in options[0].available_timeslots
                 if not any(interval.overlaps(replace(session, start_time=t), w) for w in windows))


def candidate(facts, pair, session, assigned, clock=None, effects=()):
    slot = session.start_time if clock is None else moves.CLOCKS.get(clock)
    require(slot in available_times(facts, pair, session, assigned, effects),
            "Μη διαθέσιμη ώρα αναπλήρωσης.")
    return CoverAssignment("cover:"+session.session_id, session.session_id, session.patient_id,
        session.therapist_id, COVER, session.session_date, slot, "Προσωρινή αναπλήρωση",
        original_clock=session.start_time.strftime("%H:%M"))


def replay(facts, rows, request=None):
    events = tuple(rows) + (((None, request, None, None),) if request is not None else ())
    clean = plain(events)
    active, audit = {}, []
    for pos, (_, cmd, _, _) in enumerate(events):
        match = EDIT.fullmatch(cmd)
        withdraw = WITHDRAW.fullmatch(cmd)
        if cmd.startswith("WITHDRAW"):
            require(withdraw, "Επιλέξτε ενεργή αναπλήρωση.")
        if not match and not withdraw and not active:
            continue
        if not match and cmd in (*day.ACTIONS, "REFRESH", "ASOF24"):
            continue
        prefix = clean[:pos+1]
        i, _, pending, _ = interval.replay(facts, prefix)
        date = day.DATES[i]
        headers = headers_for(facts, date)
        _, week, effects, _ = patient.replay(facts, interval.base.stripped(interval.normalized(prefix)))
        eligible = {s.session_id:s for s in pending}
        if withdraw:
            clock = day.THERAPIST_DAILY_TIMES[int(withdraw[1])-2]
            targets = [sid for sid, item in active.items()
                       if item.replacement_date == date and item.replacement_time == clock
                       and item.replacement_therapist_id == COVER and sid in eligible]
            require(len(targets) == 1, "Επιλέξτε ενεργή αναπλήρωση της συγκεκριμένης ημέρας.")
            audit.append(("WITHDRAW", active.pop(targets[0])))
        if match:
            source = [s for s in pending if patient.address(headers, s) == match[1]]
            require(len(source) == 1 and source[0].session_id not in active,
                    "Επιλέξτε εκκρεμή συνεδρία ΦΘ.")
            s = source[0]
            active[s.session_id] = candidate(facts, week[i], s, active.values(), match[2], effects.values())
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
                require(candidate(facts, week[i], s, others, item.replacement_time.strftime("%H:%M"), effects.values()) == item, "Η αρχική συνεδρία άλλαξε.")
    return active, audit


@dataclass(frozen=True)
class CoverView(interval.base.TherapistView):
    # A pointer in the old column is visible, but is not a second booking.
    route_labels: int = 0
    large_demo: bool = False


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
        position = headers.index(a.original_therapist_id)
        origin = chr(66 + position % 9) + str(2 + 10*(position//9)
                    + day.THERAPIST_DAILY_TIMES.index(moves.CLOCKS[a.original_clock]))
        dest = "D"+str(row)
        require(origin in struck and not values[dest] and values[origin].startswith("ΕΚΚΡΕΜΕΙ · "),
                "Unexpected coverage grid")
        values[dest] = "ΑΝΑΠΛ. · " + values[origin].removeprefix("ΕΚΚΡΕΜΕΙ · ")
        name = values[origin].removeprefix("ΕΚΚΡΕΜΕΙ · ")
        values[origin] = "Προς " + COVER
        if getattr(facts[2], "reserve_demo_cover", False):
            values[origin] = name + " → " + COVER
        if moves.CLOCKS[a.original_clock] != a.replacement_time:
            values[origin] += f" {a.replacement_time:%H:%M}"
            struck.discard(origin)
        count += 1
    view = replace(view, headers=headers, pending_count=view.pending_count-count,
                   cells=tuple(replace(c, value=values[c.cell]) for c in view.cells),
                   struck=tuple(sorted(struck)))
    return CoverView(**vars(view), route_labels=count,
                     large_demo=getattr(facts[2], "reserve_demo_cover", False))


def preview(facts, rows, request):
    require(not interval.base.EDIT.fullmatch(request), "Use interval controls")
    base = interval.preview(facts, plain(rows), request) if not (EDIT.fullmatch(request) or WITHDRAW.fullmatch(request)) else None
    prior = len(replay(facts, rows)[1])
    changes = replay(facts, rows, request)[1][prior:]
    if not changes:
        return base
    names = {p.patient_id:p.display_name for p in facts[0]}
    lines = [base.removesuffix("Επιβεβαίωση;") if base else "Έγκριση προσωρινής αναπλήρωσης"]
    for op, a in changes:
        if op == "WITHDRAW":
            lines = ["Αναίρεση μίας αναπλήρωσης",
                     f"{a.replacement_date:%d/%m/%Y} · {names[a.patient_id]}",
                     f"Αποδέσμευση {COVER} {a.replacement_time:%H:%M}",
                     f"Επιστροφή σε εκκρεμότητα · {a.original_therapist_id} {a.original_clock}",
                     "Η απουσία ΦΘ παραμένει. Η συνεδρία δεν ακυρώνεται."]
            continue
        route = (a.original_therapist_id, COVER) if op == "ACCEPT" else (COVER, a.original_therapist_id)
        lines.append(f"{a.replacement_date:%d/%m/%Y} {a.replacement_time:%H:%M} · {names[a.patient_id]}")
        if moves.CLOCKS[a.original_clock] != a.replacement_time:
            route = (a.original_therapist_id + " " + a.original_clock, f"{COVER} {a.replacement_time:%H:%M}")
            if op == "RELEASE":
                route = route[::-1]
            lines[-1] = f"{a.replacement_date:%d/%m/%Y} · {names[a.patient_id]}"
        lines.append(" → ".join(route))
    lines.append("Επιβεβαίωση όλων των παραπάνω αλλαγών;")
    msg = "\r\n".join(lines)
    require(len(msg) < 800, "Preview too long")
    return msg


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
