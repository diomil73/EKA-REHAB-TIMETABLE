"""R06 preview. Run with --json to export synthetic scenarios, without opening Excel."""
from datetime import date, datetime, time, timedelta
import argparse
import json
from pathlib import Path
import sys

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from rehab_core.patient_schedule import _duration_minutes
from rehab_core.programme_scope_policy import PlannedSession, Programme, conflicting_session_pairs
from tools.pilot_patient_effects import decide, LABELS

DAY = date(2026, 11, 24)
PLAN = (
    ("PT", "A", "08:30", "ΦΘ"),
    ("B1", "B", "08:30", "Πισίνα"),
    ("OT", "A", "09:15", "Εργο"),
    ("B2", "B", "09:15", "Ανακλινόμενο"),
    ("RB", "A", "10:00", "Ρομποτικό"),
    ("B3", "B", "10:00", "ΕΦΑ"),
    ("SL", "A", "10:45", "Λογο"),
    ("B4", "B", "10:45", "Ψυχ"),
    ("PM", "A", "16:00", "ΦΘ"),
)
CASES = (
    ("Αρχικό πρόγραμμα", ()),
    ("Μόνο ρομποτική", (("PT","DEPT","ROBOT"),)),
    ("Πρωινή ΦΘ και ρομποτική", (("PT","DEPT","BOTH"),)),
    ("Ιατρική αναβολή 09:15–10:45", (("OT","MEDICAL","09:15-10:45"),)),
    ("Διακομιδή όλη την ημέρα", (("PT","TRANSFER","DAY"),)),
    ("Μόνο απογευματινή ΦΘ", (("PM","DEPT","HERE"),)),
    ("Αναβολή εργοθεραπείας και απουσία στη λογοθεραπεία",
     (("OT","DEPT","HERE"), ("SL","NOSHOW","HERE"))),
    ("Επαναφορά μόνο της εργοθεραπείας",
     (("OT","DEPT","HERE"), ("SL","NOSHOW","HERE"), ("OT","RESTORE","HERE"))),
    ("Πλήρης επαναφορά μετά τη διακομιδή", (("PT","TRANSFER","DAY"), ("PT","RESTORE","LAST"))),
)


def schedule():
    sessions = []
    for sid, patient, clock, kind in PLAN:
        start = time.fromisoformat(clock)
        end = datetime.combine(DAY, start) + timedelta(minutes=_duration_minutes(kind))
        programme = Programme.AFTERNOON if sid == "PM" else Programme.MORNING
        sessions.append(PlannedSession(sid, patient, DAY, programme, kind, start,
                                       end.time(), "DEMO-" + kind))
    if conflicting_session_pairs(sessions):
        raise ValueError("Conflicting demo slots")
    return tuple(sessions)


def simulate(actions):
    slots = {s.session_id: s for s in schedule()}
    current, history = {}, []
    for number, (sid, command, selector) in enumerate(actions, 1):
        effect = decide(tuple(slots.values()), slots[sid], command, selector, current, number)
        history.append((command, [s.session_id for s in effect.sessions]))
    affected = {sid: LABELS[e.operation] for sid, e in current.items()}
    counts = {}
    for sid, slot in slots.items():
        row = counts.setdefault(slot.treatment, dict(planned=0, affected=0))
        row["planned"] += 1
        row["affected"] += int(sid in affected)
    return dict(history=history, affected=affected, counts=counts)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    cases = [dict(title=name, **simulate(actions)) for name, actions in CASES]
    if args.json:
        print(json.dumps(dict(day=DAY.isoformat(), plan=PLAN, cases=cases)))
    else:
        for case in cases:
            print(case["title"], len(case["affected"]), "/", len(PLAN), case["affected"])
        print("FICTIONAL_ONLY=YES PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    main()
