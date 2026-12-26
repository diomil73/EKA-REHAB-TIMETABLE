"""R06 preview. Run with --json to export synthetic scenarios, without opening Excel."""
from datetime import date, datetime, time, timedelta
import argparse
import json
from pathlib import Path
import sys

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from rehab_core.application_access_policy import (
    AccessRole, ReadResource, WriteScope, can_edit_scope, can_view_resource,
)
from rehab_core.models import Patient
from rehab_core.patient_schedule import _duration_minutes
from rehab_core.programme_scope_policy import PlannedSession, Programme, conflicting_session_pairs
from tools.pilot_daily_scope import check_daily_edit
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
                                       end.time(), None if kind == "Ανακλινόμενο" else "DEMO-" + kind))
    if conflicting_session_pairs(sessions):
        raise ValueError("Conflicting demo slots")
    return tuple(sessions)


# Simulation only. A role here is a policy test input, never a login credential.
COLUMNS = {
    "ΦΘ": WriteScope.PHYSIOTHERAPY, "Ρομποτικό": WriteScope.ROBOTICS,
    "Πισίνα": WriteScope.POOL, "Ανακλινόμενο": WriteScope.RECLINING,
    "Εργο": WriteScope.OCCUPATIONAL_THERAPY, "Λογο": WriteScope.SPEECH_THERAPY,
    "ΕΦΑ": WriteScope.SPECIAL_PE, "Ψυχ": WriteScope.PSYCHOLOGY,
    "Απογευματινό": WriteScope.AFTERNOON_PROGRAM,
}


def column(slot):
    return "Απογευματινό" if slot.programme is Programme.AFTERNOON else slot.treatment


def patient_cell(pid, name, registry):
    """Match the two-line identity in master_projection_writer, by PatientID only."""
    patient = registry.get(pid) if registry is not None else None
    if patient is None:
        return name
    if patient.patient_id != pid:
        raise ValueError("Patient identity mismatch")
    doctor = (patient.responsible_doctor or "").strip()
    return f"{name}\n✚ {doctor}" if doctor else name


def master_rows(sessions, day, affected, *, roster, role, registry=None):
    """Common preview. Roster is the selected day's clinic/room ordered census."""
    if not can_view_resource(role, ReadResource.MASTER):
        raise PermissionError("No master access")
    rows = {pid: dict(clinic=clinic, room=room, patient=patient_cell(pid, name, registry),
                      status=status,
                      treatments={key: [] for key in COLUMNS})
            for pid, (clinic, room, name, status) in roster.items()}
    seen = set()
    for slot in sorted((s for s in sessions if s.day == day), key=lambda s: s.start):
        if slot.session_id in seen or slot.patient_id not in rows:
            raise ValueError("Duplicate session or missing patient")
        seen.add(slot.session_id)
        if slot.session_id in affected:
            continue
        rows[slot.patient_id]["treatments"][column(slot)].append(
            dict(time=slot.start.strftime("%H:%M"), therapist=slot.therapist_id))
    return list(rows.values())


def preview_for_role(actions, role):
    """Return only the public projection and the role's own working entries."""
    case = simulate(actions, role=role)
    return project_case(case, role)


def project_case(case, role):
    """Read an existing scenario without replaying edits as the viewer."""
    slots = schedule()
    roster = {}
    for pid, room in (("A", "A01"), ("B", "A02")):
        transferred = any(case["affected"].get(s.session_id) == LABELS["TRANSFER"]
                          for s in slots if s.patient_id == pid)
        roster[pid] = ("Α΄ Κλινική", room, "DEMO " + pid,
                       LABELS["TRANSFER"] if transferred else "παρών")
    registry = {pid: Patient(pid, row[2], responsible_doctor="Ιατρός " + pid)
                for pid, row in roster.items()}
    master = master_rows(slots, DAY, case["affected"], roster=roster, role=role,
                         registry=registry)
    own = [s for s in slots if can_edit_scope(role, COLUMNS[column(s)])]
    result = dict(day=DAY.isoformat(), master=master)
    if own:
        result["work"] = patient_rows(own, DAY, case["affected"])
    return result


def simulate(actions, *, role, today=DAY):
    """Check every target before applying a simulated change."""
    if type(role) is not AccessRole:
        raise PermissionError("Unknown role")
    slots = {s.session_id: s for s in schedule()}
    current, history = {}, []
    for number, (sid, command, selector) in enumerate(actions, 1):
        check_daily_edit(today, slots[sid].day)
        proposed = current.copy()
        effect = decide(tuple(slots.values()), slots[sid], command, selector, proposed, number)
        if not all(can_edit_scope(role, COLUMNS[column(s)]) for s in effect.sessions):
            raise PermissionError("Change crosses specialty scope")
        if effect.scope == "FULL_DAY" and role is not AccessRole.SUPERUSER:
            raise PermissionError("Patient-wide status change")
        current = proposed
        history.append((command, [s.session_id for s in effect.sessions]))
    affected = {sid: LABELS[e.operation] for sid, e in current.items()}
    counts = {}
    for sid, slot in slots.items():
        row = counts.setdefault(slot.treatment, dict(planned=0, affected=0))
        row["planned"] += 1
        row["affected"] += int(sid in affected)
    return dict(history=history, affected=affected, counts=counts)


def patient_rows(sessions, day, affected, *, pending=(), search="", names=None,
                 treatment=None, changes_only=False, pending_only=False):
    """Filter patient rows, keeping the complete day for each matching patient."""
    names = names or {}
    pending = set(pending)
    query = search.strip().casefold()
    seen, groups = set(), {}
    for slot in sessions:
        if slot.day != day:
            continue
        if slot.session_id in seen:
            raise ValueError("Duplicate daily session")
        seen.add(slot.session_id)
        groups.setdefault(slot.patient_id, []).append(slot)
    result = []
    for pid, slots in sorted(groups.items()):
        name = names.get(pid, pid)
        if query not in name.casefold() and query not in pid.casefold():
            continue
        cells, changes, waiting = {}, [], []
        matches = False
        for slot in sorted(slots, key=lambda x: (x.start, x.session_id)):
            sid = slot.session_id
            changed, unresolved = sid in affected, sid in pending
            if changed:
                changes.append(sid)
            if unresolved:
                waiting.append(sid)
            if ((treatment is None or treatment == slot.treatment)
                    and (not changes_only or changed) and (not pending_only or unresolved)):
                matches = True
            cells.setdefault(slot.treatment, []).append(dict(
                id=sid, time=slot.start.strftime("%H:%M"), programme=slot.programme.value,
                reason=affected.get(sid), pending=unresolved))
        if matches:
            result.append(dict(patient_id=pid, name=name, treatments=cells,
                               total=len(slots), changed=len(changes), pending=len(waiting)))
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    cases = [dict(title=name, **simulate(actions, role=AccessRole.SUPERUSER)) for name, actions in CASES]
    if args.json:
        slots = schedule()
        for case in cases:
            case["patients"] = patient_rows(slots, DAY, case["affected"])
            case["master"] = project_case(case, AccessRole.OBSERVER)["master"]
        print(json.dumps(dict(day=DAY.isoformat(), plan=PLAN, cases=cases)))
    else:
        for case in cases:
            print(case["title"], len(case["affected"]), "/", len(PLAN), case["affected"])
        print("FICTIONAL_ONLY=YES PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    main()
