"""Editable fictional registry, recurring plans, staff and date-specific PT operations."""
from contextlib import contextmanager
from dataclasses import dataclass, asdict, replace
from datetime import date, time, timedelta
from uuid import uuid4

from rehab_core.models import Patient, BaseScheduleEntry, Student
from rehab_core.registration import NewPatientRequest, validate_new_patient
from rehab_core.base_schedule import pattern_applies_on_date
from rehab_core.day_patterns import parse_day_pattern
from rehab_core.patient_schedule import _duration_minutes, _intervals_overlap
from tools import pilot_day_check as day, pilot_large_day as large, pilot_registry_day as registry
from tools import pilot_live_master as live, pilot_master_checkpoint as checkpoint
from tools.diomil_store import initial, next_day

require = day.require
DAYS = ("Δε", "Τρ", "Τε", "Πε", "Πα")
PT = day.PHYSIOTHERAPIST_RESOURCE_TREATMENTS
KINDS = tuple(day.MASTER_COLUMNS)
TIMES = registry.TIMES
ALL_TIMES = (*TIMES, "13:45", "14:30")


@dataclass(frozen=True)
class Team(day.staff.Staff):
    monday: date = day.DATES[0]
    reserve_demo_cover = True
    working = True


def student_data(s):
    return dict(asdict(s), placement_start=s.placement_start.isoformat(), placement_end=s.placement_end.isoformat())


def team(state, target):
    students = tuple(Student(**dict(s, placement_start=date.fromisoformat(s["placement_start"]),
                                  placement_end=date.fromisoformat(s["placement_end"]))) for s in state["students"])
    return Team(tuple(state["therapists"]), students, tuple(state["retired"]),
                target - timedelta(days=target.weekday()))


def change_staff(state, command):
    today = date.fromisoformat(state["today"])
    current = team(state, today)
    assigned = [a.therapist_id for a in facts(state, today)[1] if a.therapist_id]
    require(not command.endswith("|"+live.cover.COVER), "Το όνομα χρησιμοποιείται για αναπλήρωση.")
    if command.startswith("END_STUDENT|"):
        sid = command.split("|")[1]
        person = next(s for s in current.students if s.student_id == sid)
        require(person.is_active(today), "Η πρακτική δεν είναι ενεργή.")
        current = replace(current, students=tuple(replace(s, placement_end=today) if s == person else s
                                                 for s in current.students))
    else:
        current, _ = day.staff.change(current, command, assigned, effective=today)
    state["therapists"] = list(current.therapists)
    state["students"] = [student_data(s) for s in current.students]
    state["retired"] = list(current.retired)


def person(state, pid):
    return next(p for p in state["patients"] if p["patient_id"] == pid)


def register(state, name, room, doctor="", pid=None):
    creating = pid is None
    seq = state["next_id"]
    name = day.staff.clean_name(name.strip() or f"Ασθενής DEMO {seq:03}")
    room = day.staff.clean_name(room.strip())
    doctor = day.staff.clean_name(doctor.strip()) if doctor.strip() else ""
    if creating:
        pid = f"D-{seq:06}"
        require(not any(p["patient_id"] == pid for p in state["patients"]), "Διπλός κωδικός.")
        request = NewPatientRequest(pid, name, room=room, status="παρών", responsible_doctor=doctor)
        require(validate_new_patient(request, existing_patients=patients(state)).allowed, "Διπλός κωδικός.")
    require(not any(p["patient_id"] != pid and p["display_name"].casefold() == name.casefold()
                    for p in state["patients"]), "Χρησιμοποιήστε διακριτό εικονικό όνομα.")
    record = dict(patient_id=pid, display_name=name, room=room, responsible_doctor=doctor)
    if creating:
        state["next_id"] += 1
        state["patients"].append(dict(record, admitted=state["today"], exit=None))
    else:
        person(state, pid).update(record)
    return pid


def patients(state, target=None):
    stamp = target or state["today"]
    return tuple(Patient(p["patient_id"], p["display_name"], room=p["room"], status="παρών",
                         responsible_doctor=p["responsible_doctor"] or None)
                 for p in state["patients"] if p["admitted"] <= stamp and (not p["exit"] or stamp <= p["exit"]))


def discharge(state, pid):
    item = person(state, pid)
    require(not item["exit"], "Έχει ήδη καταχωριστεί εξιτήριο.")
    item["exit"] = state["today"]  # Last active day, never erase earlier sessions.


def plan(state, pid, kind, clock, pattern, provider, key=None):
    require(not person(state, pid)["exit"], "Έχει καταχωριστεί εξιτήριο.")
    require(kind in KINDS and clock in (TIMES if kind in PT else ALL_TIMES), "Μη διαθέσιμη ώρα ή θεραπεία.")
    parse_day_pattern(pattern)
    if kind in PT:
        require(provider in state["therapists"], "Επιλέξτε ενεργό ΦΘ.")
    else:
        provider = day.staff.clean_name(provider.strip()) if provider.strip() else None
        require(not provider or provider not in (*state["therapists"], live.cover.COVER), "Επιλέξτε άλλο πάροχο.")
    if key:
        remove_plan(state, pid, key)
    key = key or "work-" + uuid4().hex
    state["programme"].append(dict(base_entry_id=key, patient_id=pid, treatment=kind,
        start_time=clock, day_pattern=pattern, therapist_id=provider, robotic=kind=="Ρομποτικό"))
    return key


def remove_plan(state, pid, key):
    old = next(a for a in state["programme"] if a["base_entry_id"] == key and a["patient_id"] == pid)
    state["programme"].remove(old)


def facts(state, target):
    people = patients(state, target.isoformat())
    ids = {p.patient_id for p in people}
    entries = tuple(BaseScheduleEntry(**dict(a, start_time=time.fromisoformat(a["start_time"])))
                    for a in state["programme"] if a["patient_id"] in ids)
    return people, entries, team(state, target), (), (), ()


def validate_week(state):
    people, entries, staff, *_ = facts(state, date.fromisoformat(state["today"]))
    occupied = {}
    for entry in entries:
        for weekday in parse_day_pattern(entry.day_pattern):
            resources = [("Ασθενής", entry.patient_id)]
            if entry.therapist_id:
                resources.append(("Πάροχος", day._provider_key(entry.therapist_id)))
            for resource in resources:
                others = occupied.setdefault((resource, weekday), [])
                for other in others:
                    require(not _intervals_overlap(entry.start_time, _duration_minutes(entry.treatment),
                        other.start_time, _duration_minutes(other.treatment)),
                        f"{resource[0]} · σύγκρουση {DAYS[weekday]} στις {other.start_time:%H:%M} ({other.treatment}).")
                others.append(entry)
    require(len({p.patient_id for p in people}) == len(people), "Διπλός κωδικός ασθενή.")


@contextmanager
def calendar(target):
    # The Excel runner is single-threaded. Restore the legacy fixtures before any UI callback.
    original = day.DATES
    monday = target - timedelta(days=target.weekday())
    day.DATES = tuple(monday+timedelta(days=i) for i in range(5))
    try:
        yield
    finally:
        day.DATES = original


@dataclass
class WorkGrid:
    view: object
    date: str
    working = True

    def __getattr__(self, key):
        return getattr(self.view, key)

    def fields(self):
        target = date.fromisoformat(self.date)
        return self.date, str(self.count), f"{day.DAYS[target.weekday()]}  {target:%d/%m/%Y}"


def context(state, target):
    data = facts(state, target)
    week = day.week(data[1], data[0], team=data[2])
    count = str(len(week[target.weekday()][1]))
    actions = state["actions"].get(target.isoformat(), [])
    commands = [day.ACTIONS[target.weekday()], *actions]
    rows = tuple((target.isoformat(), cmd, f"day{i}", count) for i, cmd in enumerate(commands))
    return data, rows


def project(state, target=None):
    target = target or date.fromisoformat(state["today"])
    require(target.weekday() < 5, "Επιλέξτε εργάσιμη ημέρα.")
    with calendar(target):
        data, rows = context(state, target)
        grid, master = live.project(None, data, rows)
        return WorkGrid(grid, target.isoformat()), master


def daily(state, target, command):
    today = date.fromisoformat(state["today"])
    require(target in (today, next_day(today)), "Αλλαγές μόνο στην τρέχουσα ή στην επόμενη εργάσιμη.")
    require(checkpoint.ACTION.fullmatch(command) or checkpoint.R07_ABSENCE.fullmatch(command)
            or live.cover.patient.SESSION.fullmatch(command),
            "Μη έγκυρη ενέργεια.")
    with calendar(target):
        data, rows = context(state, target)
        message = live.cover.preview(data, rows, command)
    state["actions"].setdefault(target.isoformat(), []).append(command)
    return message


def targets(state, target):
    """Identify the provider and original assignment behind each historical grid click."""
    touched = []
    with calendar(target):
        data, rows = context(state, target)
        headers = live.cover.headers_for(data, target)
        for pos, (_, cmd, _, _) in enumerate(rows[1:], 1):
            if live.cover.patient.SESSION.fullmatch(cmd):
                continue  # These actions already carry a stable dated session ID.
            action, cell = cmd.split("|")[:2]
            index = ord(cell[0])-66 + (9 if int(cell[1:]) > 10 else 0)
            if action in large.HEAD_OPS:
                touched.append((action, headers[index]))
            elif action == "WITHDRAW":
                active = live.cover.replay(data, rows[:pos])[0]
                touched.append((action, tuple(sorted(active))))
            else:
                clean = live.interval.base.stripped(live.interval.normalized(live.cover.plain(rows[:pos])))
                i, week, _, _ = live.cover.patient.replay(data, clean)
                ids = tuple(s.session_id for s in week[i][1] if live.cover.patient.address(headers, s) == cell)
                touched.append((action, headers[index], ids))
    return touched


def validate(state, before=None):
    validate_week(state)
    today = date.fromisoformat(state["today"])
    for stamp in (today, next_day(today)):
        if (before and before["today"] == state["today"] and before["actions"] == state["actions"]
                and before["actions"].get(stamp.isoformat())):
            require(targets(before, stamp) == targets(state, stamp),
                    "Η αλλαγή μεταφέρει ημερήσια ενέργεια σε διαφορετική θέση. Ελέγξτε το ιστορικό.")
        project(state, stamp)


RESULTS = {"DONE": "Έγινε", "NOSHOW": "Δεν προσήλθε", "MEDICAL": "Ιατρική αναβολή",
           "DEPT": "Αναβολή τμήματος", "TRANSFER": "Διακομιδή", "LEAVE": "Προσωρινό εξιτήριο"}


def sessions(state):
    grid, master = project(state)
    require(not grid.pending_count, "Εκκρεμούν αναπληρώσεις.")
    records = [dict(s, name=row["patient"].splitlines()[0]) for row in master
               for s in row.get("work_sessions", ())]
    require(len({s["sid"] for s in records}) == len(records), "Διπλή συνεδρία.")
    return records


def close_day(state, decisions, revision):
    today = date.fromisoformat(state["today"])
    records = sessions(state)
    require({s["sid"] for s in records if not s["reason"]} == set(decisions),
            "Ορίστε τελική έκβαση για κάθε ενεργή συνεδρία.")
    for item in records:
        if not item["reason"]:
            value = decisions[item["sid"]]
            require(value in ("DONE", "NOSHOW", "MEDICAL", "DEPT"), "Μη έγκυρη έκβαση.")
            item["reason"] = value
        require(item["reason"] in RESULTS, "Ανεπίλυτη συνεδρία.")
    performed = sum(r["reason"] == "DONE" for r in records)
    state["closed"][state["today"]] = dict(missed=len(records)-performed, performed=performed,
        patients=len(patients(state)), scheduled=len(records), revision=revision)
    state["actions"].pop(state["today"], None)
    state["today"] = next_day(today).isoformat()
    return records


def from_facts(data, start):
    state = initial(start)
    people, entries, staff = data[:3]
    state.update(therapists=list(staff.therapists), retired=list(staff.retired),
                 students=[student_data(s) for s in staff.students], next_id=len(people)+1)
    for p in people:
        state["patients"].append(dict(patient_id=p.patient_id, display_name=p.display_name,
            room=p.room, responsible_doctor=p.responsible_doctor or "", admitted=state["today"], exit=None))
    for e in entries:
        state["programme"].append(dict(asdict(e), start_time=e.start_time.strftime("%H:%M")))
    return state


def import_snapshot(file, launcher):
    root = file.parent
    if file.name.startswith("EKA_R08_"):
        source = launcher.PARENT
        bound = registry.bind(root, launcher.bind, source)
    else:
        source = large.SEED
        bound = large.bind(root)
    evidence, raw, data, _, _, base = bound
    rows, _, _ = checkpoint.resume(file, root/source, checkpoint.digest(raw), base, data, launcher.advance)
    data, rows, _ = registry.resolve(data, rows)
    state = from_facts(data, day.DATES[1])
    for stamp, cmd, _, _ in rows:
        if cmd not in (*day.ACTIONS, "ASOF24", "REFRESH"):
            state["actions"].setdefault(stamp, []).append(cmd)
    evidence.unchanged()
    validate(state)
    return state
