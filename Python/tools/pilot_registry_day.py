"""R08. Replay fictional registrations on a verified, read-only R05D weekly source."""
from dataclasses import asdict, dataclass
from datetime import time
import re

from rehab_core.models import Patient, BaseScheduleEntry
from rehab_core.registration import NewPatientRequest, validate_new_patient
from tools import pilot_day_check as day
from tools.pilot_program_check import ROOMS

require = day.require
MARKER = "R08_registry"
ADMIT = re.compile(r"ADMIT\|([AB][0-9]{2})\|([0-9])\|([0-9])\|([0-9])\|(-|[0-9])")
# First admission day is Tuesday. No new assignment on historical Monday.
PATTERNS = ("Τρ-Τε-Πε-Πα", "Τρ-Πε", "Τρ-Τε", "Τρ")
TIMES = tuple(t.strftime("%H:%M") for t in day.THERAPIST_DAILY_TIMES)


@dataclass(frozen=True)
class RegistryTeam(day.staff.Staff):
    registry_demo = True
    reserve_demo_cover = True


def prepare(facts):
    people, entries, staff, events, settings, changes = facts
    team = RegistryTeam(staff.therapists, staff.students, staff.retired)
    week = day.week(entries, people, changes, team=team)
    return (people, entries, team, events, settings, changes), (
        (day.DATES[1].isoformat(), "ASOF24", MARKER, str(len(week[1][1]))),)


def bind(root, verified, parent):
    evidence, raw, original, menu, pid, _ = verified(root)
    current = day.facts(root / parent, pt_team=True)
    require(current == original, "Το εικονικό μητρώο διαφέρει από την αποδεκτή έκδοση.")
    facts, base = prepare(current)
    evidence.unchanged()
    return evidence, raw, facts, menu, pid, base


def enabled(base):
    return bool(base and base[0][2] == MARKER)


def identity(people):
    number = len(people) + 1
    return f"R08-{number:03}", f"Ασθενής DEMO {number:03}"


def add(facts, command):
    people, entries, team, events, settings, changes = facts
    match = ADMIT.fullmatch(command)
    require(match and getattr(team, "registry_demo", False), "Μη έγκυρη εικονική εγγραφή.")
    room, pattern, provider, pt, ot = match.groups()
    require(room in ROOMS and int(pattern) < len(PATTERNS)
            and int(provider) < len(team.therapists) and int(pt) < len(TIMES)
            and (ot == "-" or int(ot) < len(TIMES)), "Μη έγκυρη επιλογή προγράμματος.")
    require(ot != pt, "Η ΦΘ και η εργοθεραπεία πρέπει να έχουν διαφορετική ώρα.")
    pid, name = identity(people)
    request = NewPatientRequest(pid, name, room=room, status="παρών")
    check = validate_new_patient(request, existing_patients=people, allowed_rooms=ROOMS,
                                 allowed_statuses=("παρών",))
    require(check.allowed and all(p.display_name != name for p in people), "Διπλή ή μη έγκυρη εγγραφή.")
    updated = (*people, Patient(**asdict(request)))
    days = PATTERNS[int(pattern)]
    planned = [BaseScheduleEntry(pid+"-PT", pid, "ΦΘ", time.fromisoformat(TIMES[int(pt)]),
                                 days, team.therapists[int(provider)])]
    if ot != "-":
        planned.append(BaseScheduleEntry(pid+"-OT", pid, "Εργο", time.fromisoformat(TIMES[int(ot)]),
                                         days, day.PROVIDERS[1]))
    combined = (*entries, *planned)
    # Validate all weekdays, including days outside the navigation controls.
    try:
        day.week(combined, updated, changes, team=team)
    except (RuntimeError, ValueError) as exc:
        raise ValueError("Ελέγξτε τη διαθεσιμότητα ΦΘ και εργοθεραπείας για όλες τις ημέρες.") from exc
    return updated, combined, team, events, settings, changes


def resolve(facts, rows, request=None):
    """Expand the registry, leaving original journal counts intact for checkpoint replay."""
    if not enabled(rows):
        return facts, rows, request
    date = day.DATES[1].isoformat()
    daily = []
    for stamp, action, folder, count in rows:
        if action.startswith("ADMIT|"):
            require(stamp == date, "Η εγγραφή γίνεται μόνο στο Σήμερα.")
            facts = add(facts, action)
            action = "REFRESH"
        daily.append((stamp, action, folder, count))
    if request and request.startswith("ADMIT|"):
        require(rows[-1][0] == date, "Επιστρέψτε στο Σήμερα για νέα εγγραφή.")
        facts = add(facts, request)
        request = "REFRESH"
    # Daily replay uses the expanded weekly roster. The outer checkpoint reader
    # verifies each stored count at its actual point in time, before the next edit.
    week = day.week(facts[1], facts[0], facts[5], team=facts[2])
    totals = {d.isoformat(): str(len(pair[1])) for d, pair in zip(day.DATES, week, strict=True)}
    return facts, tuple((d, cmd, f, totals[d]) for d, cmd, f, _ in daily), request


def first_slot(facts):
    """Suggest the first free weekly slot for the initial form selections."""
    for slot in range(len(TIMES)):
        try:
            add(facts, f"ADMIT|{ROOMS[0]}|0|0|{slot}|-")
        except ValueError:
            continue
        return slot
    return None


def dialog(tk, panel, facts):
    from tkinter import ttk
    suggested = first_slot(facts)
    window = tk.Toplevel(panel)
    window.withdraw()
    window.transient(panel)
    window.title("ΕΚΑ • Νέος εικονικός ασθενής")
    window.resizable(False, False)
    window.attributes("-topmost", True)
    body = ttk.Frame(window, padding=18)
    body.grid()
    ttk.Label(body, text=identity(facts[0])[1], font=("Segoe UI", 13, "bold")).grid(
        row=0, column=0, columnspan=2, sticky="w")
    ttk.Label(body, text="Εικονική εγγραφή από Τρίτη 24/11/2026").grid(
        row=1, column=0, columnspan=2, pady=(2, 12), sticky="w")
    fields = []
    for i, (label, values, index) in enumerate((
            ("Θάλαμος", ROOMS, 0), ("Ημέρες θεραπειών", PATTERNS, 0),
            ("Φυσικοθεραπευτής", facts[2].therapists, 0), ("Ώρα ΦΘ", TIMES, suggested),
            ("Εργοθεραπεία", ("Χωρίς εργοθεραπεία", *TIMES), 0)), 2):
        ttk.Label(body, text=label).grid(row=i, column=0, sticky="w", padx=(0, 12))
        field = ttk.Combobox(body, state="readonly", values=values, width=24)
        if index is not None:
            field.current(index)
        field.grid(row=i, column=1, pady=4)
        fields.append(field)
    result = None

    def submit():
        nonlocal result
        room, days, pt, slot, ot = [f.current() for f in fields]
        if slot < 0:
            fields[3].focus_set()
            return
        result = f"ADMIT|{ROOMS[room]}|{days}|{pt}|{slot}|{ot-1 if ot else '-'}"
        window.destroy()

    ttk.Button(body, text="Ακύρωση", command=window.destroy).grid(row=7, column=0, pady=(14, 0))
    ttk.Button(body, text="Προεπισκόπηση", command=submit).grid(row=7, column=1, pady=(14, 0))
    window.bind("<Escape>", lambda event: window.destroy())
    window.update_idletasks()
    x = (window.winfo_screenwidth()-window.winfo_reqwidth())//2
    y = (window.winfo_screenheight()-window.winfo_reqheight())//2
    window.geometry(f"+{max(0,x)}+{max(0,y)}")
    window.deiconify()
    window.wait_visibility()
    window.grab_set()
    panel.wait_window(window)
    return result


def preview(facts, command):
    updated = add(facts, command)
    person = updated[0][-1]
    lines = [f"{person.display_name} · {person.room}"]
    for entry in updated[1][len(facts[1]):]:
        lines.append(f"{entry.treatment} · {entry.day_pattern} · {entry.start_time:%H:%M} · {entry.therapist_id}")
    return "\n".join(lines + ["Καταχώριση στο εικονικό πρόγραμμα R08;"])


def check_example(grid, master, clock):
    """Check both projections against the known third fictional patient."""
    name = "Ασθενής DEMO 003"
    require(len(master) == 3 and master[-1]["patient"] == name, "R08 registry projection")
    therapies = master[-1]["treatments"]
    require(therapies["ΦΘ"] == [dict(time=clock, therapist=day.PROVIDERS[0])]
            and therapies["Εργο"] == [dict(time="12:15", therapist=day.PROVIDERS[1])],
            "R08 weekly projection")
    require([c.cell for c in grid.cells if c.value == name] == ["B"+str(2+TIMES.index(clock))],
            "R08 daily projection")
