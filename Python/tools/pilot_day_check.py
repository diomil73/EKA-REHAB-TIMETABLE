"""R04. Derive a dated therapist grid from a fresh fictional workbook copy."""
from dataclasses import dataclass
from datetime import timedelta
from pathlib import Path
from functools import lru_cache
import re
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from rehab_core.base_schedule import materialize_sessions_for_date
from rehab_core.daily_state import build_daily_session_states
from rehab_core.recurring_conflicts import PHYSIOTHERAPIST_RESOURCE_TREATMENTS, _provider_key
from rehab_core.students import student_display_state
from rehab_excel.layout_contract import resolve_therapist_daily_cell_from_cells
from rehab_excel.patient_centric_preview import render_base_slot
from rehab_core.recurring_therapy_changes import recurring_entries_on_date, validate_effective_weekly_patient_slots
from rehab_excel.recurring_change_event_source import read_recurring_change_events
from rehab_excel.daily_input_therapist_projection_expected import build_therapist_daily_expected_grid
from rehab_excel.daily_input_therapist_projection_native import TherapistDailyCellExpectation
from rehab_excel.layout_contract import THERAPIST_DAILY_TIMES, THERAPIST_DAILY_BLOCKS, _excel_time
from rehab_excel.package_probe import WorkbookPackageProbe
from tools import pilot_staff_check as staff

r2 = staff.r2
r1 = r2.r1
require = r2.require
LOG = "PILOT_DAY_VIEWS"
HEADERS = ("ServiceDate", "Action", "Folder", "Sessions")
SHEET = "THERAPIST_DAILY"
FOLDER = r"R04_[a-zA-Z0-9._-]+"
ACTIONS = ("TODAY", "TOMORROW", "WED", "THU", "FRI")
DAYS = ("Δευτέρα", "Τρίτη", "Τετάρτη", "Πέμπτη", "Παρασκευή")
LABELS = ("Σήμερα", "Αύριο", *DAYS[2:])
DATES = tuple(staff.ANCHOR + timedelta(days=n) for n in range(5))
PROVIDERS = ("FICTIONAL PT", "FICTIONAL OT")
ROSTER = PROVIDERS + ("",) * 16  # original R03 and preserved mixed R04 only
PT_SCOPE = "PT_TEAM_1"
HEADER_CELLS = tuple(f"{c}{r}" for r in (1, 11) for c in "BCDEFGHIJ")
MASTER_COLUMNS = {"ΦΘ": "D", "Ρομποτικό": "E", "Πισίνα": "F", "Ανακλινόμενο": "G",
                  "Εργο": "H", "Λογο": "I", "ΕΦΑ": "J", "Ψυχ": "K"}
ADDRESSES = tuple(f"{col}{row}" for _, a, b in THERAPIST_DAILY_BLOCKS
                  for row in range(a, b + 1) for col in "BCDEFGHIJ")


@dataclass(frozen=True)
class View:
    index: int
    totals: tuple
    pt: int
    cells: tuple
    headers: tuple = ()
    student_positions: tuple = ()

    @property
    def date(self):
        return DATES[self.index].isoformat()

    @property
    def count(self):
        return self.totals[self.index]

    def fields(self):
        title = f"{DAYS[self.index]}  {DATES[self.index]:%d/%m/%Y}"
        summary = (f"ΦΘ {self.pt}    Εργο {self.count-self.pt}    Σύνολο {self.count}"
                   if self.count else "Χωρίς προγραμματισμένες συνεδρίες")
        if self.headers:
            summary = f"Συνεδρίες ΦΘ   {self.count}" if self.count else "Χωρίς συνεδρίες ΦΘ"
        buttons = tuple(f"{label}  ({n})" for label, n in zip(LABELS, self.totals))
        return (self.date, str(self.count), title, summary, *buttons)

    def wire(self):
        values = {c.cell: c.value or "" for c in self.cells}
        require(len(self.cells) == 126 and set(values) == set(ADDRESSES), "Incomplete therapist grid")
        for value in values.values():
            require(not value or (value.isprintable() and value.strip() == value
                    and value[0] not in "=+-@'#"), "Unsafe display value")
        extra = ()
        if self.headers:
            require(len(self.headers) == 18, "Invalid PT roster width")
            extra = (*self.headers, *("1" if i in self.student_positions else "0" for i in range(18)))
        return "\t".join((*self.fields(), *(values[a] for a in ADDRESSES), *extra, "END"))


def resolve(action, history):
    if action == "REFRESH":
        require(history, "Select a date first")
        return tuple(d.isoformat() for d in DATES).index(history[-1][0])
    require(action in ACTIONS, "Unknown date command")
    return ACTIONS.index(action)


def validate_history(rows):
    seen, events = set(), []
    for day, action, folder, count in rows:
        index = resolve(action, events)
        require(day == DATES[index].isoformat() and re.fullmatch(FOLDER, folder)
                and folder.casefold() not in seen and count in tuple(map(str, range(127))),
                "Invalid view history")
        seen.add(folder.casefold())
        events.append((day, action, folder, count))
    return tuple(events)


def history(path):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        log = book[LOG]
        require(log.sheet_state == "veryHidden" and tuple(c.value for c in log[1]) == HEADERS,
                "Unexpected date log")
        return validate_history(log.iter_rows(min_row=2, values_only=True))
    finally:
        book.close()


def validate_master(cells, patients, entries):
    headers = [i for i in range(1, 11)
               if str(cells.get(f"B{i}")).strip().casefold() == "Θάλαμος".casefold()
               and str(cells.get(f"C{i}")).strip().casefold() == "Ασθενής".casefold()]
    require(len(headers) == 1, "Missing or ambiguous MASTER header")
    rows = {}
    for address, value in cells.items():
        if re.fullmatch(r"C[0-9]+", address) and int(address[1:]) > headers[0] and value:
            name = str(value).strip().splitlines()[0].strip()
            require(name not in rows, "Duplicate MASTER name")
            rows[name] = address[1:]
    require(len(rows) == len(patients) and set(rows) == {p.display_name for p in patients},
            "MASTER and registry patients differ")
    for p in patients:
        for kind, col in MASTER_COLUMNS.items():
            items = [e for e in entries if e.patient_id == p.patient_id and e.treatment == kind]
            require(len(items) <= 1, "Grouped appointments not supported in R04")
            lines = str(cells.get(col + rows[p.display_name]) or "").strip().splitlines()
            expected = [] if not items else [items[0].start_time.strftime("%H:%M"),
                                              items[0].day_pattern, items[0].therapist_id]
            if items and items[0].therapist_id is None:
                expected.pop()
            require(lines == expected, "MASTER and PATIENT_PLANNER differ for " + kind)


def validate_layout(probe, *, pt_team=False):
    cells = probe.cell_values(SHEET)
    if not pt_team:
        require(tuple(cells.get(a) or "" for a in HEADER_CELLS) == ROSTER,
                "Unexpected therapist headers")
    for _, first, last in THERAPIST_DAILY_BLOCKS:
        require(tuple(_excel_time(cells.get(f"A{r}")) for r in range(first, last + 1))
                == THERAPIST_DAILY_TIMES, "Unexpected daily times")


def team_headers(state, date):
    """One header per PT and one numbered position per simultaneous placement.

    The name and colour follow the service date. A supervisor relation alone
    never assigns a patient to a student.
    """
    pts = state.therapists
    students = sorted(state.students, key=lambda s: int(s.student_id))
    require(pts and len({s.student_id for s in students}) == len(students), "Invalid team")
    capacity = max(1, max(sum(s.is_active(d) for s in students) for d in DATES))
    require(len(pts) + capacity <= 18, "PT and student roster exceeds 18 available columns")
    active = [student_display_state(s, date) for s in students if s.is_active(date)]
    labels = (*pts, *(s.label for s in active),
              *(f"Φοιτ.{i+1}" for i in range(len(active), capacity)))
    require(all(v and v.isprintable() and v.strip() == v and v[0] not in "=+-@'#"
                and _provider_key(v) and _provider_key(v) != _provider_key(PROVIDERS[1]) for v in labels)
            and len({_provider_key(v) for v in labels}) == len(labels), "Unsafe or ambiguous PT team")
    if getattr(state, "working", False):
        require(len(labels) <= 17, "Δεν υπάρχει ελεύθερη στήλη ΦΘ ή φοιτητή.")
        labels = (*labels[:2], "", *labels[2:])
        green = tuple(i if i < 2 else i+1 for i in range(len(pts), len(pts)+len(active)))
        return labels + ("",) * (18-len(labels)), green
    if getattr(state, "registry_demo", False):
        # The verified R05D pilot already reserves D for the cover provider.
        require(len(labels) <= 2, "Απαιτείται η ελεύθερη στήλη D της R05D.")
    elif getattr(state, "reserve_demo_cover", False):
        require(len(labels) == 17 and not students, "Expected 16 PTs and one student position")
        labels = (*labels[:2], "", *labels[2:])
    return labels + ("",) * (18-len(labels)), tuple(range(len(pts), len(pts)+len(active)))


def week(entries, people, changes=(), *, team=None):
    if getattr(team, "reserve_demo_cover", False):
        return _large_week(entries, people, changes, team=team)
    return _week(entries, people, changes, team=team)


def _week(entries, people, changes=(), *, team=None):
    available = {p.patient_id for p in people if not p.is_outpatient and p.status == "παρών"}
    require(entries or getattr(team, "working", False), "Missing source schedule")
    result = []
    for date in DATES:
        effective = recurring_entries_on_date(entries, baseline_date=getattr(team, "monday", staff.ANCHOR),
                                              target_date=date, changes=changes)
        validate_effective_weekly_patient_slots(effective)
        # Check the whole patient timetable before selecting the PT team's work.
        for e in effective:
            require(e.patient_id in available and e.treatment in MASTER_COLUMNS,
                    "Unsupported assignment or patient status")
            if e.treatment in PHYSIOTHERAPIST_RESOURCE_TREATMENTS:
                require(e.therapist_id in (team.therapists if team else PROVIDERS[:1])
                        and e.start_time in THERAPIST_DAILY_TIMES, "Unexpected PT resource")
            elif e.treatment == "Εργο":
                require(getattr(team, "working", False) or e.therapist_id in (None, PROVIDERS[1]), "Unexpected OT provider")
            if team is None:
                require(e.treatment in r2.KINDS and e.therapist_id == PROVIDERS[r2.KINDS.index(e.treatment)]
                        and e.start_time in THERAPIST_DAILY_TIMES and e.day_pattern in r2.DAYS,
                        "Unsupported legacy R04 assignment")
        sessions = tuple(materialize_sessions_for_date(effective, date))
        # Check provider bookings on the complete R02 source before projecting PT.
        require(len({(s.therapist_id, s.start_time) for s in sessions}) == len(sessions),
                "Conflicting appointments for provider")
        if team is not None:
            sessions = tuple(s for s in sessions if s.treatment in PHYSIOTHERAPIST_RESOURCE_TREATMENTS)
        result.append((effective, sessions))
    return tuple(result)


_large_week = lru_cache(maxsize=1)(_week)


def facts(path, *, pt_team=False):
    require(not r2._read_journal(path), "Unexpected daily operation")
    people, entries = tuple(r1.patients(path)), tuple(r2.schedule(path))
    state, events, settings = staff.read_staff(path)
    probe = WorkbookPackageProbe(path)
    validate_layout(probe, pt_team=pt_team)
    validate_master(probe.cell_values("MASTER_SCHEDULE"), people, entries)
    changes = read_recurring_change_events(path, entries=entries, baseline_date=staff.ANCHOR)
    return people, entries, state, events, settings, changes


def project(path, data, index, *, pt_team=False):
    people, entries, state, _, _, changes = data
    daily = week(entries, people, changes, team=state if pt_team else None)
    return render(path, people, state, daily, index, pt_team=pt_team)


def render(path, people, state, daily, index, *, pt_team):
    """Render a validated week, including a pilot-only date-specific projection."""
    entries, sessions = daily[index]
    date = DATES[index]
    headers, green = team_headers(state, date) if pt_team else ((), ())
    if sessions:
        ids = {s.session_id.rsplit("@", 1)[0] for s in sessions}
        if pt_team:
            if getattr(state, "reserve_demo_cover", False):
                layout = {f"A{start+i}": t for start in (2,12)
                          for i,t in enumerate(THERAPIST_DAILY_TIMES)}
            else:
                layout = WorkbookPackageProbe(path).cell_values(SHEET)
            if tuple(layout.get(a) or "" for a in HEADER_CELLS) != headers:
                # The roster changed. Compute against the desired daily headers.
                # The saved result is checked against the canonical renderer below.
                layout.update(zip(HEADER_CELLS, headers))
                patients = {p.patient_id: p for p in people}
                by_id = {e.base_entry_id: e for e in entries}
                values = {}
                for session in sessions:
                    item = by_id[session.session_id.rsplit("@", 1)[0]]
                    key = resolve_therapist_daily_cell_from_cells(layout, item.therapist_id, item.start_time)
                    require(key in ADDRESSES and key not in values, "Ambiguous PT clock")
                    values[key] = render_base_slot(item.therapist_id, item.start_time, (item,), patients).text
                cells = tuple(TherapistDailyCellExpectation(a, values.get(a)) for a in ADDRESSES)
                return View(index, tuple(len(s) for _, s in daily), len(sessions), cells, headers, green)
        grid = build_therapist_daily_expected_grid(
            path, service_date=date, expected_provider_headers=headers or ROSTER,
            base_entries=tuple(e for e in entries if e.base_entry_id in ids),
            sessions=sessions, states=tuple(build_daily_session_states(sessions, target_date=date)),
            patients=people, students=state.students, provider_labels={p: p for p in (state.therapists if pt_team else PROVIDERS)})
        require(grid.occupied_cells == len(sessions)
                and {a.assignment_id for a in grid.expected_assignments} == ids,
                "Daily assignment loss")
        cells = grid.cells
    else:
        cells = tuple(TherapistDailyCellExpectation(a, None) for a in ADDRESSES)
    return View(index, tuple(len(s) for _, s in daily),
                sum(s.treatment in PHYSIOTHERAPIST_RESOURCE_TREATMENTS for s in sessions),
                cells, headers, green)


def check_saved(path, view):
    if view.headers:
        cells = WorkbookPackageProbe(path).cell_values(SHEET)
        require(tuple(cells.get(a) or "" for a in HEADER_CELLS) == view.headers,
                "Saved PT roster differs from selected day")
    sheet = load_workbook(path, read_only=True, data_only=False)
    try:
        actual = {c.coordinate: c.value for row in sheet[SHEET].iter_rows(max_row=18, max_col=10)
                  for c in row if c.value is not None and c.coordinate in ADDRESSES}
        require(actual == {c.cell: c.value for c in view.cells if c.value is not None},
                "Saved therapist grid differs from requested date")
    finally:
        sheet.close()


def main(folder, *, pt_team=False):
    root = ROOT / "Excel" / "previews"
    require(folder.parent.resolve() == root.resolve() and re.fullmatch(FOLDER, folder.name), "R04 path")
    evidence = r2._Evidence(root)
    prefix = folder.name + "/"
    before = folder / "before.xlsm"
    r1.validate_package(evidence.read(prefix + before.name))
    try:
        action = evidence.read(prefix + "request.txt", 64).decode("utf-8-sig")
        view = project(before, facts(before, pt_team=pt_team), resolve(action, history(before)),
                       pt_team=pt_team)
        answer = view.wire()
        evidence.unchanged()
        with (folder / "plan.txt").open("x", encoding="utf-8-sig") as out:
            out.write(answer)
    except Exception as exc:
        with (folder / "failure.log").open("x", encoding="utf-8") as out:
            traceback.print_exc(file=out)
        with (folder / "error.txt").open("x", encoding="utf-8-sig") as out:
            out.write(type(exc).__name__ + " " + str(exc)[:240])
        return 2
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2 and not (len(sys.argv) == 3 and sys.argv[2] == "--pt-team"):
        raise SystemExit(2)
    raise SystemExit(main(Path(sys.argv[1]), pt_team=len(sys.argv) == 3))
