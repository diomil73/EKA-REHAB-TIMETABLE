"""R04. Derive a dated therapist grid from a fresh fictional workbook copy."""
from dataclasses import dataclass
from datetime import timedelta
from pathlib import Path
import re
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from rehab_core.base_schedule import materialize_sessions_for_date
from rehab_core.daily_state import build_daily_session_states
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
ROSTER = PROVIDERS + ("",) * 16
ADDRESSES = tuple(f"{col}{row}" for _, a, b in THERAPIST_DAILY_BLOCKS
                  for row in range(a, b + 1) for col in "BCDEFGHIJ")


@dataclass(frozen=True)
class View:
    index: int
    totals: tuple
    pt: int
    cells: tuple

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
        buttons = tuple(f"{label}  ({n})" for label, n in zip(LABELS, self.totals))
        return (self.date, str(self.count), title, summary, *buttons)

    def wire(self):
        values = {c.cell: c.value or "" for c in self.cells}
        require(len(self.cells) == 126 and set(values) == set(ADDRESSES), "Incomplete therapist grid")
        for value in values.values():
            require(not value or (value.isprintable() and value.strip() == value
                    and value[0] not in "=+-@'#"), "Unsafe display value")
        return "\t".join((*self.fields(), *(values[a] for a in ADDRESSES), "END"))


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
                and folder.casefold() not in seen and count in tuple(map(str, range(15))),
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
        require(not any(str(cells.get(col + rows[p.display_name]) or "").strip() for col in "EFGIJK"),
                "Unexpected additional specialty in MASTER")
        for kind, col in zip(r2.KINDS, "DH"):
            items = [e for e in entries if e.patient_id == p.patient_id and e.treatment == kind]
            require(len(items) <= 1, "Grouped appointments not supported in R04")
            lines = str(cells.get(col + rows[p.display_name]) or "").strip().splitlines()
            expected = [] if not items else [items[0].start_time.strftime("%H:%M"),
                                              items[0].day_pattern, items[0].therapist_id]
            require(lines == expected, "MASTER and PATIENT_PLANNER differ for " + kind)


def validate_layout(probe):
    cells = probe.cell_values(SHEET)
    require(tuple(cells.get(f"{c}{r}") or "" for r in (1, 11) for c in "BCDEFGHIJ") == ROSTER,
            "Unexpected therapist headers")
    for _, first, last in THERAPIST_DAILY_BLOCKS:
        require(tuple(_excel_time(cells.get(f"A{r}")) for r in range(first, last + 1))
                == THERAPIST_DAILY_TIMES, "Unexpected daily times")


def week(entries, people, changes=()):
    available = {p.patient_id for p in people if not p.is_outpatient and p.status == "παρών"}
    require(entries, "Missing source schedule")
    result = []
    for date in DATES:
        effective = recurring_entries_on_date(entries, baseline_date=staff.ANCHOR,
                                              target_date=date, changes=changes)
        validate_effective_weekly_patient_slots(effective)
        for e in effective:
            require(e.patient_id in available and e.treatment in r2.KINDS
                    and e.therapist_id == PROVIDERS[r2.KINDS.index(e.treatment)]
                    and e.start_time in THERAPIST_DAILY_TIMES and e.day_pattern in r2.DAYS,
                    "Unsupported assignment or patient status")
        sessions = tuple(materialize_sessions_for_date(effective, date))
        # R02 permits only individual, aligned slots. OT is also a named resource here.
        require(len({(s.therapist_id, s.start_time) for s in sessions}) == len(sessions),
                "Conflicting appointments for provider")
        result.append((effective, sessions))
    return tuple(result)


def facts(path):
    require(not r2._read_journal(path), "Unexpected daily operation")
    people, entries = tuple(r1.patients(path)), tuple(r2.schedule(path))
    state, events, settings = staff.read_staff(path)
    probe = WorkbookPackageProbe(path)
    validate_layout(probe)
    validate_master(probe.cell_values("MASTER_SCHEDULE"), people, entries)
    changes = read_recurring_change_events(path, entries=entries, baseline_date=staff.ANCHOR)
    return people, entries, state, events, settings, changes


def project(path, data, index):
    people, entries, state, _, _, changes = data
    daily = week(entries, people, changes)
    entries, sessions = daily[index]
    date = DATES[index]
    if sessions:
        ids = {s.session_id.rsplit("@", 1)[0] for s in sessions}
        grid = build_therapist_daily_expected_grid(
            path, service_date=date, expected_provider_headers=ROSTER,
            base_entries=tuple(e for e in entries if e.base_entry_id in ids),
            sessions=sessions, states=tuple(build_daily_session_states(sessions, target_date=date)),
            patients=people, students=state.students, provider_labels={p: p for p in PROVIDERS})
        require(grid.occupied_cells == len(sessions)
                and {a.assignment_id for a in grid.expected_assignments} == ids,
                "Daily assignment loss")
        cells = grid.cells
    else:
        cells = tuple(TherapistDailyCellExpectation(a, None) for a in ADDRESSES)
    return View(index, tuple(len(s) for _, s in daily), sum(s.treatment == "ΦΘ" for s in sessions), cells)


def check_saved(path, view):
    sheet = load_workbook(path, read_only=True, data_only=False)
    try:
        actual = {c.coordinate: c.value for row in sheet[SHEET].iter_rows(max_row=18, max_col=10)
                  for c in row if c.value is not None and c.coordinate in ADDRESSES}
        require(actual == {c.cell: c.value for c in view.cells if c.value is not None},
                "Saved therapist grid differs from requested date")
    finally:
        sheet.close()


def main(folder):
    root = ROOT / "Excel" / "previews"
    require(folder.parent.resolve() == root.resolve() and re.fullmatch(FOLDER, folder.name), "R04 path")
    evidence = r2._Evidence(root)
    prefix = folder.name + "/"
    before = folder / "before.xlsm"
    r1.validate_package(evidence.read(prefix + before.name))
    try:
        action = evidence.read(prefix + "request.txt", 64).decode("utf-8-sig")
        view = project(before, facts(before), resolve(action, history(before)))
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
    if len(sys.argv) != 2:
        raise SystemExit(2)
    raise SystemExit(main(Path(sys.argv[1])))
