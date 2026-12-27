"""R03 fictional-only staff validation. Never open Excel, save or replace the live file."""
from dataclasses import dataclass, replace
from datetime import datetime, timedelta
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from openpyxl import load_workbook
from openpyxl.utils.datetime import WINDOWS_EPOCH
from rehab_core.models import Student
from rehab_core.registration import (NewStudentRequest, NewTherapistRequest, validate_new_student,
                                     validate_new_therapist, _key)
from rehab_core.student_ids import next_sequential_student_id
from rehab_excel.student_registration import excel_date_serial, resolve_boolean_cell_value
from rehab_excel.student_registry import STUDENT_REGISTRY_HEADERS, read_students
from rehab_excel.reader import read_settings
from tools import start_fictional_program_pilot as r2
from tools.pilot_program_check import ANCHOR

require = r2.require
LOG = "PILOT_STAFF_LOG"
HEADERS = ("ServiceDate", "Action", "Request", "BeforeFolder")
FOLDER = r"R03_[a-zA-Z0-9._-]+"
LAST_DAY = ANCHOR - timedelta(days=1)
PT = "DEMO PT 02"
TRAINEE = "DEMO STUDENT 01"
EXERCISE = ("ADD_PT|" + PT,
            f"ADD_STUDENT|{TRAINEE}|02/11/2026|29/01/2027|{PT}|1|0",
            "END_STUDENT|1", "RETIRE_PT|" + PT)


@dataclass(frozen=True)
class Staff:
    therapists: tuple = ("FICTIONAL PT",)
    students: tuple = ()
    retired: tuple = ()


def clean_name(name):
    require(name == name.strip() and 0 < len(name) <= 100 and name.isprintable()
            and name[0] not in "=+-@'" and "|" not in name, "Μη αποδεκτό ονοματεπώνυμο.")
    return name


def parse_day(value):
    try:
        day = datetime.strptime(value, "%d/%m/%Y").date()
        if day.year >= 1901:
            return day
    except ValueError:
        pass
    raise RuntimeError("Χρησιμοποιήστε έγκυρη ημερομηνία ΗΗ/ΜΜ/ΕΕΕΕ.")


def change(staff, request, assigned=(), *, effective=ANCHOR):
    """Return the new state and the single target row. End dates are inclusive."""
    action, *args = request.split("|")
    pts, students = staff.therapists, staff.students
    if action == "ADD_PT" and len(args) == 1:
        name = clean_name(args[0])
        check = validate_new_therapist(NewTherapistRequest(name),
            existing_therapist_names=pts + staff.retired + ("FICTIONAL OT",))
        require(check.allowed, "Το όνομα υπάρχει ήδη στο μητρώο ή στο ιστορικό.")
        return replace(staff, therapists=pts + (name,)), len(pts) + 2
    if action == "ADD_STUDENT" and len(args) == 6:
        name, start, end, supervisor, cover, robot = args
        require(cover in ("0", "1") and robot in ("0", "1"), "Μη έγκυρες επιλογές.")
        require(not supervisor or supervisor in pts, "Επιλέξτε διαθέσιμο επόπτη.")
        req = NewStudentRequest(next_sequential_student_id(students), clean_name(name),
                                parse_day(start), parse_day(end), supervisor or None,
                                cover == "1", robot == "1")
        check = validate_new_student(req, existing_students=students, known_therapist_ids=pts)
        require(check.allowed, "Ελέγξτε την έναρξη και τη λήξη πρακτικής.")
        require(not any(_key(s.display_name) == _key(name) and s.placement_start == req.placement_start
                        and s.placement_end == req.placement_end for s in students),
                "Η ίδια πρακτική έχει ήδη καταχωριστεί.")
        new = Student(**vars(req))
        return replace(staff, students=students + (new,)), len(students) + 2
    if action == "END_STUDENT" and len(args) == 1:
        for i, student in enumerate(students):
            if student.student_id == args[0]:
                require(student.placement_start <= LAST_DAY and student.is_active(ANCHOR),
                        "Η πρακτική δεν μπορεί να λήξει στις 22/11/2026.")
                require(not any(_key(x) in {_key(student.student_id), _key(student.display_name),
                                            _key("Φοιτ." + student.student_id)} for x in assigned),
                        "Υπάρχει ανάθεση. Χρειάζεται πρώτα έλεγχος του προγράμματος.")
                ended = replace(student, placement_end=LAST_DAY)
                return replace(staff, students=students[:i] + (ended,) + students[i+1:]), i + 2
    if action == "RETIRE_PT" and len(args) == 1 and args[0] in pts:
        name = args[0]
        require(not any(_key(x) == _key(name) for x in assigned),
                "Υπάρχει πρόγραμμα σε αυτόν τον θεραπευτή. Η αποχώρηση ακυρώθηκε.")
        require(not any(s.supervisor_therapist_id == name and s.placement_end >= effective for s in students),
                "Υπάρχει ενεργή ή μελλοντική εποπτεία. Η αποχώρηση ακυρώθηκε.")
        require(len(pts) > 1, "Δεν μπορεί να αποχωρήσει ο τελευταίος θεραπευτής.")
        return replace(staff, therapists=tuple(p for p in pts if p != name),
                       retired=staff.retired + (name,)), pts.index(name) + 2
    raise RuntimeError("Μη έγκυρη ενέργεια μητρώου.")


def student_cells(s, settings):
    return (s.student_id, s.display_name, excel_date_serial(s.placement_start),
            excel_date_serial(s.placement_end), s.supervisor_therapist_id or "",
            resolve_boolean_cell_value(s.replacement_capable, settings.yes_no_values),
            resolve_boolean_cell_value(s.robotic_capable, settings.yes_no_values))


def read_staff(path):
    """Replay only the staff log. Do not retroactively apply today's assignments to past events."""
    settings = read_settings(path)
    wb = load_workbook(path, read_only=True, data_only=False)
    try:
        require(wb.epoch == WINDOWS_EPOCH and wb[LOG].sheet_state == "veryHidden"
                and wb["STUDENTS"].sheet_state == "veryHidden", "R03 schema")
        log = wb[LOG]
        require(tuple(c.value for c in log[1]) == HEADERS, "Invalid R03 history")
        staff, history, seen = Staff(), [], set()
        for day, action, request, folder in log.iter_rows(min_row=2, values_only=True):
            require(day == ANCHOR.isoformat() and request.split("|")[0] == action
                    and re.fullmatch(FOLDER, folder) and folder not in seen, "Unexpected R03 action")
            staff, _ = change(staff, request)
            history.append((request, folder))
            seen.add(folder)
        roster = tuple(row[0] for row in wb["SETTINGS"].iter_rows(max_col=1, values_only=True))
        require(roster[:len(staff.therapists)+1] == ("THERAPISTS_FTH",) + staff.therapists
                and all(v is None for v in roster[len(staff.therapists)+1:])
                and settings.therapist_names == staff.therapists
                and settings.occupational_therapist_names == ("FICTIONAL OT",), "PT roster differs")
        sheet = wb["STUDENTS"]
        require(tuple(c.value for c in sheet[1]) == STUDENT_REGISTRY_HEADERS, "STUDENTS schema")
        for i, row in enumerate(sheet.iter_rows(min_row=2), 1):
            if i > len(staff.students):
                require(all(c.value is None for c in row), "Unexpected student row")
            else:
                require(all(c.data_type != "f" for c in row) and str(row[0].value) == staff.students[i-1].student_id
                        and tuple(c.value for c in row[5:7]) == student_cells(staff.students[i-1], settings)[5:],
                        "Student position, capability or formula differs")
        for name in ("DAILY_CHANGE_LEDGER", "PROGRAM_WEEKLY_SLOTS", "OUTPATIENT_SCHEDULE"):
            require(not any(v is not None for row in wb[name].iter_rows(min_row=2, values_only=True)
                            for v in row), "Unsupported grouped, dated or outpatient state")
    finally:
        wb.close()
    require(tuple(read_students(path)) == staff.students, "Saved students differ from history")
    return staff, tuple(history), settings


def plan(path, request):
    require(not r2._read_journal(path), "Unexpected daily journal")
    state, history, settings = read_staff(path)
    assigned = tuple(e.therapist_id for e in r2.schedule(path) if e.therapist_id)
    updated, row = change(state, request, assigned)
    action = request.split("|")[0]
    fields = [action, str(row), str(len(history)+2)]
    if action == "ADD_STUDENT":
        fields.extend(map(str, student_cells(updated.students[-1], settings)))
    elif action == "END_STUDENT":
        fields.append(str(excel_date_serial(LAST_DAY)))
    return "\t".join(fields)


def check_staged(before, after, request, folder):
    """Re-read the in-memory edit from a separate Excel copy before allowing Save."""
    state, events, settings = read_staff(before)
    entries = r2.schedule(before)
    expected, _ = change(state, request, tuple(e.therapist_id for e in entries if e.therapist_id))
    actual, history, updated = read_staff(after)
    require(actual == expected and history == events + ((request, folder),)
            and updated == replace(settings, therapist_names=expected.therapists),
            "The staged registry differs from the requested change")
    require(not r2._read_journal(after) and r2.schedule(after) == entries
            and r2.r1.patients(after) == r2.r1.patients(before),
            "Programme, patients or daily journal changed during registration")


def main(folder, *, staged=False):
    root = ROOT / "Excel" / "previews"
    require(folder.parent.resolve() == root.resolve() and re.fullmatch(FOLDER, folder.name), "R03 path")
    evidence = r2._Evidence(root)
    prefix = folder.name + "/"
    raw = evidence.read(prefix + "before.xlsm")
    r2.r1.validate_package(raw)
    request = evidence.read(prefix + "request.txt", 4096).decode("utf-8-sig")
    try:
        answer = plan(folder / "before.xlsm", request)
        if staged:
            require(evidence.read(prefix + "plan.txt", 4096).decode("utf-8-sig") == answer,
                    "Staff plan changed")
            r2.r1.validate_package(evidence.read(prefix + "staged.xlsm"))
            check_staged(folder / "before.xlsm", folder / "staged.xlsm", request, folder.name)
    except RuntimeError as exc:
        with (folder / "error.txt").open("x", encoding="utf-8-sig") as out:
            out.write(str(exc))
        return 2
    evidence.unchanged()
    if staged:
        return 0
    with (folder / "plan.txt").open("x", encoding="utf-8-sig") as out:
        out.write(answer)
    return 0


if __name__ == "__main__":
    if len(sys.argv) not in (2, 3) or (len(sys.argv) == 3 and sys.argv[2] != "--staged"):
        raise SystemExit(2)
    raise SystemExit(main(Path(sys.argv[1]), staged=len(sys.argv) == 3))
