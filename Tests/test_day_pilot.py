"""R04 integration with the existing readers, stable IDs and dated renderer."""
import json
from dataclasses import replace
from io import StringIO
from contextlib import redirect_stdout
from rehab_core.models import Student
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook
from rehab_core.recurring_therapy_changes import RecurringTherapyChangeError
from rehab_excel.daily_input_journal import JOURNAL_HEADERS, JOURNAL_SHEET
from rehab_excel.recurring_change_event_source import HEADERS, SHEET_NAME
from rehab_excel.stable_recurring_ids import REGISTRY_HEADERS, REGISTRY_SHEET
from rehab_excel.student_registry import STUDENT_REGISTRY_HEADERS
from rehab_excel.weekly_slots_source import HEADERS as WEEKLY_HEADERS
from tools import start_fictional_day_pilot as release
from tools import pilot_day_check as day
from tools import pilot_day_controls as controls


def example():
    wb = Workbook()
    settings = wb.active
    settings.title = "SETTINGS"
    settings.append(["THERAPISTS_FTH"])
    settings["A2"], settings["J2"] = day.PROVIDERS
    settings["G2"], settings["G3"] = "ΝΑΙ", "ΟΧΙ"
    for name, headers in ((JOURNAL_SHEET, JOURNAL_HEADERS), (day.LOG, day.HEADERS),
                          (day.staff.LOG, day.staff.HEADERS), ("STUDENTS", STUDENT_REGISTRY_HEADERS)):
        sheet = wb.create_sheet(name)
        sheet.append(headers)
        sheet.sheet_state = "veryHidden"
    wb[JOURNAL_SHEET].protection.sheet = True
    wb.create_sheet("PROGRAM_WEEKLY_SLOTS").append(WEEKLY_HEADERS)
    wb.create_sheet("DAILY_CHANGE_LEDGER").append(["Header"])
    wb.create_sheet("OUTPATIENT_SCHEDULE").append(["Header"])
    grid = wb.create_sheet(day.SHEET)
    grid["B1"], grid["C1"] = day.PROVIDERS
    for start in (2, 12):
        for i, t in enumerate(day.THERAPIST_DAILY_TIMES, start):
            grid.cell(i, 1, t)
    patients = wb.create_sheet("PATIENTS")
    patients.append(["PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση"])
    planner = wb.create_sheet("PATIENT_PLANNER")
    planner.append(["PatientID", "Ασθενής", "ΦΘ_Ώρα", "ΦΘ_Ημέρες", "ΦΘ_Θεραπευτής",
                    "Εργο_Ώρα", "Εργο_Ημέρες", "Εργο_Θεραπευτής"])
    registry = wb.create_sheet(REGISTRY_SHEET)
    registry.append(REGISTRY_HEADERS)
    master = wb.create_sheet("MASTER_SCHEDULE")
    master["B3"], master["C3"] = "Θάλαμος", "Ασθενής"
    for i, (name, pt, ot) in enumerate((("FICTIONAL PATIENT A", "08:30", "09:15"),
                                       ("DEMO PILOT 01 UPDATED", "10:45", "10:00")), 1):
        pid = f"P{i}"
        patients.append([pid, "A01", name, "Ο", "παρών"])
        planner.append([pid, name, pt, "Δε-Τρ", "FICTIONAL PT", ot, "Δε-Τρ", "FICTIONAL OT"])
        registry.append([f"assignment:fictionalPT{i}", pid, "ΦΘ"])
        registry.append([f"assignment:fictionalOT{i}", pid, "Εργο"])
        master.cell(3+i, 3, name + "\nDoctor")
        master.cell(3+i, 4, pt + "\nΔε-Τρ\nFICTIONAL PT")
        master.cell(3+i, 8, ot + "\nΔε-Τρ\nFICTIONAL OT")
    return wb


class DayPilotTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.path = self.root / "sample.xlsm"
        self.wb = example()
        self.addCleanup(self.wb.close)
        self.wb.save(self.path)

    def view(self, i):
        return day.project(self.path, day.facts(self.path), i)

    def change(self, when, days=None):
        changes = self.wb.create_sheet(SHEET_NAME)
        changes.append(HEADERS)
        changes.append(["change:fictional1234", "assignment:fictionalPT2", "P2",
                        "2026-11-24", None, when, days, "test"])
        self.wb.save(self.path)

    def test_existing_schedule_all_dates_and_transport(self):
        before = self.path.read_bytes()
        for i in range(5):
            view = self.view(i)
            self.assertEqual(view.totals, (4, 4, 0, 0, 0))
            fields = view.wire().split("\t")
            self.assertEqual(len(fields), 136)
            self.assertEqual(fields[-1], "END")
            saved = dict(zip(day.ADDRESSES, fields[9:-1], strict=True))
            self.assertEqual(sum(bool(x) for x in saved.values()), view.count)
            if i < 2:
                self.assertEqual(saved["B2"], saved["C3"])
                self.assertEqual(saved["B5"], saved["C4"])
                self.assertEqual(saved["B5"], "DEMO PILOT 01 UPDATED")
                self.assertEqual(saved["C3"], "FICTIONAL PATIENT A")
            else:
                self.assertFalse(any(saved.values()))
        self.assertEqual(self.path.read_bytes(), before)

    def test_tomorrow_change_preserves_monday_and_materializes_future_pattern(self):
        first = self.view(0)
        self.change("12:15", "Τρ-Πε")
        self.assertEqual(self.view(0).cells, first.cells)
        self.assertEqual(self.view(1).totals, (4, 4, 0, 1, 0))
        for i in (1, 3):
            values = {c.cell:c.value for c in self.view(i).cells}
            self.assertEqual(values["B7"], "DEMO PILOT 01 UPDATED")
            self.assertIsNone(values["B5"])

    def test_patient_collision_across_specialties_rejected(self):
        self.change("10:00")
        with self.assertRaises(RecurringTherapyChangeError):
            self.view(0)

    def test_provider_collision_rejected(self):
        self.change("08:30")
        with self.assertRaisesRegex(RuntimeError, "provider"):
            self.view(1)

    def test_rebuild_uses_updated_master_and_planner(self):
        old = self.view(1)
        self.wb["PATIENT_PLANNER"]["C3"] = "11:30"
        self.wb.save(self.path)
        with self.assertRaisesRegex(RuntimeError, "MASTER"):
            self.view(1)
        self.wb["MASTER_SCHEDULE"]["D5"] = "11:30\nΔε-Τρ\nFICTIONAL PT"
        self.wb.save(self.path)
        self.assertNotEqual(old.cells, self.view(1).cells)
        self.assertEqual(dict((c.cell, c.value) for c in self.view(1).cells)["B6"], "DEMO PILOT 01 UPDATED")

    def test_bad_layout_blocks_even_an_empty_day(self):
        for addr, value in (("A12", "09:15"), ("D11", "OTHER"), ("B1", "UNKNOWN")):
            old = self.wb[day.SHEET][addr].value
            self.wb[day.SHEET][addr] = value
            self.wb.save(self.path)
            with self.assertRaisesRegex(RuntimeError, "Unexpected"):
                self.view(2)
            self.wb[day.SHEET][addr] = old

    def test_blank_day_must_have_no_leftovers_even_in_second_block(self):
        view = self.view(2)
        day.check_saved(self.path, view)
        self.wb[day.SHEET]["J18"] = "leftover"
        self.wb.save(self.path)
        with self.assertRaisesRegex(RuntimeError, "grid"):
            day.check_saved(self.path, view)

    def test_readonly_pilot_does_not_ignore_dated_ledger(self):
        self.wb["DAILY_CHANGE_LEDGER"]["A2"] = "active"
        self.wb.save(self.path)
        with self.assertRaisesRegex(RuntimeError, "dated"):
            self.view(0)

    def test_resumption_order_and_refresh_target(self):
        events = []
        for i, (action, _) in enumerate(release.STEPS):
            index = day.resolve(action, events)
            self.assertEqual(index, (0, 1, 1, 2, 0)[i])
            events.append((day.DATES[index].isoformat(), action, "R04_" + str(i), "0" if index == 2 else "2"))
            self.assertEqual(release.progress(day.validate_history(events)), i+1)
        self.assertEqual(release.progress(events[:2]+events[3:]), 2)
        with self.assertRaises(RuntimeError):
            day.validate_history(events + events)
        with self.assertRaises(RuntimeError):
            day.validate_history(events[2:])
        with self.assertRaises(RuntimeError):
            day.validate_history([(events[1][0], "TODAY", "R04_a", "4")])

    def test_one_worker_per_click_and_no_owner_save_or_daily_apply(self):
        source = controls.source("C:\\Python\\python.exe")
        self.assertEqual(source.count('CreateObject("WScript.Shell").Run'), 1)
        self.assertEqual(source.count("ThisWorkbook.SaveCopyAs"), 2)
        self.assertNotIn("ThisWorkbook.Save", source.replace("ThisWorkbook.SaveCopyAs",""))
        self.assertNotIn("ApplyDailyInput", source)
        for macro in controls.MACROS:
            self.assertIn("Public Sub " + macro + "()", source)
        self.assertNotIn(controls.MACROS[0], day.r1.MASTER_ALLOWED)
        self.assertNotIn(controls.MACROS[1], day.r1.THERAPIST_ALLOWED)
        with self.assertRaises(RuntimeError):
            controls.source('unsafe"')

    def test_duplicate_successor_requires_explicit_choice(self):
        for i in range(2):
            stem = day.r1.PREFIX + str(i)*12
            (self.root / (stem+".json")).write_text(json.dumps(
                dict(release=4, scope=day.PT_SCOPE, parent="R03",parent_sha256="hash")), encoding="utf-8")
            if i == 0:
                self.assertEqual(release.successor(self.root, "R03", "hash"), stem+".xlsm")
        with self.assertRaisesRegex(RuntimeError, "Several"):
            release.successor(self.root, "R03", "hash")

    def test_full_snapshot_chain_and_tamper(self):
        data = day.facts(self.path)
        self.wb[day.SHEET]["C1"] = "Φοιτ.1"
        for i, (action, _) in enumerate(release.STEPS):
            folder = self.root / f"R04_{i}"
            folder.mkdir()
            path = folder / "before.xlsm"
            self.wb.save(path)
            view = day.project(path, data, day.resolve(action, day.history(path)), pt_team=True)
            (folder/"request.txt").write_text(action, encoding="utf-8-sig")
            (folder/"plan.txt").write_text(view.wire(), encoding="utf-8-sig")
            self.wb[day.LOG].append([view.date, action, folder.name, str(view.count)])
            for cell in view.cells:
                self.wb[day.SHEET][cell.cell].value = cell.value
            self.wb.save(folder / "staged.xlsm")
        self.wb.save(self.path)
        events = day.history(self.path)
        with patch.object(day.r1, "validate_package"):
            self.assertEqual(len(release.verify_events(self.root, events, data, day.r2._Evidence(self.root))), 5)
            (self.root/"R04_2"/"request.txt").write_text("TODAY", encoding="utf-8")
            with self.assertRaisesRegex(RuntimeError, "Saved action"):
                release.verify_events(self.root, events, data, day.r2._Evidence(self.root))

    def pt(self, index, state=None):
        data = list(day.facts(self.path, pt_team=True))
        if state is not None:
            data[2] = state
        return day.project(self.path, tuple(data), index, pt_team=True)

    def test_pt_display_filters_ot_after_all_specialty_checks(self):
        for i in range(5):
            view = self.pt(i)
            self.assertEqual(view.totals, (2, 2, 0, 0, 0))
            parts = view.wire().split("\t")
            self.assertEqual(len(parts), 172)
            self.assertEqual(parts[135:137], ["FICTIONAL PT", "Φοιτ.1"])
            self.assertNotIn("FICTIONAL OT", parts)
            self.assertNotIn("Εργο", parts[3])
            self.assertEqual(parts[153:171], ["0"]*18)
            actual = {c.cell:c.value for c in view.cells if c.value}
            self.assertEqual(actual, {"B2":"FICTIONAL PATIENT A","B5":"DEMO PILOT 01 UPDATED"} if i < 2 else {})
        self.assertEqual(self.wb["MASTER_SCHEDULE"]["H5"].value, "10:00\nΔε-Τρ\nFICTIONAL OT")

    def test_only_ot_on_tuesday_is_blank_for_pt_but_cannot_be_double_booked(self):
        for row in (2, 3):
            self.wb["PATIENT_PLANNER"][f"D{row}"] = "Δε-Τε-Πα"
            cell = self.wb["MASTER_SCHEDULE"][f"D{row+2}"]
            cell.value = cell.value.replace("Δε-Τρ","Δε-Τε-Πα")
        self.wb.save(self.path)
        self.assertEqual(self.pt(1).count, 0)
        self.assertEqual(self.pt(1).totals, (2, 0, 2, 0, 2))
        self.change("10:00", "Τρ-Πε")
        with self.assertRaises(RecurringTherapyChangeError):
            self.pt(1)

    def test_hidden_specialties_still_block_pt_and_stale_master(self):
        self.wb["MASTER_SCHEDULE"]["H5"] = "11:30\nΔε-Τρ\nFICTIONAL OT"
        self.wb.save(self.path)
        with self.assertRaisesRegex(RuntimeError, "MASTER"):
            self.pt(0)
        people, entries, state, *_ = self.base_facts()
        item = entries[0]
        for kind in ("Λογο", "ΕΦΑ", "Ψυχ", "Ανακλινόμενο", "Πισίνα"):
            extra = replace(item, base_entry_id="assignment:example123", treatment=kind, therapist_id=None)
            with self.assertRaises(RecurringTherapyChangeError):
                day.week((*entries, extra), people, team=state)

    def base_facts(self):
        self.wb["MASTER_SCHEDULE"]["H5"] = "10:00\nΔε-Τρ\nFICTIONAL OT"
        self.wb.save(self.path)
        return day.facts(self.path)

    def test_date_bound_student_labels_and_no_invented_supervision_assignments(self):
        student = Student("2", "DEMO STUDENT 02", day.DATES[1], day.DATES[2], "FICTIONAL PT")
        team = day.staff.Staff(students=(student,))
        for i in (0,1,2,3):
            view = self.pt(i, team)
            self.assertEqual(view.headers[1], student.display_name if i in (1,2) else "Φοιτ.1")
            self.assertEqual(view.wire().split("\t")[154], "1" if i in (1,2) else "0")
            self.assertTrue(all(c.value is None for c in view.cells if c.cell.startswith("C")))
        self.assertEqual(self.pt(1, team).count, 2)

    def test_multiple_pt_resources_and_student_capacity(self):
        state = day.staff.Staff(therapists=("FICTIONAL PT", "SECOND PT"))
        data = list(day.facts(self.path))
        data[2] = state
        data[1] = tuple(replace(e, therapist_id="SECOND PT") if e.patient_id=="P2" and e.treatment=="ΦΘ"
                        else e for e in data[1])
        view = day.project(self.path, tuple(data), 0, pt_team=True)
        self.assertEqual(view.headers[:3], ("FICTIONAL PT","SECOND PT","Φοιτ.1"))
        self.assertEqual({c.cell for c in view.cells if c.value}, {"B2","C5"})
        with self.assertRaisesRegex(RuntimeError, "18"):
            day.team_headers(replace(state, therapists=tuple(f"PT{i}" for i in range(19))), day.DATES[0])
        with self.assertRaisesRegex(RuntimeError, "ambiguous"):
            day.team_headers(replace(state, therapists=("FICTIONAL PT","FICTIONAL OT")), day.DATES[0])

    def test_legacy_trace_is_readonly_and_does_not_count_as_pt_acceptance(self):
        prior = day.r1.PREFIX + "999e655e2dae.xlsm"
        parent = day.r1.PREFIX + "c283cf6a9898.xlsm"
        data = day.facts(self.path)
        for i, action in enumerate(("TODAY","WED","TODAY","REFRESH")):
            view = self.view(2 if action == "WED" else 0)
            self.wb[day.LOG].append([view.date, action, f"R04_case{i}", str(view.count)])
        for c in view.cells:
            self.wb[day.SHEET][c.cell].value = c.value
        path = self.root / prior
        self.wb.save(path)
        old = path.read_bytes()
        path.with_suffix(".json").write_text(json.dumps(dict(week=day.DATES[0].isoformat(), release=4,
            workbook=prior, fictional_only=True, parent=parent, parent_sha256=day.r1.digest(b"parent"),
            production_acceptance=False)), encoding="utf-8")
        trace = StringIO()
        with patch.object(day.r1,"validate_package"), redirect_stdout(trace):
            release.inspect_prior(self.root, prior, parent, b"parent", data, day.r2._Evidence(self.root))
        self.assertIn("PRIOR_R04_RECORDED_VIEWS=4",trace.getvalue())
        self.assertIn("PRIOR_R04_MATCHED_STEPS=1",trace.getvalue())
        self.assertIn("PRIOR_R04_NEXT_EXPECTED=TOMORROW",trace.getvalue())
        self.assertEqual(old,path.read_bytes())
        self.assertIsNone(release.successor(self.root, parent, day.r1.digest(b"parent")))
        with self.assertRaises(RuntimeError):
            release.progress(day.history(path))

    def test_check_button_runs_actual_same_actions(self):
        code = controls.source("python")
        self.assertIn('Array("TOMORROW", "REFRESH", "WED", "TODAY")', code)
        self.assertIn("RenderPilotDay CStr(item)", code)
        self.assertIn("If Not dayOK Then Exit Sub", code)
        self.assertIn(" --pt-team",code)
        self.assertIn("UBound(parts) <> 171",code)
        self.assertIn("slot.Font.Color = RGB(129, 255, 160)",code)
        self.assertIn(controls.CHECK, controls.ALLOWED[1])
        self.assertNotIn(controls.CHECK, day.r1.THERAPIST_ALLOWED)
