"""Use cached cell doubles with the actual R02 readers, scheduling and conflicts."""
from contextlib import ExitStack
from dataclasses import replace
from datetime import time
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from tools import pilot_program_check as guard
from tools import pilot_program_form as form
from tools import start_fictional_program_pilot as release
from rehab_excel import (outpatient_schedule_source, patient_registry_source, reader,
                         stable_recurring_ids, student_registry)
from rehab_excel.weekly_slots_source import HEADERS


class Sheet:
    def __init__(self, *rows):
        self.rows = [list(r) for r in rows]
        self.max_column = max(map(len, self.rows))

    def cell(self, r, c):
        return SimpleNamespace(value=self.rows[r-1][c-1])

    def __getitem__(self, r):
        return [SimpleNamespace(value=v) for v in self.rows[r-1]]

    def iter_rows(self, min_row=1, max_row=None, min_col=1, max_col=None, values_only=False):
        for row in self.rows[min_row-1:max_row]:
            yield tuple(row[min_col-1:max_col])


class Book(dict):
    @property
    def sheetnames(self):
        return list(self)

    def close(self):
        pass


class ProgrammeTest(unittest.TestCase):
    def setUp(self):
        self.patients = Sheet(("PatientID","Θάλαμος","Ασθενής","Μολυσματικός","Κατάσταση","PatientType"),
                              ("DEMO-P1","A01","Alice","Ο","παρών","Εσωτερικός"),
                              (1,"A01","Bob",None,"παρών","Εσωτερικός"))
        days = guard.DAYS[0]
        self.planner = Sheet(("PatientID","Θάλαμος","Ασθενής","ΦΘ_Ώρα","ΦΘ_Ημέρες","ΦΘ_Θεραπευτής",
                              "Εργο_Ώρα","Εργο_Ημέρες","Εργο_Θεραπευτής"),
                             ("DEMO-P1","A01","Alice","08:30",days,"FICTIONAL PT","09:15",days,"FICTIONAL OT"),
                             (1,"A01","Bob",None,None,None,None,None,None))
        self.ids = Sheet(stable_recurring_ids.REGISTRY_HEADERS,
                         ("assignment:original01","DEMO-P1","ΦΘ"),
                         ("assignment:original02","DEMO-P1","Εργο"))
        settings = Sheet([None]*10,
                         ("FICTIONAL PT","08:30",None,days,"ΦΘ","παρών",None,"A01",None,"FICTIONAL OT"),
                         (None,"09:15",None,guard.DAYS[1],"Εργο",None,None,"A02",None,None),
                         (None,"10:00",None,guard.DAYS[2],None,None,None,"A03",None,None),
                         (None,"10:45",None,guard.DAYS[3],None,None,None,"B01",None,None))
        self.book = Book(PATIENTS=self.patients, PATIENT_PLANNER=self.planner, SETTINGS=settings,
                         RECURRING_ASSIGNMENT_IDS=self.ids, PROGRAM_WEEKLY_SLOTS=Sheet(HEADERS),
                         OUTPATIENT_SCHEDULE=Sheet(outpatient_schedule_source.OUTPATIENT_REQUIRED_HEADERS),
                         DAILY_CHANGE_LEDGER=Sheet(["ChangeID"]))
        stack = ExitStack()
        self.addCleanup(stack.close)
        for mod in (guard, reader, stable_recurring_ids, student_registry,
                    outpatient_schedule_source, patient_registry_source):
            stack.enter_context(patch.object(mod, "load_workbook", return_value=self.book))

    def test_existing_pt_and_ot_occupied(self):
        for kind in (0, 1):
            with self.assertRaises(guard.Conflict):
                guard.admit("fixture", 3, kind, 0, kind, 0)

    def test_place_move_and_preserve_ids(self):
        orig = release.schedule("fixture")
        key = guard.admit("fixture", 3, 0, 0, 2, 0)
        self.planner.rows[2][3:6] = ["10:00",guard.DAYS[0],"FICTIONAL PT"]
        self.ids.rows.append([key,"1","ΦΘ"])
        self.assertEqual(release.verify_entries(release.schedule("fixture"), orig, "1", 1), key)
        with self.assertRaises(guard.Conflict):
            guard.admit("fixture", 3, 1, 0, 2, 0)
        self.assertEqual(guard.admit("fixture", 3, 0, 0, 3, 0), key)
        self.planner.rows[2][3] = "10:45"
        ot = guard.admit("fixture", 3, 1, 0, 2, 0)
        self.planner.rows[2][6:9] = ["10:00",guard.DAYS[0],"FICTIONAL OT"]
        self.ids.rows.append([ot,"1","Εργο"])
        final = release.schedule("fixture")
        self.assertEqual(release.verify_entries(final, orig, "1", 2, key), key)
        with self.assertRaises(RuntimeError):
            release.verify_entries(final, orig, "1", 2, ot)
        with self.assertRaises(RuntimeError):
            release.verify_entries((replace(orig[0], start_time=time(10)),) + final[1:], orig, "1", 2, key)

    def test_reject_cross_specialty_patient_overlap(self):
        with self.assertRaises(guard.Conflict):
            guard.admit("fixture", 2, 0, 0, 1, 0)
        with self.assertRaises(guard.Conflict):
            guard.admit("fixture", 2, 1, 0, 0, 0)

    def test_ambiguous_or_unowned_sources_fail_closed(self):
        for sheet in ("PROGRAM_WEEKLY_SLOTS", "DAILY_CHANGE_LEDGER"):
            self.book[sheet].rows.append(["unresolved"])
            with self.assertRaises(RuntimeError):
                guard.admit("fixture", 3, 0, 0, 2, 0)
            self.book[sheet].rows.pop()
        self.planner.rows[2][2] = "Other"
        with self.assertRaises(RuntimeError):
            guard.admit("fixture", 3, 0, 0, 2, 0)

    def test_single_writer_source(self):
        source = form.form_source(r"C:\Test Space\python.exe")
        self.assertEqual(source.count("    ThisWorkbook.Save\n"), 1)
        self.assertLess(source.index("assignment = ValidatedKey()"), source.index("writesStarted = True"))
        self.assertLess(source.index("RefreshMasterPatientProgram mPatientId"), source.index("    ThisWorkbook.Save\n"))
        self.assertNotIn("PersistGroupedPatientProgram", source)
        self.assertNotIn("cmd /", source)
        self.assertNotIn("@PYTHON@", source)
        self.assertIn("RestoreSnapshots ws, oldValues, oldFormats", source)
        with self.assertRaises(ValueError):
            form.form_source('bad"path')

    def test_menu_retains_prior_handlers(self):
        old = "Option Explicit\r\nPrivate Sub UserForm_Initialize()\r\nEnd Sub\r\nPrivate Sub cmdPatient_Click()\r\n    frmNewPatient.Show\r\nEnd Sub"
        new = form.menu_source(old)
        self.assertIn("frmNewPatient.Show", new)
        self.assertEqual(new.count("frmPilotProgramme.Show vbModal"), 1)
        with self.assertRaises(ValueError):
            form.menu_source(new)
