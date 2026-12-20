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
                              (1,"A01",release.r1.TEST_EDITED,None,"παρών","Εσωτερικός"))
        days = guard.DAYS[0]
        self.planner = Sheet(("PatientID","Θάλαμος","Ασθενής","ΦΘ_Ώρα","ΦΘ_Ημέρες","ΦΘ_Θεραπευτής",
                              "Εργο_Ώρα","Εργο_Ημέρες","Εργο_Θεραπευτής"),
                             ("DEMO-P1","A01","Alice","08:30",days,"FICTIONAL PT","09:15",days,"FICTIONAL OT"),
                             (1,"A01",release.r1.TEST_EDITED,None,None,None,None,None,None))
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
        for mod in (guard, release, reader, stable_recurring_ids, student_registry,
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

    def test_recovery_identifies_missing_exact_and_changed_first_slot(self):
        pid = "1"
        path = "fixture"
        baseline = release.schedule(path)
        settings = reader.read_settings(path)
        self.assertEqual(release.first_action(baseline, baseline, pid, settings), "ADD_PT")
        release.inspect_initial_cells(path, pid, baseline)
        self.planner.rows[2][3:6] = ["10:00", guard.DAYS[0], "FICTIONAL PT"]
        self.ids.rows.append(["assignment:created01",pid,"ΦΘ"])
        entries = release.schedule(path)
        release.inspect_initial_cells(path, pid, entries)
        self.assertEqual(release.first_action(entries, baseline, pid, settings), "CONTINUE")
        for changed in (replace(entries[-1], start_time=time(10,45)),
                        replace(entries[-1], day_pattern=guard.DAYS[1])):
            current = baseline + (changed,)
            self.assertEqual(release.first_action(current, baseline, pid, settings), "EDIT_PT")
            with self.assertRaises(RuntimeError):
                release.verify_entries(current, baseline, pid, 1)
        for bad in (baseline + (replace(entries[-1], treatment="Εργο"),),
                    entries + (entries[-1],), entries[1:],
                    baseline + (replace(entries[-1], therapist_id="Other"),)):
            with self.assertRaises(RuntimeError):
                release.first_action(bad, baseline, pid, settings)

    def test_recovery_rejects_partial_planner_or_orphan_id(self):
        initial = release.schedule("fixture")
        self.planner.rows[2][4] = guard.DAYS[0]
        with self.assertRaisesRegex(RuntimeError, "Planner cells"):
            release.inspect_initial_cells("fixture", "1", initial)
        self.planner.rows[2][4] = None
        self.ids.rows.append(["assignment:created01", "1", "ΦΘ"])
        with self.assertRaisesRegex(RuntimeError, "Orphan"):
            release.inspect_initial_cells("fixture", "1", initial)

    def test_diagnostics_name_each_difference(self):
        from contextlib import redirect_stdout
        from io import StringIO
        baseline = release.schedule("fixture")
        bad = replace(baseline[0], patient_id="1", day_pattern=guard.DAYS[2],
                      therapist_id="unexpected-label")
        output = StringIO()
        with redirect_stdout(output):
            release.describe_entries(baseline, "1", 1)
            release.describe_entries(baseline + (bad,), "1", 1)
        self.assertIn("R02_MISSING=PT", output.getvalue())
        for field in ("CLOCK", "DAYS", "PROVIDER"):
            self.assertIn("R02_MISMATCH=PT." + field, output.getvalue())
        self.assertNotIn("unexpected-label", output.getvalue())

    def test_bridge_records_only_result_of_new_attempt(self):
        from tempfile import TemporaryDirectory
        from pathlib import Path
        with TemporaryDirectory() as temp, patch.object(guard, "ROOT", Path(temp)), \
                patch.object(guard, "validate_package"), patch.object(guard, "_read_journal", return_value=()):
            root = Path(temp) / "Excel" / "previews"
            for i, effect in enumerate((guard.Conflict("x"), RuntimeError("private"), "assignment:created01")):
                folder = root / ("R02_test" + str(i))
                folder.mkdir(parents=True)
                snap = folder / "before.xlsm"
                snap.write_bytes(b"fixture")
                args = [str(snap), "3", "0", "0", "2", "0"]
                with patch.object(guard, "admit") as admit:
                    if i == 2:
                        admit.return_value = effect
                        self.assertEqual(guard.main(args), 0)
                    else:
                        admit.side_effect = effect
                        if i == 0:
                            self.assertEqual(guard.main(args), 12)
                        else:
                            with self.assertRaises(RuntimeError):
                                guard.main(args)
                status = (folder / "check-status.txt").read_text()
                self.assertIn(("CONFLICT","ERROR=RuntimeError","ADMITTED")[i], status)
                self.assertNotIn("private", status)
                self.assertEqual((folder / "assignment.txt").exists(), i == 2)
                self.assertEqual(snap.read_bytes(), b"fixture")


class FinalReadbackTest(unittest.TestCase):
    """Simulate COM only. Keep real evidence tracking, binding and receipt decisions."""

    def setUp(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from rehab_core.models import Patient
        stack = ExitStack()
        self.addCleanup(stack.close)
        self.root = Path(stack.enter_context(TemporaryDirectory()))
        self.parent = release.PREFIX + "a"*12 + ".xlsm"
        self.path = self.root / (release.PREFIX + "b"*12 + ".xlsm")
        (self.root / self.parent).write_bytes(b"parent")
        self.path.write_bytes(b"final")
        release.write_json(self.path.with_suffix(".json"), dict(
            workbook=self.path.name, parent=self.parent, parent_sha256=release.r1.digest(b"parent"),
            release=2, fictional_only=True, production_acceptance=False))
        self.receipt = self.root / (self.path.stem + "-exercise-accepted.json")
        self.pt = "assignment:" + "1"*32
        self.ot = "assignment:" + "2"*32
        self.people = [Patient("DEMO-P1","Alice"), Patient("1",release.r1.TEST_EDITED,room="A01",
                       status="παρών",hospital_mrn=release.r1.TEST_MRN,responsible_doctor=release.r1.TEST_DOCTOR)]
        fixture = ProgrammeTest()
        fixture.setUp()
        stack.callback(fixture.doCleanups)
        old = release.schedule("fixture")
        first = replace(old[0], patient_id="1", start_time=time(10), base_entry_id=self.pt)
        moved = replace(first, start_time=time(10,45))
        ot = replace(old[1], patient_id="1", start_time=time(10), base_entry_id=self.ot)
        self.states = {b"parent":old, b"initial":old, b"first":old+(first,),
                       b"moved":old+(moved,), b"final":old+(moved,ot)}
        self.opened = []

        def native(path, *, read_only, action):
            self.assertTrue(read_only)
            self.opened.append(path.read_bytes())
            if path.name == self.parent:
                return "parent_menu"
            action(SimpleNamespace(VBProject=None))

        for name, value in {
            "select_parent":lambda *_: (release._Evidence(self.root), b"parent"),
            "menu_source":str, "schedule":lambda p:self.states[p.read_bytes()],
            "read_settings":lambda _:SimpleNamespace(rooms=release.ROOMS, day_patterns=release.DAYS),
            "_read_journal":lambda _:(),
        }.items():
            stack.enter_context(patch.object(release, name, value))
        for name in ("assert_application_contract","inspect_form","inspect_initial_cells","install"):
            stack.enter_context(patch.object(release, name))
        self.master = stack.enter_context(patch.object(release, "verify_master"))
        for name in ("native_mrn","native_projection","assert_patient_code","code_text","validate_package"):
            stack.enter_context(patch.object(release.r1, name))
        stack.enter_context(patch.object(release.r1, "form_equivalent", return_value=True))
        stack.enter_context(patch.object(release.r1, "open_native", native))
        stack.enter_context(patch.object(release.r1, "patients", return_value=self.people))
        stack.enter_context(patch.object(release.r1, "launch_and_wait", side_effect=AssertionError("Editor opened")))

    def witness(self, name, data, key, status=None):
        folder = self.root / ("R02_" + name)
        folder.mkdir()
        (folder / "assignment.txt").write_bytes(key.encode("ascii"))
        (folder / "before.xlsm").write_bytes(data)
        if status:
            (folder / "check-status.txt").write_bytes(status)

    def check(self, **options):
        before = {p:p.read_bytes() for p in self.root.rglob("*") if p.is_file()}
        try:
            release.run(self.root, self.parent, self.path.name, **(options or {"verify_final": True}))
        finally:
            self.assertEqual(before, {p:p.read_bytes() for p in before})
            release.install.assert_not_called()
            release.r1.launch_and_wait.assert_not_called()

    def test_exact_history_in_any_folder_order(self):
        import json
        self.witness("z", b"first", self.pt)
        self.witness("a", b"moved", self.ot, b"ADMITTED")
        self.witness("b", b"initial", self.pt)
        self.witness("c", b"irrelevant", "assignment:other123")
        self.check()
        receipt = json.loads(self.receipt.read_text())
        self.assertTrue(receipt["stable_id"] and receipt["pt_move"])
        self.assertEqual([x["phase"] for x in receipt["history"]], [1,3])
        self.assertEqual(self.opened,[b"parent",b"final",b"first",b"moved"])
        self.assertEqual(self.master.call_count, 3)
        self.assertFalse(list(self.root.glob("*-PT-accepted.json")))

    def test_auto_resume_two_rows_without_history_and_repeat(self):
        import json
        self.check(recover_first=True)
        self.check()
        reports = list(self.root.glob("*-final-state-*.json"))
        self.assertEqual(len(reports), 1)
        result = json.loads(reports[0].read_text())
        self.assertTrue(result["final_native_readback"])
        self.assertNotIn("pt_move", result)
        self.assertFalse(self.receipt.exists())
        self.assertEqual(self.opened,[b"parent",b"final"]*2)

    def test_ambiguous_or_rejected_snapshots_never_prove_move(self):
        self.witness("b", b"moved", self.ot)
        self.witness("a", b"first", self.pt, b"CONFLICT")
        self.check()
        self.assertFalse(self.receipt.exists())
        self.witness("d", b"first", self.pt)
        self.witness("e", b"first", self.pt)
        self.check()
        self.assertFalse(self.receipt.exists())

    def test_wrong_pt_id_is_not_history(self):
        old = self.states[b"first"]
        self.states[b"first"] = old[:-1] + (replace(old[-1], base_entry_id=self.ot),)
        self.witness("a", b"first", self.pt)
        self.witness("b", b"moved", self.ot)
        self.check()
        self.assertFalse(self.receipt.exists())

    def test_an_existing_pt_checkpoint_must_match(self):
        backup = self.path.stem + "-PT-01234567.xlsm"
        (self.root / backup).write_bytes(b"first")
        release.write_json(self.root / (self.path.stem + "-PT-accepted.json"),
                           dict(backup=backup, sha256=release.r1.digest(b"first"), assignment=self.ot))
        with self.assertRaisesRegex(RuntimeError, "binding"):
            self.check()
        self.assertFalse(self.receipt.exists())

    def test_incomplete_or_unexpected_programme_does_not_open_editor(self):
        for state in (b"initial", b"first", b"moved"):
            self.path.write_bytes(state)
            with self.assertRaisesRegex(RuntimeError,"Unexpected saved"):
                self.check()
        self.assertFalse(self.receipt.exists())

    def test_master_mismatch_refuses_final(self):
        self.master.side_effect = RuntimeError("MASTER mismatch")
        with self.assertRaisesRegex(RuntimeError,"MASTER mismatch"):
            self.check()
        self.assertFalse(self.receipt.exists())
        self.assertFalse(list(self.root.glob("*-final-state-*.json")))

    def test_no_install_without_a_resume_file(self):
        with self.assertRaisesRegex(RuntimeError,"requires"):
            release.run(self.root, self.parent, verify_final=True)
        self.assertEqual(self.opened, [])

    def test_existing_checkpoint_is_reopened_independently(self):
        backup = self.path.stem + "-PT-01234567.xlsm"
        (self.root / backup).write_bytes(b"first")
        release.write_json(self.root / (self.path.stem + "-PT-accepted.json"),
                           dict(backup=backup, sha256=release.r1.digest(b"first"), assignment=self.pt))
        self.check()
        self.assertEqual(self.opened,[b"parent",b"final",b"first"])
        self.assertTrue(self.receipt.exists())

    def test_wrong_days_in_final_even_with_two_entries(self):
        entries = self.states[b"final"]
        self.states[b"final"] = entries[:-1] + (replace(entries[-1], day_pattern=release.DAYS[1]),)
        with self.assertRaisesRegex(RuntimeError, "Unexpected saved"):
            self.check(recover_first=True)
        self.assertFalse(self.receipt.exists())


class MasterReadbackTest(unittest.TestCase):
    def test_both_specialties_and_provider_in_native_cells(self):
        row = {3: release.r1.TEST_EDITED, 4:"10:45\nΔε-Τρ\nFICTIONAL PT", 8:"10:00\nΔε-Τρ\nFICTIONAL OT"}
        sheet = SimpleNamespace(Rows=SimpleNamespace(Count=100))
        sheet.Cells = lambda r, c: SimpleNamespace(Value2=row.get(c), End=lambda _:SimpleNamespace(Row=1))
        book = SimpleNamespace(Worksheets=lambda _:sheet)
        entries = [SimpleNamespace(patient_id="1", treatment=k, start_time=t, day_pattern=release.DAYS[0],
                                   therapist_id=p) for k,(t,p) in release.target_schedule(2).items()]
        release.verify_master(book, entries, "1")
        for value in ("", "10:00\nΔε-Τρ\nFICTIONAL PT", "10:45\nΔε-Τρ\nFICTIONAL OT"):
            row[8] = value
            with self.assertRaisesRegex(RuntimeError, "MASTER time"):
                release.verify_master(book, entries, "1")
