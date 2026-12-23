"""Fictional R03 staff commands, persistence and history. No COM or macro execution."""
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook
from rehab_excel.daily_input_journal import JOURNAL_HEADERS, JOURNAL_SHEET
from rehab_excel.stable_recurring_ids import REGISTRY_HEADERS, REGISTRY_SHEET
from rehab_excel.student_registry import STUDENT_REGISTRY_HEADERS
from rehab_excel.weekly_slots_source import HEADERS as WEEKLY_HEADERS
from tools import pilot_staff_check as staff
from tools import pilot_staff_forms as forms
from tools import start_fictional_staff_pilot as release

ADD, STUDENT, END, RETIRE = staff.EXERCISE


class StaffRulesTest(unittest.TestCase):
    def setUp(self):
        self.initial = staff.Staff()
        self.team, _ = staff.change(self.initial, ADD)
        self.supervised, _ = staff.change(self.team, STUDENT)

    def test_retirement_blocked_for_programme_active_and_future_supervision(self):
        with self.assertRaisesRegex(RuntimeError, "πρόγραμμα"):
            staff.change(self.team, RETIRE, ("demo pt 02",))
        future, _ = staff.change(self.team, STUDENT.replace("02/11/2026","02/01/2027"))
        for state in (self.supervised, future):
            with self.assertRaisesRegex(RuntimeError, "εποπτεία"):
                staff.change(state, RETIRE)

    def test_early_end_inclusive_retains_supervisor_flags_and_never_recycles_id(self):
        ended, _ = staff.change(self.supervised, END)
        archived, _ = staff.change(ended, RETIRE)
        s = archived.students[0]
        self.assertTrue(s.is_active(date(2026,11,22)))
        self.assertFalse(s.is_active(date(2026,11,23)))
        self.assertEqual(s.supervisor_therapist_id, staff.PT)
        self.assertTrue(s.replacement_capable)
        self.assertFalse(s.robotic_capable)
        self.assertEqual(archived.therapists, self.initial.therapists)
        self.assertEqual(archived.retired, (staff.PT,))
        new, _ = staff.change(archived, "ADD_STUDENT|ΔΟΚΙΜΗ|01/12/2026|31/12/2026||0|1")
        self.assertEqual(new.students[1].student_id, "2")
        self.assertTrue(new.students[1].robotic_capable)
        self.assertFalse(new.students[1].replacement_capable)
        for action in (END, ADD, RETIRE, STUDENT):
            with self.assertRaises(RuntimeError):
                staff.change(archived, action)

    def test_no_unrecognized_unsafe_or_duplicate_entry(self):
        for command in ("ADD_PT|", "ADD_PT|=NOW()", "ADD_PT|+1", "ADD_PT|A|B", "ADD_PT|a\tb",
                        "ADD_PT|demo pt 02", "ADD_PT|fictional ot", "INVALID", "RETIRE_PT|unknown",
                        STUDENT.replace(staff.PT, "unknown"), STUDENT.replace("02/11", "31/11"),
                        STUDENT.replace("2027","2025"), STUDENT.replace("|1|0","|3|0")):
            with self.subTest(command=command), self.assertRaises(RuntimeError):
                staff.change(self.team, command)

    def test_student_in_use_or_not_started_cannot_be_ended(self):
        for label in ("1", "Φοιτ.1", staff.TRAINEE):
            with self.assertRaises(RuntimeError):
                staff.change(self.supervised, END, (label,))
        future,_ = staff.change(self.team,STUDENT.replace("02/11/2026","23/11/2026"))
        with self.assertRaises(RuntimeError):
            staff.change(future, END)

    def test_exact_exercise_prefix_only(self):
        history = tuple((x,"R03_"+str(i)) for i,x in enumerate(staff.EXERCISE))
        for i in range(5):
            self.assertEqual(release.verify_exercise(history[:i]), i)
        for bad in (history[::-1], history[1:], history+history):
            with self.assertRaises(RuntimeError):
                release.verify_exercise(bad)

    def test_pt_retirement_keeps_other_active_names_in_order(self):
        team, _ = staff.change(self.team,"ADD_PT|ΑΛΛΟΣ")
        result, row = staff.change(team,RETIRE)
        self.assertEqual(row,3)
        self.assertEqual(result.therapists, ("FICTIONAL PT","ΑΛΛΟΣ"))

    def test_r03_handlers_are_bound_without_legacy_commit_or_reopen(self):
        for student in (False,True):
            source = forms.form_source(student)
            self.assertEqual(source.count("Private Sub "), source.count("End Sub"))
            self.assertIn("PilotStaffSave(request)",source)
            self.assertIn("cmdLeave_Click()",source)
            self.assertNotIn("StartAuthoritativeCommit",source)
            self.assertNotIn("ThisWorkbook.Close",source)
            self.assertNotIn("CDate(",source)
        worker = forms.worker_source("C:\\Python314\\python.exe")
        self.assertNotIn("@PYTHON@",worker)
        self.assertEqual(worker.count("    ThisWorkbook.Save\n"),1)
        self.assertLess(worker.index("SaveCopyAs"), worker.index("writes = True"))
        self.assertLess(worker.index('WScript.Shell'), worker.index("writes = True"))
        self.assertIn("target.Value2 = oldValues",worker)
        self.assertNotIn(".Delete",worker)
        with self.assertRaises(ValueError):
            forms.worker_source('bad"path')

    def test_menu_retains_programme_and_other_restrictions(self):
        source = "Private Sub UserForm_Initialize()\nEnd Sub"
        names = release.r1.MENU_ALLOWED | {"cmdTherapist","cmdStudent","cmdOther"}
        old = release.r2.menu_source(release.r1.restrict_menu(source,names))
        upgraded = forms.menu_source(old)
        self.assertIn('Me.Controls("cmdOther").Visible = False',upgraded)
        self.assertIn('Me.Controls("cmdStudent").Enabled = False',upgraded)
        self.assertIn('Me.Controls("cmdTherapist").Visible = False',upgraded)
        self.assertIn("frmPilotProgramme.Show vbModal",upgraded)
        with self.assertRaises(ValueError):
            forms.menu_source(upgraded)

    def test_staff_buttons_do_not_depend_on_legacy_spelling_or_controls(self):
        source = "Private Sub UserForm_Initialize()\nEnd Sub"
        for extra in (set(), {"cmdTherapist","cmdStudent"}, {"cmdStaffOther"}):
            old = release.r2.menu_source(release.r1.restrict_menu(source,release.r1.MENU_ALLOWED | extra))
            old = old.replace("Me.Controls", "Me.controls").replace("Enabled = False", "enabled=False")
            old = old.replace("cmdClose.Top = 215","cmdclose.top=215")
            new = forms.menu_source(old.replace("\n","\r\n"))
            start = old.index("End Sub")
            self.assertTrue(new.startswith(old[:start]))
            self.assertIn(old[start:], new)
            for name, caption, form, top in forms.BUTTONS:
                body = release.r1.procedure(new, name + "_Click")
                self.assertIn(form + ".Show vbModal", body)
                self.assertIn("With " + name,new)
                self.assertIn(f".Top = {top}",new)
                self.assertIn(caption,new)

    def test_missing_ambiguous_or_unrelated_initializer_is_refused(self):
        source = "Private Sub UserForm_Initialize()\nEnd Sub"
        old = release.r2.menu_source(source)
        for bad in (source, old + "\n" + source, old.replace("End Sub","",1),
                    old.replace("With cmdPilotProgramme", "' With cmdPilotProgramme"),
                    old + "\nPrivate Sub CMDPILOTSTAFFPT_Click()\nEnd Sub"):
            with self.assertRaises(ValueError):
                forms.menu_source(bad)

    def test_designer_preserves_all_existing_controls_and_refuses_collisions(self):
        from types import SimpleNamespace
        class Controls(list):
            def Add(self, kind, name, visible):
                self.append(SimpleNamespace(Name=name,kind=kind,visible=visible))
                return self[-1]
        old = ["cmdPatient","cmdEditPatient","cmdPilotProgramme","cmdClose","cmdHidden"]
        controls = Controls(SimpleNamespace(Name=n) for n in old)
        menu = SimpleNamespace(Designer=SimpleNamespace(Controls=controls))
        project = SimpleNamespace(VBComponents=lambda name:menu)
        with patch.object(release,"replace_code") as write:
            release.install_staff_buttons(project,"menu")
            write.assert_called_once_with(menu,"menu")
            forms.check_menu_controls(release.menu_controls(project), installed=True)
            self.assertEqual(list(release.menu_controls(project))[:len(old)],old)
            self.assertEqual([x.Caption for x in controls[-2:]],[b[1] for b in forms.BUTTONS])
            with self.assertRaises(ValueError):
                release.install_staff_buttons(project,"menu")
            self.assertEqual(len(controls),len(old)+2)
        for bad in (old[1:], old+["CMDPILOTSTAFFPT"],old+["cmdclose"]):
            with self.assertRaises(ValueError):
                forms.check_menu_controls(bad, installed=False)


class StaffStorageTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.path = self.root / "sample.xlsx"
        self.wb = wb = Workbook()
        self.addCleanup(wb.close)
        ws = wb.active
        ws.title = "SETTINGS"
        ws.append(["THERAPISTS_FTH"])
        ws["A2"], ws["J2"], ws["G2"], ws["G3"] = "FICTIONAL PT", "FICTIONAL OT", "ΝΑΙ", "ΟΧΙ"
        log = wb.create_sheet(staff.LOG)
        log.append(staff.HEADERS)
        log.sheet_state = "veryHidden"
        wb.create_sheet("STUDENTS").append(STUDENT_REGISTRY_HEADERS)
        wb["STUDENTS"].sheet_state = "veryHidden"
        wb.create_sheet("PROGRAM_WEEKLY_SLOTS").append(WEEKLY_HEADERS)
        for name in ("DAILY_CHANGE_LEDGER","OUTPATIENT_SCHEDULE"):
            wb.create_sheet(name).append(["Header"])
        patients = wb.create_sheet("PATIENTS")
        patients.append(["PatientID", "Θάλαμος", "Ασθενής", "Μολυσματικός", "Κατάσταση"])
        patients.append(["P1", "A01", "Fictional", "Ο", "παρών"])
        ws = wb.create_sheet("PATIENT_PLANNER")
        ws.append(["PatientID","Ασθενής","ΦΘ_Ώρα","ΦΘ_Ημέρες","ΦΘ_Θεραπευτής"])
        ws.append(["P1","Fictional","10:45","Δε-Τρ","FICTIONAL PT"])
        reg = wb.create_sheet(REGISTRY_SHEET)
        reg.append(REGISTRY_HEADERS)
        reg.append(["assignment:original01","P1","ΦΘ"])
        j = wb.create_sheet(JOURNAL_SHEET)
        j.append(JOURNAL_HEADERS)
        j.sheet_state = "veryHidden"
        j.protection.sheet = True
        wb.save(self.path)

    def commit_example(self, index, request):
        values = staff.plan(self.path,request).split("\t")
        row = int(values[1])
        self.assertEqual(int(values[2]),index+2)
        wb = self.wb
        if request == ADD:
            wb["SETTINGS"].cell(row,1,staff.PT)
        elif request == STUDENT:
            self.assertEqual(values[3:5],["1",staff.TRAINEE])
            self.assertEqual(values[7:],[staff.PT,"ΝΑΙ","ΟΧΙ"])
            for i,v in enumerate(values[3:],1):
                wb["STUDENTS"].cell(row,i,int(v) if i in (3,4) else v)
        elif request == END:
            wb["STUDENTS"].cell(row,4).value = int(values[3])
        else:
            wb["SETTINGS"].cell(row,1).value = None
        wb[staff.LOG].append([staff.ANCHOR.isoformat(),values[0],request,"R03_test"+str(index)])
        wb.save(self.path)

    def test_serialized_before_after_and_declared_history(self):
        for i,request in enumerate(staff.EXERCISE):
            self.commit_example(i,request)
            state, history, _ = staff.read_staff(self.path)
            self.assertEqual(release.verify_exercise(history), i+1)
        self.assertEqual(state.retired,(staff.PT,))
        self.assertEqual(state.students[0].placement_end,staff.LAST_DAY)
        self.assertEqual(state.students[0].supervisor_therapist_id,staff.PT)

    def test_worker_rechecks_every_staged_save_before_commit(self):
        with patch.object(staff,"ROOT",self.root), patch.object(staff.r2.r1,"validate_package"):
            for i, request in enumerate(staff.EXERCISE):
                folder = self.root / "Excel" / "previews" / ("R03_test"+str(i))
                folder.mkdir(parents=True)
                before = self.path.read_bytes()
                (folder/"before.xlsm").write_bytes(before)
                (folder/"request.txt").write_text(request,encoding="utf-8-sig")
                self.assertEqual(staff.main(folder),0)
                self.commit_example(i,request)
                (folder/"staged.xlsm").write_bytes(self.path.read_bytes())
                self.assertEqual(staff.main(folder,staged=True),0)
                self.assertEqual((folder/"before.xlsm").read_bytes(),before)

    def test_staged_unrelated_change_is_rejected(self):
        original = self.root / "before.xlsx"
        original.write_bytes(self.path.read_bytes())
        self.commit_example(0,ADD)
        with self.assertRaises(RuntimeError):
            staff.check_staged(original,self.path,ADD,"R03_another")
        for sheet, cell in (("PATIENTS","C2"), ("PATIENT_PLANNER","E2"), ("SETTINGS","D2")):
            target = self.wb[sheet][cell]
            old = target.value
            target.value = "UNEXPECTED"
            self.wb.save(self.path)
            with self.subTest(sheet=sheet), self.assertRaises(RuntimeError):
                staff.check_staged(original,self.path,ADD,"R03_test0")
            target.value = old

    def test_block_in_use_and_forged_roster(self):
        self.commit_example(0,ADD)
        with self.assertRaisesRegex(RuntimeError,"πρόγραμμα"):
            staff.plan(self.path,"RETIRE_PT|FICTIONAL PT")
        self.wb["SETTINGS"]["A3"]="OTHER"
        self.wb.save(self.path)
        with self.assertRaisesRegex(RuntimeError,"roster"):
            staff.plan(self.path,STUDENT)

    def test_deleted_student_capability_is_not_a_valid_default(self):
        self.commit_example(0,ADD)
        self.commit_example(1,STUDENT)
        self.wb["STUDENTS"]["F2"]=None
        self.wb.save(self.path)
        with self.assertRaises(RuntimeError):
            staff.read_staff(self.path)

    def test_worker_reads_bom_and_rejects_reuse(self):
        folder = self.root / "Excel" / "previews" / "R03_check.tmp"
        folder.mkdir(parents=True)
        snap = folder / "before.xlsm"
        raw = self.path.read_bytes()
        snap.write_bytes(raw)
        (folder / "request.txt").write_text(ADD, encoding="utf-8-sig")
        with patch.object(staff,"ROOT",self.root), patch.object(staff.r2.r1,"validate_package"):
            self.assertEqual(staff.main(folder),0)
            self.assertEqual((folder/"plan.txt").read_text(encoding="utf-8-sig"),"ADD_PT\t3\t2")
            with self.assertRaises(FileExistsError):
                staff.main(folder)
        self.assertEqual(snap.read_bytes(),raw)

    def test_nonempty_daily_state_stops_planning(self):
        self.wb["DAILY_CHANGE_LEDGER"].append(["change"])
        self.wb.save(self.path)
        with self.assertRaises(RuntimeError):
            staff.plan(self.path,ADD)

    def test_foreign_pilot_and_unaccepted_parent_refused(self):
        with self.assertRaises(RuntimeError):
            release.bind_parent(self.root,"../other.xlsm")
        name = release.r1.PREFIX + "a"*12 + ".xlsm"
        parent = release.r1.PREFIX + "b"*12 + ".xlsm"
        base = dict(release=2,workbook=name,fictional_only=True,parent=parent,
                    parent_sha256=release.r1.digest(b"source"),production_acceptance=False)
        path = self.root / name
        path.write_bytes(b"workbook")
        release.r2.write_json(path.with_suffix(".json"),base)
        release.r2.write_json(self.root / (path.stem + "-exercise-accepted.json"),
                              dict(**base,sha256=release.r1.digest(b"workbook"),pt_create=True,
                                   pt_move=False,stable_id=True,ot_create=True))
        with patch.object(release.r2,"select_parent",return_value=(release.r2._Evidence(self.root),b"source")):
            with self.assertRaisesRegex(RuntimeError,"acceptance"):
                release.bind_parent(self.root,name)

    def test_repeat_command_reuses_only_one_bound_copy(self):
        prefix = release.r1.PREFIX
        base = dict(release=3, parent="R02.xlsm", parent_sha256="hash")
        for i in range(2):
            path = self.root / (prefix + str(i)*12 + ".json")
            release.r2.write_json(path,base)
            if not i:
                self.assertEqual(release.existing_successor(self.root,"R02.xlsm","hash"),
                                 path.with_suffix(".xlsm").name)
        with self.assertRaises(RuntimeError):
            release.existing_successor(self.root,"R02.xlsm","hash")
        self.assertIsNone(release.existing_successor(self.root,"R02.xlsm","other"))
