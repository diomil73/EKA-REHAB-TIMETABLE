from dataclasses import replace
import unittest
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory

from rehab_core.models import Patient
from tools import start_fictional_functional_pilot as pilot


class FunctionalPilotReleaseTest(unittest.TestCase):
    def test_menu_preserves_allowed_and_disables_unreleased(self):
        old = 'Option Explicit\n\nPrivate Sub UserForm_Initialize()\n    Me.Caption = "Original"\nEnd Sub\n\nPrivate Sub cmdPatient_Click()\n    frmNewPatient.Show\nEnd Sub\n'
        new = pilot.restrict_menu(old, ("cmdPatient", "cmdEditPatient", "cmdClose", "cmdStudent"))
        self.assertIn('Me.Controls("cmdStudent").Enabled = False', new)
        self.assertIn('Me.Controls("cmdStudent").Visible = False', new)
        self.assertNotIn('Me.Controls("cmdPatient").Enabled', new)
        self.assertIn('End Sub\n\nPrivate Sub cmdPatient_Click()', new)
        with self.assertRaises(RuntimeError):
            pilot.restrict_menu(old, ("cmdPatient", "cmdClose"))
        self.assertTrue(pilot.allowed_action("'pilot.xlsm'!GoToMaster", pilot.THERAPIST_ALLOWED))
        self.assertFalse(pilot.allowed_action("ApplyDailyInputPreview", pilot.MASTER_ALLOWED))

    def test_visible_action_cannot_target_original_workbook(self):
        name = pilot.PREFIX + "000000000001.xlsm"
        allowed = pilot.MASTER_ALLOWED
        bound = pilot.bind_pilot_action("'old.xlsm'!ToolbarRegistryManagement", allowed, name)
        self.assertEqual(bound, "'" + name + "'!ToolbarRegistryManagement")
        self.assertTrue(pilot.verify_pilot_action(bound, allowed, name))
        self.assertFalse(pilot.verify_pilot_action("'old.xlsm'!ToolbarRegistryManagement", allowed, name))
        self.assertIsNone(pilot.bind_pilot_action("ApplyDailyInputPreview", allowed, name))

    def test_approved_full_registration_form_is_explicitly_bound(self):
        from rehab_excel.patient_registration_form_vba import PATIENT_FORM_CODE
        from rehab_excel.patient_registration_vertical_slice import _vertical_form_code
        code = pilot.approved_new_patient_form()
        self.assertTrue(pilot.form_equivalent(
            pilot.procedure(code, "cmdSave_Click"), _vertical_form_code()))
        self.assertTrue(pilot.form_equivalent("\n".join(line.strip() for line in code.splitlines()), code))
        self.assertNotEqual(code, PATIENT_FORM_CODE)
        self.assertFalse(pilot.form_equivalent(code, code.replace("RegisterPatientInWorkbook", "OtherWorker")))
        self.assertFalse(pilot.form_equivalent(code, code.replace("Patient ID: ", "Patient ID:")))
        self.assertFalse(pilot.form_equivalent(code, code.replace("ValidateForm()", "True")))

    def test_resume_only_identical_uninstalled_files(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            baseline = b"fictional source bytes"
            first = root / (pilot.PREFIX + "000000000001.xlsm")
            second = root / (pilot.PREFIX + "000000000002.xlsm")
            for path in (first, second):
                path.write_bytes(baseline)
            changed = root / (pilot.PREFIX + "000000000003.xlsm")
            changed.write_bytes(b"operator data")
            self.assertEqual(pilot.select_uninstalled_pilot(root, baseline), first)
            first.with_suffix(".json").write_text("{}")
            self.assertEqual(pilot.select_uninstalled_pilot(root, baseline), second)
            second.with_suffix(".json").write_text("{}")
            with self.assertRaises(RuntimeError):
                pilot.select_uninstalled_pilot(root, baseline)
            self.assertEqual(changed.read_bytes(), b"operator data")

    def test_edit_preserves_actual_worker_and_defers_scheduling(self):
        old = '''Option Explicit
Private Sub cmdSave_Click()
    UpdatePatientInWorkbook patientId
    MsgBox "Οι αλλαγές αποθηκεύτηκαν επιτυχώς."
    OpenPatientScheduling patientId
End Sub
Private Sub cmdCancel_Click()
    Unload Me
End Sub
'''
        new = pilot.pilot_edit_source(old)
        self.assertIn("UpdatePatientInWorkbook patientId", new)
        self.assertNotIn("OpenPatientScheduling", new)
        self.assertIn("GoToMaster", new)
        self.assertIn("Private Sub cmdCancel_Click()", new)
        with self.assertRaises(RuntimeError):
            pilot.pilot_edit_source(old.replace("OpenPatientScheduling", "Other"))

    def test_renderer_reused_once_before_existing_save(self):
        marker = '    ws.Range("A" & CStr(headerRow + 1) & ":M" & CStr(Application.Max(headerRow + 1, targetRow - 1))).Calculate'
        original = "Sub Existing()\n" + marker + "\nEnd Sub\nSub SaveExisting()\n    ThisWorkbook.Save\nEnd Sub"
        result = pilot.pilot_bridge_source(original)
        self.assertEqual(result.count("ThisWorkbook.Save"), 1)
        self.assertEqual(result.count("RefreshMasterPatientProgram"), 1)
        self.assertIn("For rowIndex = 1 To patientCount", result)
        with self.assertRaises(RuntimeError):
            pilot.pilot_bridge_source(original + marker)

    def test_registry_and_projection_readback_require_stable_identity(self):
        orig = Patient("DEMO-P1", "FICTIONAL PATIENT A")
        new = Patient("1", pilot.TEST_NAME, room=pilot.ROOM, hospital_mrn=pilot.TEST_MRN,
                      responsible_doctor=pilot.TEST_DOCTOR, status="παρών")
        self.assertEqual(pilot.check_registry([orig, new], orig, pilot.TEST_NAME), "1")
        self.assertEqual(pilot.check_registry([orig, replace(new, display_name=pilot.TEST_EDITED)],
                                              orig, pilot.TEST_EDITED), "1")
        with self.assertRaises(RuntimeError):
            pilot.check_registry([orig, new, new], orig, pilot.TEST_NAME)
        pilot.check_projection_rows(((1.0, pilot.ROOM, pilot.TEST_NAME),),
                                    (pilot.TEST_NAME + "\n" + pilot.TEST_DOCTOR,), "1", pilot.TEST_NAME)
        with self.assertRaises(RuntimeError):
            pilot.check_projection_rows(((1.0, pilot.ROOM, pilot.TEST_NAME),),
                                        (pilot.TEST_NAME,), "1", pilot.TEST_NAME)

    def test_registry_diagnoses_mismatch_without_accepting_lookalike(self):
        orig = Patient("DEMO-P1", "FICTIONAL PATIENT A")
        new = Patient("1", pilot.TEST_NAME, room="Α01", hospital_mrn=pilot.TEST_MRN,
                      responsible_doctor=pilot.TEST_DOCTOR, status="παρών")
        output = StringIO()
        with redirect_stdout(output), self.assertRaisesRegex(RuntimeError, "room"):
            pilot.check_registry([orig, new], orig, pilot.TEST_NAME)
        self.assertIn("REGISTRY_FIELD_MISMATCH=room", output.getvalue())
        self.assertIn("EXPECTED='A01'", output.getvalue())
        self.assertIn(r"\u0391", output.getvalue())
        with redirect_stdout(StringIO()), self.assertRaisesRegex(RuntimeError, "status"):
            pilot.check_registry([orig, replace(new, room=pilot.ROOM, status="other")],
                                 orig, pilot.TEST_NAME)

    def test_deferred_mrn_is_explicit_and_never_accepted_after_edit(self):
        orig = Patient("DEMO-P1", "FICTIONAL PATIENT A")
        new = Patient("1", pilot.TEST_NAME, room=pilot.ROOM, status="παρών",
                      responsible_doctor=pilot.TEST_DOCTOR)
        with redirect_stdout(StringIO()):
            with self.assertRaisesRegex(RuntimeError, "hospital_mrn"):
                pilot.check_registry([orig, new], orig, pilot.TEST_NAME)
            self.assertEqual(pilot.check_registry([orig, new], orig, pilot.TEST_NAME,
                                                  mrn_on_edit=True), "1")
            for bad in (replace(new, hospital_mrn=pilot.TEST_MRN), replace(new, room="X"),
                        replace(new, responsible_doctor=None), replace(new, status="other")):
                with self.assertRaises(RuntimeError):
                    pilot.check_registry([orig, bad], orig, pilot.TEST_NAME, mrn_on_edit=True)
            edited = replace(new, display_name=pilot.TEST_EDITED)
            for deferred in (True, False):
                with self.assertRaises(RuntimeError):
                    pilot.check_registry([orig, edited], orig, pilot.TEST_EDITED,
                                         mrn_on_edit=deferred)

    def test_native_mrn_requires_unique_literal_and_correct_patient(self):
        from types import SimpleNamespace as Obj
        cells = {(1, 1): "PatientID", (1, 7): "HospitalMRN", (2, 1): "DEMO-P1",
                 (3, 1): 1.0, (3, 7): None}
        formulas = set()
        def cell(r, c):
            return Obj(Value2=cells.get((r, c)), HasFormula=(r, c) in formulas,
                       End=lambda direction: Obj(Column=8, Row=3))
        sheet = Obj(Cells=cell, Columns=Obj(Count=16384), Rows=Obj(Count=1048576))
        book = Obj(Worksheets=lambda name: sheet)
        pilot.native_mrn(book, "1", None)
        with self.assertRaises(RuntimeError):
            pilot.native_mrn(book, "1", pilot.TEST_MRN)
        formulas.add((3, 7))
        with self.assertRaises(RuntimeError):
            pilot.native_mrn(book, "1", None)
        formulas.clear()
        cells[3, 7] = pilot.TEST_MRN
        pilot.native_mrn(book, "1", pilot.TEST_MRN)
        for header in ("ΑΜ Νοσοκομείου", None):
            cells[1, 8] = header
            if header is None:
                del cells[1, 7]
            with self.assertRaises(RuntimeError):
                pilot.native_mrn(book, "1", pilot.TEST_MRN)

    def test_master_readback_locates_early_and_late_headers(self):
        from types import SimpleNamespace as Obj
        for header in (1, 4):
            values = {(header, 2): "Θάλαμος", (header, 3): "Ασθενής",
                      (header + 1, 3): "FICTIONAL PATIENT A",
                      (header + 1, 4): "08:30\nFICTIONAL PT",
                      (header + 1, 8): "09:15\nFICTIONAL OT",
                      (header + 2, 3): pilot.TEST_NAME + "\n" + pilot.TEST_DOCTOR}
            sheet = Obj(Rows=Obj(Count=1000),
                        Cells=lambda r, c: Obj(Value2=values.get((r, c)),
                                               End=lambda direction: Obj(Row=header + 2)))
            def read_range(address):
                if address.startswith("A2:"):
                    return Obj(Value2=((1.0, pilot.ROOM, pilot.TEST_NAME),))
                self.assertEqual(address, f"C{header+1}:C{header+2}")
                return Obj(Value2=((values[header+1, 3],), (values[header+2, 3],)))
            sheet.Range = read_range
            book = Obj(Worksheets=lambda name: sheet)
            pilot.native_projection(book, "1", pilot.TEST_NAME)
            del values[header + 1, 8]
            with self.assertRaisesRegex(RuntimeError, "treatment lost"):
                pilot.native_projection(book, "1", pilot.TEST_NAME)


if __name__ == "__main__":
    unittest.main()
