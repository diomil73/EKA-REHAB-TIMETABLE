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


if __name__ == "__main__":
    unittest.main()
