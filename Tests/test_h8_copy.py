import sys
import unittest
from pathlib import Path
from unittest.mock import patch
from tempfile import TemporaryDirectory
from functools import partial

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'Python'))
from tools import check_h8_copy as h8
from rehab_excel.registration_orchestrator import create_registration_preview, RegistrationPreviewServices
from rehab_excel.registration_bridge import run_registration_bridge, RegistrationBridgeError
from rehab_excel.student_registry_schema import StudentRegistrySchemaError


class H8Tests(unittest.TestCase):
    original = ('lines = Split(Replace(rawText, vbCr, ""), vbLf)\r\n'
                'If UBound(parts) <> 13 Then Err.Raise vbObjectError + 7601\r\n'
                'totalActualSlots = totalActualSlots + CLng(parts(6))')

    def test_report(self):
        new = h8.upgrade_report(self.original)
        self.assertIn('UBound(parts) <> 14', new)
        self.assertIn('UniquePatientsPerDay', new)
        self.assertIn('CLng(parts(6))', new)
        with self.assertRaises(ValueError):
            h8.upgrade_report(new)

    def test_unknown_format(self):
        with patch.object(h8, 'HEADERS', tuple(reversed(h8.EXPECTED))):
            with self.assertRaises(ValueError):
                h8.upgrade_report(self.original)
        with self.assertRaises(ValueError):
            h8.upgrade_report(self.original * 2)

    def test_failed_install_keeps_original_and_cleans_up(self):
        with TemporaryDirectory() as root:
            original = Path(root) / 'fixture.xlsm'
            original.write_bytes(b'original')
            seen = []
            def fail(path, install):
                self.assertNotEqual(path, original)
                seen.append(path)
                path.write_bytes(b'changed')
                raise RuntimeError('simulated Excel failure')
            with patch.object(h8, 'inspect_copy', fail), self.assertRaises(RuntimeError):
                h8.check(original)
            self.assertFalse(seen[0].exists())
            self.assertEqual(original.read_bytes(), b'original')

    def test_student_schema_error_reaches_bridge(self):
        def fail(*args, **kwargs):
            raise StudentRegistrySchemaError('test schema failure')
        preview = partial(create_registration_preview, services=RegistrationPreviewServices(student=fail))
        request = dict(source_path='source.xlsm', preview_dir='preview', action='new_student',
                       values=dict(display_name='DEMO', placement_start='2026-11-02',
                                   placement_end='2026-12-15'))
        with self.assertRaisesRegex(RegistrationBridgeError, 'test schema failure'):
            run_registration_bridge(request, preview_service=preview, fingerprint_service=lambda _: 'fake')
