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


class ReopenTests(unittest.TestCase):
    def setUp(self):
        self.before = ({'Sheet1', 'Sheet2', 'modDailyChangeLedger'}, ('Base', 'Other'), ((1, 2),), None)
        self.names = self.before[0] | {h8.JOURNAL_MODULE_NAME, 'Φύλλο24'}
        self.order = ('Base', 'Other', h8.JOURNAL_SHEET)

    def test_localized_document_is_expected(self):
        h8.verify_reopen(self.before, (self.names, self.order, self.before[2], 'Φύλλο24'))

    def test_insert_between_existing_sheets(self):
        order = ('Base', h8.JOURNAL_SHEET, 'Other')
        h8.verify_reopen(self.before, (self.names, order, self.before[2], 'Φύλλο24'))

    def test_all_h8_insertion_positions(self):
        original = tuple(f'S{i}' for i in range(23))
        for i in range(24):
            order = original[:i] + (h8.JOURNAL_SHEET,) + original[i:]
            self.assertTrue(h8.check_sheet_inventory(original, order))

    def test_sheet_integrity(self):
        original = self.before[1]
        journal = h8.JOURNAL_SHEET
        for order in [original, self.order + (journal,), self.order + ('extra',),
                      ('Base', journal), ('Base', 'Renamed', journal),
                      ('Other', journal, 'Base'), ('Base', journal, 'Base')]:
            with self.subTest(order=order):
                self.assertFalse(h8.check_sheet_inventory(original, order))

    def test_reject_unexpected_changes(self):
        for names, sheets, facts, code in [
            (self.names | {'extra'}, self.order, self.before[2], 'Φύλλο24'),
            (self.names - {'Sheet1'}, self.order, self.before[2], 'Φύλλο24'),
            (self.names - {'Φύλλο24'}, self.order, self.before[2], 'Φύλλο24'),
            (self.names - {h8.JOURNAL_MODULE_NAME}, self.order, self.before[2], 'Φύλλο24'),
            (self.names, self.order[::-1], self.before[2], 'Φύλλο24'),
            (self.names, self.order, ((1, 3),), 'Φύλλο24'),
            (self.names, self.order, self.before[2], 'Sheet1'),
        ]:
            with self.subTest(names=names, sheets=sheets, facts=facts, code=code):
                with self.assertRaises(ValueError):
                    h8.verify_reopen(self.before, (names, sheets, facts, code))


class DocumentTests(unittest.TestCase):
    def resolve(self, code, owners=('Sheet1',), docs=('Book', 'Sheet1', 'Φύλλο24')):
        from types import SimpleNamespace as Obj
        sheets = [Obj(Name=n, CodeName=n) for n in owners]
        journal = Obj(Name=h8.JOURNAL_SHEET, CodeName=code)
        sheets.append(journal)
        collection = Obj(Count=len(sheets), Item=lambda i: sheets[i-1])
        book = Obj(CodeName='Book', Sheets=collection, Worksheets=Obj(Item=lambda n: journal))
        modules = [Obj(Name=n, Type=100) for n in docs] + [Obj(Name=h8.JOURNAL_MODULE_NAME, Type=1)]
        return h8.journal_document(book, Obj(Count=len(modules), Item=lambda i: modules[i-1]))

    def test_document_by_localized_name(self):
        self.assertEqual(self.resolve('Φύλλο24'), 'Φύλλο24')

    def test_blank_with_complete_ownership(self):
        self.assertEqual(self.resolve(''), 'Φύλλο24')

    def test_reject_standard_module(self):
        with self.assertRaises(ValueError):
            self.resolve(h8.JOURNAL_MODULE_NAME)

    def test_reject_incomplete_or_ambiguous_ownership(self):
        for owners, docs in [(('',), ('Book', 'Sheet1', 'Φύλλο24')),
                             (('Sheet1',), ('Book', 'Sheet1')),
                             (('Sheet1',), ('Book', 'Sheet1', 'Extra', 'Φύλλο24')),
                             (('Other',), ('Book', 'Sheet1', 'Φύλλο24'))]:
            with self.assertRaises(ValueError):
                self.resolve(None, owners, docs)


class PlannerTests(unittest.TestCase):
    def setUp(self):
        from types import SimpleNamespace as Obj
        self.target = Obj(Value2=((None, None, None),), HasFormula=False, MergeCells=False)
        self.ranges = {
            'K4:M4': Obj(Value2=(('ΨΥΧΟΛΟΓΟΙ', 'ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ', 'Κατάσταση'),)),
            'V1:W1': Obj(Value2=(('Σχόλια 1', 'Σχόλια 2'),)),
            'X1:Z1': self.target, 'X:Z': Obj(count=0), 'K5:K1048576': Obj(count=0),
        }
        self.headers = Obj(Value2=(('PatientID',),))
        sheet = Obj(Range=self.ranges.__getitem__, UsedRange=Obj(Rows=lambda i: self.headers))
        self.book = Obj(Worksheets=Obj(Item=lambda name: sheet),
                        Application=Obj(WorksheetFunction=Obj(CountA=lambda rng: rng.count)))

    def test_fill_empty_headers_and_reopen(self):
        h8.prepare_h8_planner(self.book, True)
        self.assertEqual(self.target.Value2, (('Ψυχ_Ώρα', 'Ψυχ_Ημέρες', 'Ψυχ_Ψυχολόγος'),))
        h8.prepare_h8_planner(self.book, False)

    def test_no_repair_on_reopen(self):
        with self.assertRaises(ValueError):
            h8.prepare_h8_planner(self.book, False)

    def test_conflicts_do_not_write(self):
        for addr in ('X:Z', 'K5:K1048576'):
            self.ranges[addr].count = 1
            with self.assertRaises(ValueError):
                h8.prepare_h8_planner(self.book, True)
            self.ranges[addr].count = 0
        self.headers.Value2 = (('PatientID', 'Ψυχ_Ώρα'),)
        with self.assertRaises(ValueError):
            h8.prepare_h8_planner(self.book, True)
        self.assertEqual(self.target.Value2, ((None, None, None),))
