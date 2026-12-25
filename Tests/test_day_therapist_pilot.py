"""R04D synthetic PT coverage without patient cancellations or automatic placement."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from types import SimpleNamespace
import json
from openpyxl.styles import Font
from tools import start_fictional_day_therapist_pilot as release
from rehab_core.daily_statistics import calculate_daily_treatment_statistics
try:
    from Tests.test_day_patient_pilot import BASE, ROWS, example, event
except ModuleNotFoundError:
    from test_day_patient_pilot import BASE, ROWS, example, event

engine, day = release.engine, release.day
ORIGINAL = BASE + ROWS
STEPS = tuple(event(int(i != 1), cmd, i+30) for i, cmd in enumerate(release.STEPS))


class TestTherapistDay(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / "sample.xlsm"
        self.book = example()
        self.addCleanup(self.book.close)
        self.book[day.SHEET]["C1"] = "Φοιτ.1"
        self.book.save(self.path)
        self.facts = day.facts(self.path, pt_team=True)

    def test_isolation_and_return(self):
        initial = release.patient.project(self.path, self.facts, ORIGINAL)
        for i, n in enumerate((2,0,2,2,0), 1):
            view = engine.project(self.path, self.facts, ORIGINAL+STEPS[:i])
            self.assertEqual(view.pending_count, n)
            self.assertEqual(len(view.struck), n)
            self.assertEqual(len(view.wire().split("\t")), 214)
            if i == 2:
                self.assertEqual(view.index, 0)
                self.assertTrue(any(c.cell == "B6" and c.value for c in view.cells))
        self.assertEqual(view.wire(), initial.wire())
        pending = engine.replay(self.facts, ORIGINAL+STEPS[:1])[2]
        stats = calculate_daily_treatment_statistics(pending)
        self.assertEqual(stats.unresolved_sessions, 2)
        self.assertEqual(stats.cancelled_sessions+stats.patient_absent_sessions+stats.performed_sessions, 0)

    def test_patient_precedence(self):
        change = event(1,"TRANSFER|B5|DAY",23)
        for recent in ((change, STEPS[0]), (STEPS[0], change)):
            rows = ORIGINAL+recent
            self.assertEqual(len(engine.replay(self.facts, rows)[2]), 1)
            back = engine.project(self.path, self.facts, rows, "BACK|B1")
            self.assertEqual(back.struck, ("B5",))
            self.assertEqual(back.pending_count, 0)
            self.assertIn("Διακομισμένος", back.wire())

    def test_refusals(self):
        for n, cmd in ((0,"BACK|B1"),(1,"AWAY|B1"),(2,"BACK|B1"),(0,"AWAY|C1"),(0,"AWAY|B2")):
            with self.assertRaises(RuntimeError):
                engine.replay(self.facts, ORIGINAL+STEPS[:n], cmd)
        with self.assertRaises(RuntimeError):
            release.bind(self.root, "unknown.xlsm")

    def test_progress(self):
        for i in range(6):
            self.assertEqual(release.progress(STEPS[:i]), i)
            self.assertEqual(release.progress(STEPS[:i]+(event(1,"TODAY",40),)+STEPS[i:]), 5)
        self.assertEqual(release.progress(STEPS[1:]), 0)

    def test_source(self):
        code = release.source()
        self.assertIn("pilot_day_therapist.py", code)
        self.assertNotIn("pilot_day_patient.py", code)
        self.assertNotIn("DailyInputJournalApply", code)
        for _, name in release.EXTRA:
            self.assertIn("Sub "+name+"()", code)
        self.assertIn("24/11/2026",engine.preview(self.facts, ORIGINAL, "AWAY|B1"))

    def write_view(self, view):
        sheet = self.book[day.SHEET]
        sheet["B20"] = "Αλλαγές " + view.date
        for j, value in enumerate(view.history_fields):
            sheet.cell(22+j//5, 2+j%5).value = value
        for c in view.cells:
            sheet[c.cell] = c.value
            sheet[c.cell].font = Font(strike=c.cell in view.struck)
        self.book.save(self.path)

    def test_saved_grid(self):
        for row in ORIGINAL:
            self.book[day.LOG].append(row)
        self.write_view(engine.project(self.path,self.facts,ORIGINAL))
        for i, row in enumerate(STEPS):
            stage = self.root / row[2]
            stage.mkdir()
            (stage/"before.xlsm").write_bytes(self.path.read_bytes())
            (stage/"request.txt").write_text(row[1], encoding="utf-8-sig")
            view = engine.project(self.path, self.facts, ORIGINAL+STEPS[:i], row[1])
            (stage/"plan.txt").write_text(view.wire(), encoding="utf-8-sig")
            self.book[day.LOG].append(row)
            self.write_view(view)
            (stage/"staged.xlsm").write_bytes(self.path.read_bytes())
        native = SimpleNamespace(workbook_sha256=day.r1.digest(self.path.read_bytes()), occupied_grid_cells=2)
        with patch.object(day.r1,"validate_package"), patch.object(day.r2,"assert_application_contract"), \
             patch.object(day.r1,"open_native"), \
             patch.object(release.parent.r4,"verify_therapist_daily_native_readonly", return_value=native):
            self.assertEqual(release.verify(self.path,self.facts,None,None,ORIGINAL)[2],5)

    def test_operator_guide_uses_visible_header_on_resume(self):
        provider = day.team_headers(self.facts[2], day.DATES[1])[0][0]
        for done in range(5):
            guide = release.operator_guide(provider, done)
            self.assertIn(provider, guide)
            self.assertIn("Επιστροφή ΦΘ", guide)
            self.assertEqual("Απουσία ΦΘ" in guide, done == 0)
            self.assertNotIn("B1", guide)
            self.assertNotIn("WED", guide)


class ToolbarLayoutTest(unittest.TestCase):
    def test_refresh_and_history_have_separate_positions(self):
        shapes = {name: SimpleNamespace(Visible=True) for row in release.TOOLBAR_ROWS for name, _ in row}
        self.assertEqual(len(shapes), 18)
        sheet = SimpleNamespace(Shapes=shapes.__getitem__, Activate=lambda: None,
                                Range=lambda a: SimpleNamespace(Top={"A9":256, "A10":294, "A11":332}[a],
                                                                 EntireRow=SimpleNamespace()))
        release.layout_day_toolbar(sheet)
        refresh, history = shapes["R04Button5"], shapes["R04DHistory"]
        self.assertEqual(refresh.Top, history.Top)
        self.assertLess(refresh.Left + refresh.Width, history.Left)
        self.assertLess(history.Left + history.Width, shapes["R04BMove"].Left)
        history.Left = refresh.Left
        with self.assertRaisesRegex(RuntimeError, "overlap"):
            release.check_day_toolbar(sheet)

    def test_scaled_inactive_sheet_and_hidden_rows(self):
        class ShiftedShape:
            @property
            def Top(self):
                return self.y

            @Top.setter
            def Top(self, value):
                self.y = value - 17

            def IncrementTop(self, delta):
                self.y += delta

        shapes = {name: ShiftedShape() for row in release.TOOLBAR_ROWS for name, _ in row}
        rows = {a: SimpleNamespace(Hidden=True, RowHeight=0) for a in ("A9", "A10", "A11")}
        sheet = SimpleNamespace(Shapes=shapes.__getitem__, active=False)

        def cell(a):
            self.assertTrue(sheet.active)
            y = 257.25 + sum(r.RowHeight for key, r in rows.items()
                             if int(key[1:]) < int(a[1:]) and not r.Hidden)
            return SimpleNamespace(Top=y, EntireRow=rows[a])

        sheet.Activate = lambda: setattr(sheet, "active", True)
        sheet.Range = cell
        release.layout_day_toolbar(sheet)
        first = shapes["R04Button0"]
        self.assertEqual(first.Top, 264.25)
        self.assertTrue(first.Visible)
        first.y -= 17
        with self.assertRaisesRegex(RuntimeError, r"R04Button0 visible=.*row_top=257.25"):
            release.check_day_toolbar(sheet)
