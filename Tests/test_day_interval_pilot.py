"""Partial PT absence in the fictional pilot and restoration after early return."""
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch
import unittest

from tools import start_fictional_day_interval_pilot as release
try:
    from Tests import test_day_therapist_pilot as previous
except ModuleNotFoundError:
    import test_day_therapist_pilot as previous

engine, day = release.engine, release.day
BASE = previous.ORIGINAL + previous.STEPS
STEPS = tuple(previous.event(1, cmd, i+50) for i, cmd in enumerate(release.STEPS))


class TestInterval(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / "sample.xlsm"
        self.book = previous.example()
        self.addCleanup(self.book.close)
        self.book[day.SHEET]["C1"] = "Φοιτ.1"
        self.book.save(self.path)
        self.facts = day.facts(self.path, pt_team=True)

    def test_return_preserves_prior_and_restores_boundary(self):
        for i, expected in enumerate((("B2","B5"),("B2",),("B2",),()), 1):
            view = engine.project(self.path, self.facts, BASE+STEPS[:i])
            self.assertEqual(view.struck, expected)
        self.assertEqual(view.wire(), engine.base.project(self.path,self.facts,BASE).wire())
        message = engine.preview(self.facts, BASE+STEPS[:1], STEPS[1][1])
        self.assertIn("10:45", message)
        self.assertNotIn("08:30", message)

    def test_partial_overlap_and_day_isolation(self):
        for window, n in (("08:35-08:45",1),("09:15-10:45",0),("10:44-10:46",1),("DAY",2)):
            cmd = "WINDOW|B1|"+window
            self.assertEqual(len(engine.replay(self.facts, BASE, cmd)[2]),n)
        monday = engine.project(self.path, self.facts, BASE+STEPS[:1], "WED")
        self.assertEqual((monday.index, monday.pending_count), (0,0))

    def test_patient_absence_is_independent(self):
        rows = BASE+(previous.event(1,"TRANSFER|B5|DAY",45),)+STEPS
        self.assertEqual(len(engine.replay(self.facts,rows[:-3])[2]),1)
        self.assertEqual(engine.project(self.path,self.facts,rows).struck,("B5",))

    def test_invalid_requests(self):
        for n, cmd in ((0,"WINDOW|B1|09:15-08:30"),(0,"WINDOW|B1|25:00-26:00"),
                       (0,"CLEAR|B1|DAY"),(0,"RETURN|B1|09:15"),(0,"WINDOW|C1|DAY"),
                       (1,"RETURN|B1|08:30"),(1,"RETURN|B1|11:30"),(1,"WINDOW|B1|DAY")):
            with self.assertRaises((RuntimeError, ValueError)):
                engine.replay(self.facts,BASE+STEPS[:n],cmd)

    def test_native_source_and_resuming(self):
        self.assertIn("pilot_day_interval.py", release.source())
        self.assertNotIn("pilot_day_therapist.py", release.source())
        self.assertNotIn("DailyInputJournalApply",release.source())
        for n in range(4):
            self.assertNotIn("B1",release.operator_guide("FICTIONAL PT",n))
            rows = BASE+STEPS[:n]+(previous.event(1,"TODAY",43),)+STEPS[n:]
            self.assertEqual(engine.replay(self.facts,rows)[1],{})
        with self.assertRaises(RuntimeError):
            release.bind(self.root,"unknown.xlsm")

    def test_reopen_evidence(self):
        write = previous.TestTherapistDay.write_view
        for row in BASE:
            self.book[day.LOG].append(row)
        write(self,engine.project(self.path,self.facts,BASE))
        for i,row in enumerate(STEPS):
            stage = self.root / row[2]
            stage.mkdir()
            (stage/"before.xlsm").write_bytes(self.path.read_bytes())
            (stage/"request.txt").write_text(row[1], encoding="utf-8-sig")
            view = engine.project(self.path,self.facts,BASE+STEPS[:i],row[1])
            (stage/"plan.txt").write_text(view.wire(),encoding="utf-8-sig")
            self.book[day.LOG].append(row)
            write(self,view)
            (stage/"staged.xlsm").write_bytes(self.path.read_bytes())
        native = SimpleNamespace(workbook_sha256=day.r1.digest(self.path.read_bytes()), occupied_grid_cells=2)
        with patch.object(day.r1,"validate_package"), patch.object(day.r2,"assert_application_contract"), \
             patch.object(day.r1,"open_native"), \
             patch.object(release.parent.r4,"verify_therapist_daily_native_readonly", return_value=native):
            self.assertEqual(release.verify(self.path,self.facts,None,None,BASE)[2],4)
