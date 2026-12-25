"""R05B alternate-clock approval, date isolation, history and return review."""
from datetime import time
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from tools import start_fictional_day_cover_time_pilot as release
try:
    from Tests import test_day_cover_pilot as prior
except ModuleNotFoundError:
    import test_day_cover_pilot as prior

engine, day = release.engine, release.day
BASE = prior.BASE + prior.STEPS
event = prior.event
STEPS = tuple(event(1, cmd, i+90) for i, cmd in enumerate(release.STEPS))


class TestCover(unittest.TestCase):
    setUp = prior.TestCover.setUp

    def test_options_and_recheck(self):
        rows = BASE+STEPS[:1]
        prompt = engine.choices(self.facts, rows, "OPTIONS|B5")
        self.assertIn("11:30",prompt)
        self.assertNotIn("10:00",prompt)
        for cmd in ("COVER|B5|10:00","COVER|B5|10:10","COVER|B6|11:30"):
            with self.assertRaises(RuntimeError):
                engine.replay(self.facts,rows,cmd)
        rows += STEPS[1:2]
        with self.assertRaises(RuntimeError):
            engine.choices(self.facts,rows,"OPTIONS|B5")
        self.assertNotIn("11:30",engine.choices(self.facts,rows,"OPTIONS|B2"))
        with self.assertRaises(RuntimeError):
            engine.replay(self.facts,rows,"COVER|B2|11:30")

    def test_medical_interval(self):
        rows = BASE+(prior.event(1,"MEDICAL|B5|09:50-10:30",81),)+STEPS[:1]
        self.assertNotIn("09:15",engine.choices(self.facts,rows,"OPTIONS|B5"))
        with self.assertRaises(RuntimeError):
            engine.replay(self.facts,rows,"COVER|B5|09:15")

    def test_route_and_return(self):
        self.assertIn("FICTIONAL PT 10:45 → DEMO COVER PT 11:30",
                      engine.preview(self.facts,BASE+STEPS[:1],release.STEPS[1]))
        self.assertIn("DEMO COVER PT 11:30 → FICTIONAL PT 10:45",
                      engine.preview(self.facts,BASE+STEPS[:3],release.STEPS[3]))
        for i in (2,3,4,5):
            view = engine.project(self.path,self.facts,BASE+STEPS[:i])
            grid = {c.cell:c.value for c in view.cells}
            self.assertEqual(view.count,2)
            self.assertFalse(grid["D5"])
            if i < 4:
                self.assertIn("11:30",grid["B5"])
                self.assertIn("DEMO PILOT 01 UPDATED",grid["D6"])
            else:
                self.assertFalse(grid["D6"])
                self.assertEqual(grid["B5"],"DEMO PILOT 01 UPDATED")
        monday = engine.project(self.path,self.facts,BASE+STEPS[:2],"WED")
        self.assertEqual(monday.route_labels,0)
        self.assertEqual([a.replacement_time for _,a in engine.replay(self.facts,BASE+STEPS)[1]],
                         [time(10,45)]*2+[time(11,30)]*2)

    def test_controls(self):
        self.assertEqual(release.BUTTON, prior.release.BUTTON)
        code = release.source()
        self.assertIn('RenderPilotDay "OPTIONS|"',code)
        self.assertIn("pilot_day_cover_time.py",code)
        self.assertLess(code.index("options.txt"),code.index("plan.txt"))
        self.assertNotIn("DailyInputJournalApply",code)

    def test_staged_chain(self):
        write = prior.prior.previous.TestTherapistDay.write_view
        for row in BASE:
            self.book[day.LOG].append(row)
        self.book[day.SHEET]["D1"] = engine.cover.COVER
        write(self,engine.project(self.path,self.facts,BASE))
        for i,row in enumerate(STEPS):
            stage = self.root / row[2]
            stage.mkdir()
            (stage/"before.xlsm").write_bytes(self.path.read_bytes())
            (stage/"request.txt").write_text(row[1], encoding="utf-8-sig")
            view = engine.project(self.path,self.facts,BASE+STEPS[:i],row[1])
            message = engine.preview(self.facts,BASE+STEPS[:i],row[1])
            if row[1].startswith("COVER|"):
                prompt = engine.choices(self.facts, BASE+STEPS[:i], "OPTIONS|B5")
                (stage/"options.txt").write_bytes(prompt.encode("utf-8-sig"))
            if message:
                (stage/"preview.txt").write_bytes(message.encode("utf-8-sig"))
            (stage/"plan.txt").write_text(view.wire(),encoding="utf-8-sig")
            self.book[day.LOG].append(row)
            write(self,view)
            (stage/"staged.xlsm").write_bytes(self.path.read_bytes())
        native = SimpleNamespace(workbook_sha256=day.r1.digest(self.path.read_bytes()), occupied_grid_cells=2)
        with patch.object(day.r1,"validate_package"), patch.object(day.r2,"assert_application_contract"), \
             patch.object(day.r1,"open_native"), \
             patch.object(release.parent.r4,"verify_therapist_daily_native_readonly", return_value=native):
            self.assertEqual(release.verify(self.path,self.facts,None,None,BASE)[2],5)
