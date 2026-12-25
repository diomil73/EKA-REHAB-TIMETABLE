"""R05C two covers, isolation and selective release."""
from datetime import time
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from tools import start_fictional_day_cover_pair_pilot as release
try:
    from Tests import test_day_cover_time_pilot as prior
except ModuleNotFoundError:
    import test_day_cover_time_pilot as prior

engine, day = release.engine, release.engine.day
# First run omitted Refresh, then the operator completed all five actions.
BASE = prior.BASE + tuple(prior.event(1,cmd,100+i) for i,cmd in enumerate(
    ("TODAY", *prior.release.STEPS[:2], *prior.release.STEPS[3:]))) + prior.STEPS
event = prior.event
STEPS = tuple(event(release.DATES[i], cmd, i+120) for i, cmd in enumerate(release.STEPS))


class TestCover(unittest.TestCase):
    setUp = prior.TestCover.setUp

    def test_pair(self):
        rows = BASE + STEPS[:2]
        choices = engine.choices(self.facts,rows,"OPTIONS|B2")
        self.assertIn("10:00",choices)
        self.assertNotIn("09:15",choices)
        self.assertNotIn("11:30",choices)
        for t in ("09:15","11:30"):
            with self.assertRaises(RuntimeError):
                engine.replay(self.facts,rows,"COVER|B2|"+t)
        for n in (3,4,5,6,7,8):
            view = engine.project(self.path,self.facts,BASE+STEPS[:n])
            cells = {c.cell:c.value for c in view.cells}
            self.assertEqual(view.count,0 if n==4 else 2)
            self.assertEqual(view.route_labels,0 if n==4 else release.COVERS[n-1])
            self.assertEqual(view.pending_count,0)
            if n not in (4,8):
                self.assertIn("FICTIONAL PATIENT A",cells["D4"])
            if n == 7:
                self.assertFalse(cells["D6"])
                self.assertEqual(cells["B5"],"DEMO PILOT 01 UPDATED")
        audit = engine.replay(self.facts,BASE+STEPS)[1][-4:]
        self.assertEqual([(op,a.replacement_time) for op,a in audit],
                         [("ACCEPT",time(11,30)),("ACCEPT",time(10)),("RELEASE",time(11,30)),("RELEASE",time(10))])

    def test_bridge(self):
        self.assertIn("pilot_day_cover_pair.py",release.source())
        self.assertNotIn("pilot_day_cover_time.py",release.source())
        self.assertIn("Αύριο (25/11)",release.operator_guide("FICTIONAL PT",4))
        with self.assertRaises(RuntimeError):
            release.bind(self.root,prior.engine.PARENT)

    def test_staged_chain(self):
        write = prior.prior.prior.previous.TestTherapistDay.write_view
        for row in BASE:
            self.book[day.LOG].append(row)
        self.book[day.SHEET]["D1"] = prior.engine.cover.COVER
        write(self,engine.project(self.path,self.facts,BASE))
        for i,row in enumerate(STEPS):
            stage = self.root / row[2]
            stage.mkdir()
            (stage/"before.xlsm").write_bytes(self.path.read_bytes())
            (stage/"request.txt").write_text(row[1], encoding="utf-8-sig")
            view = engine.project(self.path,self.facts,BASE+STEPS[:i],row[1])
            message = engine.preview(self.facts,BASE+STEPS[:i],row[1])
            if row[1].startswith("COVER|"):
                prompt = engine.choices(self.facts, BASE+STEPS[:i], "OPTIONS|"+row[1].split("|")[1])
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
             patch.object(release.previous.parent.r4,"verify_therapist_daily_native_readonly", return_value=native):
            self.assertEqual(release.verify(self.path,self.facts,None,None,BASE)[2],8)
