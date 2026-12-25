"""R05A same-clock approval, date isolation, history and return review."""
from dataclasses import replace
from datetime import time
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from tools import start_fictional_day_cover_pilot as release
try:
    from Tests import test_day_interval_pilot as prior
except ModuleNotFoundError:
    import test_day_interval_pilot as prior

engine, day = release.engine, release.day
BASE = prior.BASE + prior.STEPS
event = prior.previous.event
STEPS = tuple(event(1, cmd, i+70) for i, cmd in enumerate(release.STEPS))


class TestCover(unittest.TestCase):
    setUp = prior.TestInterval.setUp

    def test_grid_and_early_return(self):
        for i, count in enumerate((2,1,1,1,0),1):
            view = engine.project(self.path,self.facts,BASE+STEPS[:i])
            grid = {c.cell:c.value for c in view.cells}
            self.assertEqual(view.count,2)
            self.assertEqual(view.count+view.route_labels,sum(bool(c.value) for c in view.cells))
            self.assertEqual(view.pending_count,count)
            self.assertEqual(view.headers[2], engine.COVER)
            if i in (2,3):
                self.assertIn("DEMO PILOT 01 UPDATED",grid["D5"])
                self.assertIn(engine.COVER,grid["B5"])
            elif i >= 4:
                self.assertIsNone(grid["D5"])
                self.assertEqual(grid["B5"],"DEMO PILOT 01 UPDATED")
        active, audit = engine.replay(self.facts,BASE+STEPS)
        self.assertFalse(active)
        self.assertEqual([x[0] for x in audit],["ACCEPT","RELEASE"])
        self.assertEqual(audit[0][1],audit[1][1])
        self.assertEqual(day.facts(self.path, pt_team=True),self.facts)

    def test_previews_and_rejections(self):
        rows = BASE+STEPS[:1]
        proposal = engine.preview(self.facts,rows,STEPS[1][1])
        self.assertIn("FICTIONAL PT → DEMO COVER PT",proposal)
        self.assertIn("DEMO COVER PT → FICTIONAL PT",engine.preview(self.facts,rows+STEPS[1:3],STEPS[3][1]))
        self.assertFalse(engine.replay(self.facts,rows)[0])
        for n, cmd in ((0,"COVER|B5"),(1,"COVER|B3"),(2,"COVER|B5"),(2,"TRANSFER|B5|DAY"),
                       (2,"MOVE|B5|11:30"),(4,"COVER|B5")):
            with self.assertRaises((ValueError,RuntimeError)):
                engine.project(self.path,self.facts,BASE+STEPS[:n],cmd)

    def test_other_date_and_prior_time(self):
        rows = BASE+STEPS[:1]+(event(1,"COVER|B2",79),)
        monday = engine.project(self.path,self.facts,rows,"WED")
        self.assertEqual(monday.index,0)
        self.assertEqual(monday.pending_count,0)
        self.assertFalse(any(c.value for c in monday.cells if c.cell.startswith("D")))
        self.assertEqual(len(engine.replay(self.facts,rows,STEPS[3][1])[0]),1)

    def test_unnamed_specialty_blocks_same_time(self):
        entries,sessions = engine.patient.replay(self.facts,engine.interval.base.stripped(engine.interval.normalized(BASE)))[1][1]
        target = next(s for s in sessions if s.start_time == time(10,45))
        extra = replace(entries[0],base_entry_id="conflict",patient_id=target.patient_id,
                        therapist_id=None,treatment="Εργο",start_time=time(10,30))
        with self.assertRaises(RuntimeError):
            engine.candidate(self.facts,(tuple(entries)+(extra,),sessions),target,())

    def test_controls(self):
        self.assertIn("pilot_day_cover.py",release.source())
        self.assertNotIn("DailyInputJournalApply",release.source())
        self.assertIn("Public Sub PilotCoverSession()",release.source())
        with self.assertRaises(RuntimeError):
            release.bind(self.root,"other.xlsm")

    def test_staged_chain(self):
        write = prior.previous.TestTherapistDay.write_view
        for row in BASE:
            self.book[day.LOG].append(row)
        self.book[day.SHEET]["D1"] = engine.COVER
        write(self,engine.project(self.path,self.facts,BASE))
        for i,row in enumerate(STEPS):
            stage = self.root / row[2]
            stage.mkdir()
            (stage/"before.xlsm").write_bytes(self.path.read_bytes())
            (stage/"request.txt").write_text(row[1], encoding="utf-8-sig")
            view = engine.project(self.path,self.facts,BASE+STEPS[:i],row[1])
            message = engine.preview(self.facts,BASE+STEPS[:i],row[1])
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
