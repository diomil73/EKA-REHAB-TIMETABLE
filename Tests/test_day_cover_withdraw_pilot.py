"""R05D selective withdrawal, rebooking and audit."""
from datetime import time
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from tools import start_fictional_day_cover_withdraw_pilot as release
try:
    from Tests import test_day_cover_pair_pilot as prior
except ModuleNotFoundError:
    import test_day_cover_pair_pilot as prior

engine, day = release.engine, release.engine.day
event = prior.event
BASE = prior.BASE + (event(1,"TODAY",140),) + prior.STEPS[:5] + (event(1,"TODAY",141),) + prior.STEPS[5:]
STEPS = tuple(event(1,cmd,i+150) for i,cmd in enumerate(release.STEPS))


class TestWithdraw(unittest.TestCase):
    setUp = prior.TestCover.setUp

    def test_selective_withdrawal(self):
        rows = BASE+STEPS[:3]
        msg = engine.preview(self.facts,rows,release.STEPS[3])
        self.assertIn("10:45",msg)
        self.assertIn("11:30",msg)
        self.assertNotIn("FICTIONAL PATIENT A",msg)
        self.assertEqual(len(engine.replay(self.facts,rows)[0]),2)
        for n in (4,5):
            view = engine.project(self.path,self.facts,BASE+STEPS[:n])
            cells = {c.cell:c.value for c in view.cells}
            self.assertEqual((view.pending_count,view.away_count,view.route_labels),(1,1,1))
            self.assertIn("FICTIONAL PATIENT A",cells["D4"])
            self.assertIn("ΕΚΚΡΕΜΕΙ",cells["B5"])
            self.assertFalse(cells["D6"])
        choices = engine.choices(self.facts,BASE+STEPS[:5],"OPTIONS|B5")
        self.assertIn("11:30",choices)
        self.assertIn("12:15",choices)
        self.assertNotIn("10:00",choices)
        active,audit = engine.replay(self.facts,BASE+STEPS)
        self.assertFalse(active)
        self.assertEqual([x for x,_ in audit[-6:]],["ACCEPT","ACCEPT","WITHDRAW","ACCEPT","RELEASE","RELEASE"])
        self.assertEqual(audit[-4][1].target_session_id,audit[-3][1].target_session_id)
        self.assertEqual(audit[-3][1].replacement_time,time(12,15))

    def test_invalid_withdrawal(self):
        rows = BASE+STEPS[:3]
        for events,cmd in ((rows,"WITHDRAW|B5"),(rows,"WITHDRAW|D2"),
                           (rows+(event(2,"TOMORROW",170),),"WITHDRAW|D6"),
                           (BASE+STEPS[:4],"WITHDRAW|D6")):
            with self.assertRaises(RuntimeError):
                engine.replay(self.facts,events,cmd)

    def test_bridge(self):
        code = release.source()
        self.assertIn("pilot_day_cover_withdraw.py",code)
        self.assertIn('RenderPilotDay "WITHDRAW|"',code)
        self.assertIn('PatientDayEdit "RESTORE"',code)
        with self.assertRaises(RuntimeError):
            release.bind(self.root,prior.engine.PARENT)

    def test_staged_chain(self):
        write = prior.prior.prior.prior.previous.TestTherapistDay.write_view
        for row in BASE:
            self.book[day.LOG].append(row)
        self.book[day.SHEET]["D1"] = prior.prior.engine.cover.COVER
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
            self.assertEqual(release.verify(self.path,self.facts,None,None,BASE)[2],7)
