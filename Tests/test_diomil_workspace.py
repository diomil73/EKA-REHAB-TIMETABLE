"""Portable acceptance checks for the persistent fictional application."""
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from copy import deepcopy
from unittest.mock import MagicMock, patch
import sqlite3
import unittest

from tools import diomil_work as w
from tools.diomil_store import Store, initial, next_day

MON = date(2027, 1, 4)
TUE = next_day(MON)


class WorkspaceTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "workspace" / "test.sqlite3"
        self.s = initial(MON)

    def patient(self):
        pid = w.register(self.s, "", "Α01")
        w.plan(self.s, pid, "ΦΘ", "10:45", "Καθ/να", "ΦΘ 01")
        return pid

    def test_empty_and_more_than_100(self):
        self.assertEqual(w.project(self.s)[1], [])
        for _ in range(125):
            w.register(self.s, "", "Α01")
        w.validate(self.s)
        grid, rows = w.project(self.s)
        self.assertEqual((len(rows), grid.count), (125, 0))

    def test_seed_and_new_patient_and_free_slot(self):
        state = w.from_facts(w.large.build(), MON)
        pid = w.register(state, "", "Α03")
        w.plan(state, pid, "ΦΘ", "09:15", "Δε-Τρ", "ΦΘ 01")
        w.validate(state)
        grid, master = w.project(state)
        self.assertEqual((grid.count, len(master)), (101, 101))
        self.assertEqual(w.live.matrices(grid, master)[1][2][1], "Ασθενής DEMO 101")

    def test_daily_movement_and_restart(self):
        pid = self.patient()
        w.plan(self.s, pid, "Εργο", "12:15", "Καθ/να", "Εργο Α")
        w.daily(self.s, MON, "MOVE|B5|11:30")
        w.validate(self.s)
        store = Store(self.path)
        store.commit(self.s,"Μετακίνηση")
        loaded = Store(self.path).load()
        self.assertEqual(loaded, self.s)
        for target, clock in [(MON, "11:30"), (TUE, "10:45")]:
            grid, master = w.project(loaded, target)
            self.assertEqual(grid.date, target.isoformat())
            self.assertEqual(master[0]["treatments"]["ΦΘ"][0]["time"], clock)
        self.assertEqual(Store(store.backup()).load(), loaded)

    def test_history_and_exit(self):
        pid = self.patient()
        store = Store(self.path)
        w.discharge(self.s,pid)
        store.commit(self.s,"Εξιτήριο")
        self.assertEqual(len(w.project(self.s)[1]), 1)
        self.assertEqual(len(w.project(self.s,TUE)[1]), 0)
        with self.assertRaises(RuntimeError):
            w.close_day(self.s,{},2)
        records=w.close_day(self.s,{item["sid"]:"DONE" for item in w.sessions(self.s)},2)
        store.commit(self.s,"Κλείσιμο "+MON.isoformat(),records)
        self.assertEqual(store.outcomes(2),records)
        self.assertEqual(store.read(self.s["closed"][MON.isoformat()]["revision"]-1), store.read(1))
        self.assertEqual(w.project(store.load())[1], [])
        self.assertEqual(self.s["today"],TUE.isoformat())

    def test_all_day_and_single_absence(self):
        pid = self.patient()
        w.plan(self.s,pid,"Πισίνα","09:15","Καθ/να","")
        for cmd in ("LEAVE|B5|DAY","TRANSFER|B5|DAY","MEDICAL|B5|DAY",
                    "NOSHOW|B5|HERE","DEPT|B5|HERE","MEDICAL|B5|HERE","MEDICAL|B5|10:45-11:30"):
            candidate = deepcopy(self.s)
            w.daily(candidate,MON,cmd)
            self.assertEqual(len(w.live.missed_sessions(w.project(candidate)[1])), 2 if cmd.endswith("DAY") else 1)
            w.daily(candidate,MON,"RESTORE|B5|HERE")
            self.assertEqual(w.project(candidate)[1],w.project(self.s)[1])

    def test_cover_return_and_close_guard(self):
        self.patient()
        for cmd, expected in (("WINDOW|B1|08:30-11:30",(1,0)),("COVER|B5|11:30",(0,1)),
                              ("WITHDRAW|D6",(1,0)),("RETURN|B1|10:45",(0,0)),("CLEAR|B1|DAY",(0,0))):
            w.daily(self.s, MON, cmd)
            grid, _ = w.project(self.s)
            self.assertEqual((grid.pending_count,grid.route_labels),expected)
            if grid.pending_count:
                with self.assertRaises(RuntimeError):
                    w.close_day(self.s,{},2)
        draft = deepcopy(self.s)
        w.register(draft, "", "Α01")
        w.validate(draft,self.s)

    def test_staff_and_weekly_changes(self):
        pid = self.patient()
        w.change_staff(self.s, "ADD_PT|ΦΘ 02")
        with self.assertRaises(RuntimeError):
            w.change_staff(self.s, "RETIRE_PT|ΦΘ 01")
        key = self.s["programme"][0]["base_entry_id"]
        w.plan(self.s,pid,"ΦΘ","11:30","Τρ-Πε","ΦΘ 02",key)
        w.change_staff(self.s, "RETIRE_PT|ΦΘ 01")
        w.change_staff(self.s, "ADD_STUDENT|Σπουδαστής Α|04/01/2027|31/01/2027|ΦΘ 02|1|0")
        self.assertEqual(w.project(self.s)[0].headers[1],"Σπουδαστής Α")
        w.change_staff(self.s, "END_STUDENT|1")
        self.assertEqual(w.project(self.s,TUE)[0].headers[1],"Φοιτ.1")
        self.assertEqual(w.project(self.s)[0].count,0)
        self.assertEqual(w.project(self.s,TUE)[0].count,1)

    def test_no_retargeting(self):
        pid = self.patient()
        w.daily(self.s, MON, "NOSHOW|B5|HERE")
        other = deepcopy(self.s)
        w.remove_plan(other,pid,other["programme"][0]["base_entry_id"])
        second = w.register(other, "", "Β01")
        w.plan(other,second,"ΦΘ","10:45","Καθ/να","ΦΘ 01")
        with self.assertRaises(RuntimeError):
            w.validate(other,self.s)

    def test_occupied_and_duplicate(self):
        pid = self.patient()
        for other, kind in [(pid,"Εργο"), (w.register(self.s, "", "Α01"),"ΦΘ")]:
            draft = deepcopy(self.s)
            w.plan(draft,other,kind,"10:45","Πα","ΦΘ 01" if kind=="ΦΘ" else "")
            with self.assertRaises(RuntimeError):
                w.validate(draft)
        with self.assertRaises(RuntimeError):
            w.register(self.s,"=1","Α01")

    def test_weekend(self):
        fri = date(2027,1,8)
        self.s = initial(fri)
        self.patient()
        w.daily(self.s,next_day(fri),"MOVE|B5|11:30")
        w.close_day(self.s,{item["sid"]:"DONE" for item in w.sessions(self.s)},2)
        self.assertEqual(w.project(self.s)[0].date,"2027-01-11")
        self.assertEqual(w.project(self.s)[1][0]["treatments"]["ΦΘ"][0]["time"],"11:30")
        self.assertEqual(w.day.DATES[0],date(2026,11,23))

    def test_stale_writer_rejected(self):
        a,b = Store(self.path), Store(self.path)
        a.commit(self.s,"Start")
        with self.assertRaises(RuntimeError):
            b.commit(self.s,"Stale")
        self.assertEqual(len(a.history()),1)

    def test_future_database_refused(self):
        Store(self.path)
        with sqlite3.connect(self.path) as db:
            db.execute("PRAGMA user_version=2")
        db.close()
        with self.assertRaises(RuntimeError):
            Store(self.path)

    def test_import_of_verified_r08_with_daily_change(self):
        from tools import start_fictional_live_master as launcher
        from Tests import test_pilot_master_checkpoint as tests
        case = tests.TestCheckpoint()
        case.setUp()
        self.addCleanup(case.doCleanups)
        source = case.path.read_bytes()
        original = case.facts
        case.facts, base = w.registry.prepare(original)
        file, _ = case.snapshot(("ADMIT|A02|0|0|1|5","MOVE|B3|11:30","TOMORROW","TODAY"),base=base)
        accepted = (MagicMock(),source,original,None,None,())
        with patch.object(launcher,"PARENT",case.path.name), patch.object(launcher,"bind",return_value=accepted):
            state = w.import_snapshot(file, launcher)
        grid, master = w.project(state)
        w.registry.check_example(grid,master,"11:30")
        w.registry.check_example(*w.project(state,date(2026,11,25)),"09:15")
        self.assertEqual(source,case.path.read_bytes())

    def test_r07_snapshot_coverage(self):
        from tools import start_fictional_live_master as launcher
        from Tests import test_pilot_master_checkpoint as tests
        case = tests.TestCheckpoint()
        case.setUp()
        self.addCleanup(case.doCleanups)
        _, _, case.facts, _, _, base = w.large.bind(case.path.parent)
        case.path = case.path.parent / w.large.SEED
        file, _ = case.snapshot(("WINDOW|B1|08:30-11:30","COVER|B5|11:30"),base=base)
        state = w.import_snapshot(file, launcher)
        grid, master = w.project(state)
        self.assertEqual((len(master),grid.pending_count,grid.route_labels),(100,1,1))
        file.write_bytes(file.read_bytes()+b"changed")
        with self.assertRaises(RuntimeError):
            w.import_snapshot(file, launcher)

    def test_failed_render_and_failed_store_keep_current_revision(self):
        from tools import diomil_app as app
        store = Store(self.path)
        store.commit(self.s,"start")
        ui = app.App(None,store,self.s,None,MagicMock(),None,MagicMock())
        draft = deepcopy(self.s)
        w.register(draft,"", "Α02")
        with patch.object(app.live,"render",side_effect=[RuntimeError("busy"), None]) as draw:
            with self.assertRaises(RuntimeError):
                ui.commit(draft,"add")
            self.assertEqual(draw.call_count,2)
        with patch.object(app.live,"render") as draw, patch.object(store,"commit",side_effect=RuntimeError("disk")):
            with self.assertRaises(RuntimeError):
                ui.commit(draft,"add")
            self.assertEqual(draw.call_count,2)
        self.assertEqual(ui.state,Store(self.path).load())
        self.assertEqual(store.revision,1)

    def test_render_empty_workbook_and_cleanup_over_100(self):
        from tools import start_fictional_live_master as launcher
        book, sheet, pt = MagicMock(), MagicMock(), MagicMock()
        book.Worksheets.side_effect = [sheet,pt]
        sheet.UsedRange.Row=1
        sheet.UsedRange.Rows.Count=135
        ranges={}
        sheet.Range.side_effect=lambda addr: ranges.setdefault(addr,MagicMock())
        launcher.render(book,*w.project(self.s))
        ranges['A3:L135'].Clear.assert_called_once()
        self.assertEqual(len(ranges['A2:L2'].Value2),1)

    def test_non_pt_patient_actions_and_final_outcomes(self):
        pid = w.register(self.s,"","A02")
        w.plan(self.s,pid,"Πισίνα","09:15","Καθ/να","")
        w.plan(self.s,pid,"Εργο","11:30","Καθ/να","Εργο Α")
        first,second = w.sessions(self.s)
        for cmd in ("LEAVE|DAY","RESTORE|HERE","DEPT|HERE"):
            self.assertIn("Ασθενής",w.daily(self.s, MON, "SESSION|"+cmd+"|"+first["sid"]))
        w.validate(self.s)
        rows=w.close_day(self.s,{second["sid"]:"DONE"},2)
        self.assertEqual([r["reason"] for r in rows],["DEPT","DONE"])
        self.assertEqual(self.s["closed"][MON.isoformat()]["performed"],1)
        self.assertEqual(len(w.sessions(self.s)),2)

    def test_repeat_history_after_close_and_reopen(self):
        self.patient()
        w.daily(self.s,MON,"MOVE|B5|11:30")
        store=Store(self.path)
        store.commit(self.s,"move")
        results=w.close_day(self.s,{w.sessions(self.s)[0]["sid"]:"NOSHOW"},2)
        store.commit(self.s,"Κλείσιμο "+MON.isoformat(),results)
        reopened=Store(self.path)
        record=reopened.load()["closed"][MON.isoformat()]
        self.assertEqual(reopened.outcomes(record["revision"])[0]["clock"],"11:30")
        self.assertEqual(record["missed"],1)
        self.assertEqual(w.sessions(reopened.read(1))[0]["clock"],"11:30")

    def test_application_commit_and_resume_without_fixture(self):
        from tools import diomil_app as app
        store = Store(self.path)
        store.commit(self.s,"start")
        ui = app.App(None,store,self.s,None,MagicMock(),None,MagicMock())
        with patch.object(app,"form",return_value=["DEMO X","A03","DEMO doctor"]), \
             patch.object(ui,"programme"), patch.object(app.live,"render"):
            ui.patient()
        restored = Store(self.path).load()
        self.assertEqual(restored["patients"][0]["display_name"],"DEMO X")
        self.assertEqual(len(w.project(restored)[1]),1)
        self.assertEqual(len(store.history()),2)
