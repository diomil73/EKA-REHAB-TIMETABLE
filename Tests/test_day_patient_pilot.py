"""R04C dated patient events, reopening, recovery and parent isolation."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from tools import start_fictional_day_patient_pilot as release
from tools import pilot_day_patient as patient
try:
    from Tests.test_day_move_pilot import TODAY, STEPS, event, example
except ModuleNotFoundError:
    from test_day_move_pilot import TODAY, STEPS, event, example

day, moves = patient.day, patient.moves
BASE = (TODAY, *STEPS, event(0, "REFRESH", 5))
ROWS = tuple(event(int(i in (1, 2, 5, 6, 7)), action, i+6) for i, action in enumerate(release.STEPS))


class TestPatientDay(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.folder = self.root / "Excel" / "previews" / "R04_job"
        self.folder.mkdir(parents=True)
        self.path = self.folder.parent / patient.PARENT
        self.book = example()
        self.addCleanup(self.book.close)
        grid = self.book[day.SHEET]
        grid["C1"] = "Φοιτ.1"
        grid["B2"] = "FICTIONAL PATIENT A"
        grid["B5"] = "DEMO PILOT 01 UPDATED"
        self.book[day.LOG].append(TODAY)
        self.save_parent(moves.PARENT, day.PT_SCOPE)
        grid["B5"] = None
        grid["B6"] = "DEMO PILOT 01 UPDATED"
        for row in BASE[1:]:
            self.book[day.LOG].append(row)
        self.save_parent(patient.PARENT, "PT_MOVE_2")
        self.facts = day.facts(self.path, pt_team=True)

    def save_parent(self, name, scope):
        path = self.folder.parent / name
        self.book.save(path)
        path.with_name(path.stem+"-exercise-accepted.json").write_text(json.dumps(dict(
            scope=scope, workbook=name, sha256=day.r1.digest(path.read_bytes()),
            fictional_only=True, production_acceptance=False, dated_move=True, parent=moves.PARENT)))

    def test_round_trip(self):
        for i, marker in enumerate(("Διακομισμένος", "", "Αναβολή τμήματος", "Διακομισμένος", "",
                                    "Αναβολή τμήματος", "Αναβολή τμήματος", ""), 1):
            view = patient.project(self.path, self.facts, BASE+ROWS[:i])
            cells = {c.cell:c.value for c in view.cells}
            self.assertEqual(len(view.wire().split("\t")), 214)
            self.assertEqual(cells["B2"], "FICTIONAL PATIENT A")
            cell = "B5" if view.index else "B6"
            self.assertTrue(cells[cell].startswith(marker or "DEMO"))
            self.assertEqual(view.marked, int(bool(marker)))
            self.assertEqual(view.struck, (cell,) if marker else ())
        self.assertEqual(view.history_fields[4], "Επαναφέρθηκε")
        self.assertEqual(patient.project(self.path, self.facts, BASE+ROWS, "TODAY").index, 1)
        self.assertEqual(patient.project(self.path, self.facts, BASE+ROWS, "TOMORROW").index, 2)
        self.assertEqual(patient.replay(self.facts, BASE+ROWS)[1], moves.replay(self.facts, BASE)[1])

    def test_tomorrow_then_today_is_one_service_date(self):
        before = BASE + ROWS[:5]
        after = BASE + ROWS[:6]
        self.assertEqual(patient.project(self.path, self.facts, before, "TOMORROW").history_fields,
                         patient.project(self.path, self.facts, after, "TODAY").history_fields)
        self.assertEqual(patient.project(self.path, self.facts, after, "WED").index, 0)
        self.assertEqual(patient.project(self.path, self.facts, after, "WED").marked, 0)
        wrong = BASE + ROWS[:6] + (event(0, "TODAY", 50),)
        with self.assertRaises(RuntimeError):
            patient.replay(self.facts, wrong)

    def test_preview_and_group_restore(self):
        msg = patient.preview(self.facts, BASE, "TRANSFER|B6|DAY")
        self.assertIn("10:00   Εργο", msg)
        self.assertIn("11:30   ΦΘ", msg)
        rows = BASE + (event(0, "MEDICAL|B6|10:05-10:20", 6), event(0, "NOSHOW|B6|HERE", 7))
        _, _, active, edits = patient.replay(self.facts, rows)
        self.assertEqual(len(active), 2)
        self.assertEqual(edits[0].sessions[0].treatment, "Εργο")
        self.assertEqual(edits[1].reason, "patient_no_show")
        self.assertEqual(patient.replay(self.facts, rows, "UNDO|11000000")[2], {})
        self.assertEqual(len(patient.replay(self.facts, rows, "UNDO|01000000")[2]), 1)

    def test_reject_bad_edits(self):
        for n, cmd in ((0,"RESTORE|B6|HERE"), (0,"TRANSFER|B5|DAY"), (1,"DEPT|B6|PT"),
                       (1,"MOVE|B6|10:45"), (2,"UNDO|10000000"), (0,"CANCEL|B6|x")):
            with self.assertRaises((RuntimeError, ValueError)):
                patient.replay(self.facts, BASE+ROWS[:n], cmd)

    def test_resume_and_navigation(self):
        for i in range(9):
            self.assertEqual(release.progress(ROWS[:i]+(TODAY,)+ROWS[i:]), 8)
        self.assertEqual(release.progress(ROWS+(ROWS[1],TODAY)), 8)
        self.assertEqual(release.progress(ROWS[:-1]), 7)
        self.assertEqual(release.progress(ROWS[1:]), 0)

    def test_providerless_robotics_and_pm(self):
        from dataclasses import replace
        from tools.pilot_patient_effects import decide, planned, Programme
        from datetime import time
        week = moves.replay(self.facts, BASE)[1]
        am = planned(week[0][0], day.DATES[0])
        pt = next(s for s in am if s.start == time(11,30))
        ot = replace(next(s for s in am if s.patient_id == pt.patient_id and s != pt), therapist_id=None)
        robot = replace(pt, session_id="robot", treatment="Ρομποτικό", start=time(9), end=time(9,45))
        pm = replace(pt, session_id="pm", programme=Programme.AFTERNOON)
        schedule = (pt, ot, robot, pm)
        for cmd, selector, expected in (("TRANSFER","DAY",schedule), ("LEAVE","DAY",schedule),
                ("DEPT","BOTH",(pt,robot)), ("DEPT","PT",(pt,)), ("DEPT","ROBOT",(robot,)),
                ("MEDICAL","09:50-10:30",(ot,)), ("MEDICAL","HERE",(pt,)), ("MEDICAL","DAY",schedule)):
            self.assertEqual(decide(schedule, pt, cmd, selector, {}, 1).sessions, expected)

    def test_worker_and_history(self):
        raw = self.path.read_bytes()
        (self.folder/"before.xlsm").write_bytes(raw)
        (self.folder/"request.txt").write_text("TRANSFER|B6|DAY", encoding="utf-8-sig")
        with patch.object(moves, "ROOT", self.root), patch.object(day.r1, "validate_package"):
            self.assertEqual(moves.main(self.folder, engine=patient), 0)
            plan = self.folder/"plan.txt"
            self.assertEqual(plan.read_text(encoding="utf-8-sig"),
                             patient.project(self.path, self.facts, BASE+ROWS[:1]).wire())
            self.assertEqual(self.path.read_bytes(), raw)
            plan.unlink()
            self.path.write_bytes(raw+b"tamper")
            self.assertEqual(moves.main(self.folder, engine=patient), 2)
            self.assertFalse(plan.exists())
        for row in ROWS:
            self.book[day.LOG].append(row)
        self.book.save(self.path)
        self.assertEqual(patient.history(self.path), BASE+ROWS)
        with self.assertRaises(RuntimeError):
            moves.history(self.path)

    def test_controls(self):
        code = release.source()
        self.assertIn("pilot_day_patient.py", code)
        self.assertNotIn("pilot_day_move.py", code)
        self.assertIn("PilotMoveTodayOnly", code)
        for _, macro in release.panel.EXTRA:
            self.assertIn("Public Sub "+macro+"()", code)
        self.assertNotIn("DailyInputJournalApply", code)
        self.assertNotIn("ThisWorkbook.Save\n", code)

    def test_persisted_evidence_and_tamper(self):
        from types import SimpleNamespace
        path = self.path.parent / "test.xlsm"
        path.write_bytes(self.path.read_bytes())
        for i, row in enumerate(ROWS):
            _, action, folder, _ = row
            stage = path.parent / folder
            stage.mkdir()
            (stage/"before.xlsm").write_bytes(path.read_bytes())
            (stage/"request.txt").write_text(action, encoding="utf-8-sig")
            view = patient.project(path, self.facts, BASE+ROWS[:i], action)
            (stage/"plan.txt").write_text(view.wire(), encoding="utf-8-sig")
            for c in view.cells:
                self.book[day.SHEET][c.cell] = c.value
            from openpyxl.styles import Font
            grid = self.book[day.SHEET]
            grid["B20"] = "Αλλαγές " + view.date
            for j, value in enumerate(view.history_fields):
                grid.cell(22+j//5, 2+j%5).value = value
            for c in view.cells:
                grid[c.cell].font = Font(strike=c.cell in view.struck)
            self.book[day.LOG].append(row)
            self.book.save(path)
            (stage/"staged.xlsm").write_bytes(path.read_bytes())
        native = SimpleNamespace(workbook_sha256=day.r1.digest(path.read_bytes()), occupied_grid_cells=2)
        with patch.object(day.r1, "validate_package"), patch.object(day.r2, "assert_application_contract"), \
             patch.object(day.r1, "open_native"), \
             patch.object(release.parent.r4, "verify_therapist_daily_native_readonly", return_value=native):
            _, history, done = release.verify(path, self.facts, None, None, BASE)
            self.assertEqual((len(history), done), (8, 8))
            (stage/"request.txt").write_text("TRANSFER|B6|DAY", encoding="utf-8-sig")
            with self.assertRaisesRegex(RuntimeError, "calculated programme differs"):
                release.verify(path, self.facts, None, None, BASE)

    def test_native_editor_operator_spacing(self):
        code = release.source()
        formatted = code.replace("21+n", "21 + n").replace("21+i", "21 + i")
        self.assertIn("Cells(21 + n, 6)", code)
        self.assertIn("Cells(21 + i, 6)", code)
        self.assertNotIn('Case "1":', code)
        release.parent.verify_module(code, formatted.replace("\n", "\r\n"), "R04C")

    def test_module_mismatch_reports_location_and_rejects_changed_literal(self):
        code = release.source()
        for old, new in (("21 + n", "21+n"), ('"TRANSFER"', '"transfer"'), ("21 + i", "22 + i")):
            line = code[:code.index(old)].count("\n")+1
            with self.assertRaisesRegex(RuntimeError, f"R04C VBA readback mismatch MODULE=modPilotDay LINE={line} COLUMN="):
                release.parent.verify_module(code, code.replace(old, new, 1), "R04C")
