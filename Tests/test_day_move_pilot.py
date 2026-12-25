"""Fictional R04B exercise, including date isolation and refused requests."""
from dataclasses import replace
from datetime import time
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from tools import start_fictional_day_move_pilot as release
from tools import pilot_day_move as moves
from tools import pilot_day_check as day
try:
    from Tests.test_day_pilot import example
except ModuleNotFoundError:
    from test_day_pilot import example


def event(index, action, n):
    return day.DATES[index].isoformat(), action, "R04_step" + str(n), "2" if index < 2 else "0"


TODAY = event(0, "TODAY", 0)
MOVE = event(0, "MOVE|B5|11:30", 1)
STEPS = (MOVE, event(1, "TOMORROW", 2), event(0, "TODAY", 3), event(0, "REFRESH", 4))


class MoveTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "sample.xlsm"
        self.wb = example()
        self.addCleanup(self.wb.close)
        self.wb[day.SHEET]["C1"] = "Φοιτ.1"
        self.wb.save(self.path)
        self.facts = day.facts(self.path, pt_team=True)

    def cells(self, rows, action=None):
        view = moves.project(self.path, self.facts, rows, action)
        self.assertEqual(len(view.wire().split("\t")), 172)
        return {c.cell: c.value for c in view.cells if c.value}

    def test_move_is_dated_and_reversible(self):
        old = self.cells((TODAY,))
        current = self.cells((TODAY, MOVE))
        self.assertEqual(current, {"B2": old["B2"], "B6": old["B5"]})
        self.assertEqual(self.cells((TODAY, MOVE), "TOMORROW"), old)
        self.assertEqual(self.cells((TODAY, MOVE), "WED"), {})
        self.assertEqual(self.cells((TODAY, *STEPS)), current)
        self.assertEqual(self.cells((TODAY, MOVE), "MOVE|B6|10:45"), old)
        self.assertEqual(self.facts, day.facts(self.path, pt_team=True))

    def test_invalid_moves(self):
        for command in ("MOVE|B5|10:00", "MOVE|B5|08:30", "MOVE|B5|10:45", "MOVE|C5|11:30",
                        "MOVE|B9|11:30", "MOVE|B5|11:31", "MOVE|B6|12:15", "MOVE|B5|11:30|x"):
            with self.subTest(command=command), self.assertRaises(RuntimeError):
                self.cells((TODAY,), command)
        with self.assertRaises(RuntimeError):
            self.cells((), MOVE[1])
        with self.assertRaises(RuntimeError):
            self.cells((TODAY, MOVE), MOVE[1])

    def test_overlap_even_without_provider(self):
        _, week = moves.replay(self.facts, (TODAY,))
        entries, sessions = week[0]
        headers = day.team_headers(self.facts[2], day.DATES[0])[0]
        target = next(e for e in entries if e.start_time == time(10, 45))
        extra = replace(target, treatment="Ανακλινόμενο", therapist_id=None,
                        start_time=time(11, 15), base_entry_id="assignment:other")
        with self.assertRaises(RuntimeError):
            moves.move((entries + (extra,), sessions), day.DATES[0], headers, "B5", "11:30")
        moves.move((entries + (replace(extra, start_time=time(11)),), sessions),
                   day.DATES[0], headers, "B5", "11:30")

    def test_history_roundtrip(self):
        rows = (TODAY, *STEPS)
        for row in rows:
            self.wb[day.LOG].append(row)
        self.wb.save(self.path)
        self.assertEqual(moves.history(self.path), rows)
        self.wb[day.LOG].append(MOVE)
        self.wb.save(self.path)
        with self.assertRaises(RuntimeError):
            moves.history(self.path)

    def test_progress(self):
        for i in range(5):
            self.assertEqual(release.progress(STEPS[:i]), i)
        self.assertEqual(release.progress((event(1, MOVE[1], 1), *STEPS[1:])), 0)
        self.assertEqual(release.progress((*STEPS, event(1, "TOMORROW", 5))), 0)

    def test_bridge(self):
        source = release.source()
        self.assertIn("pilot_day_move.py", source)
        self.assertNotIn("pilot_day_check.py", source)
        self.assertEqual(source.count("ThisWorkbook.SaveCopyAs"), 2)
        self.assertNotIn("ThisWorkbook.Save\n", source)
        self.assertIn("Public Sub " + release.MACRO + "()", source)
        self.assertNotIn("DailyInputJournalApply", source)

    def test_wrong_parent_refused_before_excel(self):
        with self.assertRaises(RuntimeError):
            release.bind(self.path.parent, "DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm")

    def test_partial_resume_from_master(self):
        for i in range(1, 4):
            remaining = STEPS[1:] if i == 1 else STEPS[3:]
            self.assertEqual(release.progress((*STEPS[:i], TODAY, *remaining)), 4)

    def test_worker_staged_copy_and_binding(self):
        from unittest.mock import patch
        import json
        root = self.path.parent
        folder = root / "Excel" / "previews" / "R04_job"
        folder.mkdir(parents=True)
        parent = folder.parent / release.PARENT
        self.wb[day.LOG].append(TODAY)
        self.wb[day.SHEET]["B2"] = "FICTIONAL PATIENT A"
        self.wb[day.SHEET]["B5"] = "DEMO PILOT 01 UPDATED"
        self.wb.save(parent)
        raw = parent.read_bytes()
        (folder / "before.xlsm").write_bytes(raw)
        (folder / "request.txt").write_text(MOVE[1], encoding="utf-8-sig")
        receipt = folder.parent / (parent.stem + "-exercise-accepted.json")
        receipt.write_text(json.dumps(dict(scope=day.PT_SCOPE, workbook=parent.name,
            sha256=day.r1.digest(raw), fictional_only=True, production_acceptance=False)))
        with patch.object(moves, "ROOT", root), patch.object(day.r1, "validate_package"):
            self.assertEqual(moves.main(folder), 0)
            plan = folder / "plan.txt"
            wire = plan.read_text(encoding="utf-8-sig")
            self.assertEqual(wire, moves.project(parent, self.facts, (TODAY,), MOVE[1]).wire())
            self.assertEqual(parent.read_bytes(), raw)
            plan.unlink()
            parent.write_bytes(raw + b"tamper")
            self.assertEqual(moves.main(folder), 2)
            self.assertFalse(plan.exists())

    def test_literal_clocks_survive_save_and_move(self):
        from types import SimpleNamespace
        cells = {}
        for _, first, last in day.THERAPIST_DAILY_BLOCKS:
            for i, t in enumerate(day.THERAPIST_DAILY_TIMES, first):
                label = t.strftime("%H:%M")
                cells[f"A{i}"] = SimpleNamespace(HasFormula=False,
                    Value2=(t.hour * 60 + t.minute) / 1440, Text=label)
        sheet = SimpleNamespace(Range=cells.__getitem__)
        release.daily_clocks(sheet, install=True)
        for address, cell in cells.items():
            self.assertEqual(cell.NumberFormat, "@")
            self.wb[day.SHEET][address] = cell.Value2
        self.wb.save(self.path)
        self.assertEqual(day.facts(self.path, pt_team=True), self.facts)
        self.assertEqual(self.cells((TODAY, MOVE))["B6"], "DEMO PILOT 01 UPDATED")
        release.daily_clocks(sheet)
        cells["A15"].Text = "hh:mm"
        with self.assertRaisesRegex(RuntimeError, "A15"):
            release.daily_clocks(sheet)

    def test_clock_mismatch_is_not_overwritten(self):
        from types import SimpleNamespace
        cell = SimpleNamespace(HasFormula=False, Value2="09:15")
        with self.assertRaisesRegex(RuntimeError, "Unexpected clock at A2"):
            release.daily_clocks(SimpleNamespace(Range=lambda _: cell), install=True)
        self.assertEqual(cell.Value2, "09:15")

    def test_partial_diagnostic(self):
        from contextlib import redirect_stdout
        from io import StringIO
        output = StringIO()
        with redirect_stdout(output):
            self.assertEqual(release.report_steps((TODAY, *STEPS[:2]), "PREVIOUS_R04B"), 2)
        self.assertIn("PREVIOUS_R04B_EVENT=2026-11-23 MOVE|B5|11:30", output.getvalue())
        self.assertIn("PREVIOUS_R04B_COMPLETED=2/4 NEXT=TODAY", output.getvalue())
