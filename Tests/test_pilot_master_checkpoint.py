"""Portable R06B tests. The workbook serializer stands in for Excel SaveCopyAs."""
import unittest
from unittest.mock import MagicMock
from openpyxl import Workbook, load_workbook
from tools import pilot_master_checkpoint as cp
from tools.start_fictional_live_master import advance
try:
    from Tests import test_day_cover_withdraw_pilot as source
except ModuleNotFoundError:
    import test_day_cover_withdraw_pilot as source


def com_layout(book, sheets):
    book.Sheets.Count = len(sheets)
    book.Sheets.side_effect = lambda i: sheets[i-1]
    book.Worksheets.side_effect = lambda name: next(s for s in sheets if s.Name == name)


def com_sheet(name, state):
    ws = MagicMock()
    ws.Name = name
    ws.Visible = {"visible": -1, "hidden": 0, "veryHidden": 2}[state]
    return ws


class TestCheckpoint(unittest.TestCase):
    setUp = source.TestWithdraw.setUp

    def snapshot(self, steps=(), corrupt=False, base=source.BASE):
        rows = base
        grid, master = cp.project(self.path, self.facts, rows)
        for cmd in steps:
            rows, grid, master = advance(self.path, self.facts, rows, cmd)
        parent = cp.digest(self.path.read_bytes())
        mock = MagicMock()
        com_layout(mock, [com_sheet(*pair) for pair in cp.LAYOUT])

        def serialize(name):
            w = Workbook()
            w.active.title = "MASTER"
            w.active.append([cp.title(grid)])
            w.active.merge_cells("A1:L1")
            data, work = cp.matrices(grid, master)
            for row in data:
                w.active.append(row)
            pt = w.create_sheet("PT_DAILY")
            for row in work:
                pt.append(row)
            if corrupt:
                pt["B2"] = "DRIFT"
            log = w.create_sheet(cp.LOG)
            log.sheet_state = "veryHidden"
            for row in mock.Worksheets(cp.LOG).Range.return_value.Value2:
                log.append(row)
            w.save(name)
            w.close()

        mock.SaveCopyAs.side_effect = serialize
        dest = cp.save(mock, self.path, parent, base, rows, grid, master)
        self.assertEqual(cp.digest(self.path.read_bytes()),parent)
        return dest, (rows, grid, master)

    def restore(self, dest):
        return cp.resume(dest,self.path,cp.digest(self.path.read_bytes()),source.BASE,self.facts,advance)

    def test_large_absences_save_resume_restore(self):
        from tools import pilot_large_day as large
        from tools.pilot_live_master import cover
        _, raw, self.facts, _, _, base = large.bind(self.path.parent)
        self.path = self.path.parent / large.SEED
        initial = cp.project(self.path, self.facts, base)
        for cmd in ("LEAVE|B5|DAY", "MEDICAL|B5|DAY", "MEDICAL|B5|HERE",
                    "NOSHOW|B5|HERE", "DEPT|B5|HERE"):
            with self.subTest(cmd=cmd):
                preview = cover.preview(self.facts, base, cmd)
                self.assertIn("Ασθενής 002", preview)
                dest, expected = self.snapshot((cmd, "REFRESH"), base=base)
                actual = cp.resume(dest, self.path, cp.digest(raw), base, self.facts, advance)
                self.assertEqual(actual, expected)
                self.assertEqual(len(actual[2][1]["deferred"]), 6 if cmd.endswith("DAY") else 1)
                rows, grid, master = advance(self.path, self.facts, actual[0], "RESTORE|B5|HERE")
                self.assertEqual(cp.matrices(grid, master), cp.matrices(*initial))
                self.assertEqual(master, initial[1])
                self.assertEqual(rows[:-1], actual[0])
                self.assertEqual(rows[-1][1], "RESTORE|B5|HERE")

    def test_large_nine_absences_reopen_and_move(self):
        from tools import pilot_large_day as large
        from tools.pilot_live_master import missed_sessions
        _, raw, self.facts, _, _, base = large.bind(self.path.parent)
        self.path = self.path.parent / large.SEED
        commands = ("MOVE|B5|11:30",) + tuple(f"NOSHOW|{cell}|HERE" for cell in
                    ("B6", "B2", "C2", "C3", "C4", "C5", "C6", "C7", "C8"))
        dest, expected = self.snapshot(commands, base=base)
        actual = cp.resume(dest, self.path, cp.digest(raw), base, self.facts, advance)
        self.assertEqual(actual, expected)
        self.assertEqual(len(missed_sessions(actual[2])), 9)
        self.assertEqual(actual[2][1]["status"], "ΦΘ 11:30 — Δεν προσήλθε")
        _, _, master = advance(self.path, self.facts, actual[0], "RESTORE|B6|HERE")
        self.assertEqual(master[1]["treatments"]["ΦΘ"][0]["time"], "11:30")
        self.assertEqual(len(missed_sessions(master)), 8)

    def test_absence_commands_reject_unlisted_scopes(self):
        for cmd in ("LEAVE|B5|HERE", "DEPT|B5|DAY", "NOSHOW|B5|DAY",
                    "MEDICAL|B9|DAY", "UNKNOWN|B5|HERE", "LEAVE|B5|DAY|EXTRA"):
            self.assertIsNone(cp.R07_ABSENCE.fullmatch(cmd))
            self.assertIsNone(cp.ACTION.fullmatch(cmd))

    def test_withdraw_save_resume_and_rebook(self):
        dest, expected = self.snapshot(source.release.STEPS[:4])
        rows, grid, master = self.restore(dest)
        self.assertEqual((rows,grid,master),expected)
        self.assertEqual((grid.pending_count,grid.route_labels),(1,1))
        rows, grid, master = advance(self.path,self.facts,rows,"COVER|B5|12:15")
        self.assertEqual((grid.pending_count,grid.route_labels),(0,2))
        self.assertEqual(master[1]["treatments"]["ΦΘ"][0]["time"],"12:15")
        self.assertEqual(self.restore(dest), expected)

    def test_two_saves_and_navigation(self):
        first, before = self.snapshot()
        second, after = self.snapshot(("TRANSFER|B2|DAY","TOMORROW"))
        self.assertNotEqual(first,second)
        self.assertEqual(self.restore(first),before)
        rows, grid, master = self.restore(second)
        self.assertEqual((rows,grid,master),after)
        self.assertEqual(advance(self.path,self.facts,rows,"TODAY")[2][0]["status"],"Διακομισμένος")

    def test_modified_snapshot_or_parent(self):
        dest,_ = self.snapshot()
        with self.assertRaises(RuntimeError):
            cp.resume(dest,self.path,"wrong",source.BASE,self.facts,advance)
        dest.write_bytes(dest.read_bytes()+b"changed")
        with self.assertRaises(RuntimeError):
            self.restore(dest)

    def test_reject_bad_grid_before_publication(self):
        with self.assertRaises(RuntimeError):
            self.snapshot(corrupt=True)
        self.assertFalse(list(self.path.parent.glob("EKA_R06B_*.xlsx")))

    def test_reject_incomplete_history_and_unrelated_workbook(self):
        with self.assertRaises(RuntimeError):
            cp.journal("demo",source.BASE,())
        with self.assertRaises(RuntimeError):
            cp.read_book(self.path.read_bytes(),"demo",source.BASE)

    def test_windows_sequence_with_simulated_excel(self):
        self.simulated_excel(False)

    def test_large_windows_sequence_with_simulated_excel(self):
        self.simulated_excel(True)
        self.assertEqual(len(list(self.path.parent.glob("EKA_R07_*.xlsx"))),1)

    def simulated_excel(self, scaled):
        import sys
        from unittest.mock import patch
        from tools import start_fictional_live_master as launcher
        client = MagicMock()
        excel = client.DispatchEx.return_value
        saved = excel.Workbooks.Open.return_value
        app = MagicMock(client=client)

        def new_book(template):
            book = MagicMock()
            wb = load_workbook(template)
            self.assertTrue(wb.template)
            sheets = [com_sheet(s.title,s.sheet_state) for s in wb]
            wb.close()
            com_layout(book, sheets)
            master, pt, log = sheets
            title = MagicMock()
            master.Range.side_effect = lambda addr: title if addr == "A1" else master.Range.return_value
            def serialize(name):
                wb = Workbook()
                if name.endswith("probe.xlsx"):
                    wb.active.title = "MASTER"
                    wb.create_sheet("PT_DAILY")
                    wb.create_sheet(cp.LOG).sheet_state = "veryHidden"
                    wb.save(name)
                    wb.close()
                    return
                wb.active.title = "MASTER"
                data = master.Range.return_value.Value2
                daily = pt.Range.return_value.Value2
                wb.active.append([title.Value2])
                for row in data:
                    wb.active.append(row)
                grid = wb.create_sheet("PT_DAILY")
                for row in daily:
                    grid.append(row)
                sheet = wb.create_sheet(cp.LOG)
                for row in log.Range.return_value.Value2:
                    sheet.append(row)
                sheet.sheet_state = "veryHidden"
                wb.save(name)
                com_layout(saved, [wb_sheet(s) for s in wb])
                saved.ReadOnly = True
            def wb_sheet(sheet):
                ws = com_sheet(sheet.title,sheet.sheet_state)
                ws.Range.return_value.Value2 = tuple(sheet.values)
                return ws
            book.SaveCopyAs.side_effect = serialize
            return book

        excel.Workbooks.Add.side_effect = new_book
        bound = (MagicMock(),self.path.read_bytes(),self.facts,None,None,source.BASE)
        with patch.dict(sys.modules,{"win32com":app,"win32com.client":client}), \
             patch.object(launcher,"PARENT",self.path.name), patch.object(launcher,"bind",return_value=bound), \
             patch("builtins.print"):
            launcher.native_check(self.path.parent, scaled=scaled)
        self.assertEqual(excel.Workbooks.Add.call_count,3)
        excel.Quit.assert_called_once()
        saved.Close.assert_called_once_with(SaveChanges=False)

    def test_strict_sheet_diagnostics(self):
        for bad in (cp.LAYOUT[::-1], cp.LAYOUT[:-1], (*cp.LAYOUT,("Extra","visible")),
                    (*cp.LAYOUT[:2],(cp.LOG,"hidden")), (*cp.LAYOUT[:2],(cp.LOG,"visible")),
                    (("MASTER","hidden"),*cp.LAYOUT[1:])):
            with self.subTest(layout=bad):
                book = MagicMock()
                com_layout(book,[com_sheet(*pair) for pair in bad])
                with self.assertRaisesRegex(RuntimeError, "R06B_LAYOUT.*before save"):
                    cp.native_layout(book, "before save")
                with self.assertRaisesRegex(RuntimeError, "R06B_LAYOUT.*XLSX"):
                    cp.check_layout(bad,"XLSX")
