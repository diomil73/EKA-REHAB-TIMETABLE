"""Portable R06B tests. The workbook serializer stands in for Excel SaveCopyAs."""
import unittest
from unittest.mock import MagicMock
from openpyxl import Workbook
from tools import pilot_master_checkpoint as cp
from tools.start_fictional_live_master import advance
try:
    from Tests import test_day_cover_withdraw_pilot as source
except ModuleNotFoundError:
    import test_day_cover_withdraw_pilot as source


class TestCheckpoint(unittest.TestCase):
    setUp = source.TestWithdraw.setUp

    def snapshot(self, steps=(), corrupt=False):
        rows = source.BASE
        grid, master = cp.project(self.path, self.facts, rows)
        for cmd in steps:
            rows, grid, master = advance(self.path, self.facts, rows, cmd)
        parent = cp.digest(self.path.read_bytes())
        mock = MagicMock()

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
            for row in mock.Worksheets.return_value.Range.return_value.Value2:
                log.append(row)
            w.save(name)
            w.close()

        mock.SaveCopyAs.side_effect = serialize
        dest = cp.save(mock, self.path, parent, source.BASE, rows, grid, master)
        self.assertEqual(cp.digest(self.path.read_bytes()),parent)
        return dest, (rows, grid, master)

    def restore(self, dest):
        return cp.resume(dest,self.path,cp.digest(self.path.read_bytes()),source.BASE,self.facts,advance)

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
        import sys
        from unittest.mock import patch
        from tools import start_fictional_live_master as launcher
        client = MagicMock()
        excel = client.DispatchEx.return_value
        saved = excel.Workbooks.Open.return_value
        app = MagicMock(client=client)

        def new_book(_):
            book = MagicMock()
            master, pt, log = MagicMock(), MagicMock(), MagicMock()
            title = MagicMock()
            master.Range.side_effect = lambda addr: title if addr == "A1" else master.Range.return_value
            book.Worksheets.side_effect = lambda name: {1: master,2: pt,cp.LOG:log}[name]
            book.Worksheets.Add.side_effect = [pt,log]
            def serialize(name):
                wb = Workbook()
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
                saved.Worksheets.side_effect = lambda key: wb_sheet(wb[key])
                saved.ReadOnly = True
            def wb_sheet(sheet):
                ws = MagicMock()
                ws.Range.return_value.Value2 = tuple(sheet.values)
                return ws
            book.SaveCopyAs.side_effect = serialize
            return book

        excel.Workbooks.Add.side_effect = new_book
        bound = (MagicMock(),self.path.read_bytes(),self.facts,None,None,source.BASE)
        with patch.dict(sys.modules,{"win32com":app,"win32com.client":client}), \
             patch.object(launcher,"PARENT",self.path.name), patch.object(launcher,"bind",return_value=bound), \
             patch("builtins.print"):
            launcher.native_check(self.path.parent)
        excel.Quit.assert_called_once()
        saved.Close.assert_called_once_with(SaveChanges=False)
