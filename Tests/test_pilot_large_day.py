"""Portable R07 projection, roster, checkpoint and toolbar checks."""
from pathlib import Path
import tempfile
import unittest
from tools import pilot_large_day as large
from tools.start_fictional_live_master import advance, project, matrices, accepted, checkpoint


class LargeTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / large.SEED
        self.evidence,self.raw,self.facts,_,_,self.base = large.bind(self.path.parent)
        self.rows = self.base

    def step(self, cmd):
        self.rows, grid, master = advance(self.path,self.facts,self.rows,cmd)
        return grid, master

    def test_ninth_absence_preserves_first_and_restore(self):
        from tools.pilot_live_master import missed_sessions
        cells = ("B2", "B5", "C2", "C3", "C4", "C5", "C6", "C7", "C8")
        date = self.base[0][0]
        self.rows += tuple((date, f"NOSHOW|{cell}|HERE", f"R04_memory{i}", "100")
                           for i, cell in enumerate(cells[:-1], 1))
        grid, master = self.step("NOSHOW|C8|HERE")
        self.assertEqual(len(missed_sessions(master)), 9)
        self.assertEqual(len(grid.history_fields), 40)
        self.assertEqual(len(checkpoint.journal("demo", self.base, self.rows)), 11)
        self.assertIn("B2", grid.struck)
        self.assertIn("C8", grid.struck)
        restored, after = self.step("RESTORE|B2|HERE")
        self.assertNotIn("B2", restored.struck)
        self.assertIn("C8", restored.struck)
        self.assertEqual(len(missed_sessions(after)), 8)

    def test_absence_dialog_selection_and_cancel(self):
        from unittest.mock import MagicMock
        from tools.start_fictional_live_master import choose_absence
        for button, expected in (("Δεν προσήλθε", "NOSHOW|B5|HERE"), ("Ακύρωση", None)):
            tk, panel = MagicMock(), MagicMock()
            panel.winfo_rooty.return_value = 500
            tk.Toplevel.return_value.winfo_reqheight.return_value = 220
            def click(dialog):
                actions = {c.kwargs["text"]: c.kwargs["command"] for c in tk.Button.call_args_list}
                actions[button]()
            panel.wait_window.side_effect = click
            self.assertEqual(choose_absence(tk, panel, "ABSENCE_SESSION", "B5"), expected)

    def test_scale_and_week(self):
        for cmd, count in (("TODAY",600),("TOMORROW",500),("WED",500),("THU",600),("FRI",500)):
            grid, master = self.step(cmd)
            self.assertEqual(len(master),100)
            self.assertEqual(grid.count,100)
            self.assertEqual(sum(bool(c.value) for c in grid.cells),100)
            self.assertEqual(sum(len(v) for row in master for v in row["treatments"].values()),count)
            self.assertTrue(all("✚ Ιατρός" in r["patient"] for r in master))
        with self.assertRaises(ValueError):
            self.step("WINDOW|B1|08:30-11:30")
        self.evidence.unchanged()

    def test_excel_owned_absence_dialog(self):
        from tools.start_fictional_live_master import session_input
        from unittest.mock import MagicMock
        app, missing = MagicMock(), object()
        app.InputBox.side_effect = [False, " 08:30–11:30 ", "12:15"]
        self.assertIsNone(session_input(app, "WINDOW", "Από–έως", missing))
        app.InputBox.assert_called_once_with("Από–έως", "ΕΚΑ • Απουσία ΦΘ", "08:30-11:30",
                                             missing, missing, missing, missing, 2)
        period = session_input(app, "WINDOW", "Από–έως", missing)
        grid, _ = self.step("WINDOW|B1|" + period)
        self.assertEqual((grid.pending_count, grid.route_labels), (2, 0))
        self.assertEqual(session_input(app, "COVER", "Ώρα", missing), "12:15")
        self.assertEqual(app.InputBox.call_args.args[2], "")
        app.ActiveCell.Select.assert_not_called()

    def test_two_covers(self):
        initial = project(self.path,self.facts,self.base)
        for cmd, counts in zip(accepted.STEPS,[(2,0),(1,1),(0,2),(1,1),(1,1),(0,2),(0,0)],strict=True):
            grid,master = self.step(cmd)
            self.assertEqual((grid.pending_count,grid.route_labels),counts)
            self.assertEqual(master[2:],initial[1][2:])
            for r, old in zip(master[:2],initial[1][:2]):
                for k,v in old["treatments"].items():
                    if k != "ΦΘ":
                        self.assertEqual(r["treatments"][k],v)
            if cmd == "COVER|B5|12:15":
                data, daily = matrices(grid,master)
                self.assertIn("Ασθενής 002",daily[4][1])
                self.assertIn("12:15",daily[4][1])
                self.assertIn("12:15",data[2][2])
                self.assertEqual(daily[9][3],"Αναπλήρωση")
        self.assertEqual(master,initial[1])

    def test_lower_block(self):
        grid, _ = self.step("WINDOW|B11|08:30-09:15")
        self.assertEqual(grid.pending_count,1)
        grid, _ = self.step("COVER|B12|08:30")
        daily = matrices(grid,_)[1]
        self.assertIn("→",daily[11][1])
        self.assertIn("ΑΝΑΠΛ.",daily[1][3])
        self.assertNotIn("→",daily[1][1])
        self.assertEqual(self.step("WITHDRAW|D2")[0].pending_count,1)
        self.assertEqual(self.step("CLEAR|B11|DAY")[0].pending_count,0)

    def test_toolbar(self):
        step = large.toolbar_transition
        self.assertEqual(step(None,"D10"),("COVER",None))
        self.assertEqual(step("COVER","B12"),(None,"COVER"))
        self.assertEqual(step("COVER","B11"),(None,None))
        self.assertEqual(step("CLEAR","B11"),(None,"CLEAR"))
        self.assertEqual(step("CLEAR","K9"),(None,"CANCEL"))
        self.assertEqual(step(None,"B2"),(None,None))
        self.assertEqual(step(None,"F9"),(None,"TOMORROW"))

    def test_navigation_limit_and_legacy_toolbar(self):
        for addr, menu in (("G9", "ABSENCE_DAY"), ("H9", "ABSENCE_SESSION")):
            self.assertEqual(large.toolbar_transition(None, addr), (menu, None))
            self.assertEqual(large.toolbar_transition(menu, "B12"), (None, menu))
            self.assertEqual(large.toolbar_transition(menu, "B11"), (None, None))
            self.assertIsNone(large.absence_command(menu, "B5", None))
            for label, action, scope in large.ABSENCE_CHOICES[menu]:
                cmd = large.absence_command(menu, "B5", label)
                self.assertEqual(cmd, f"{action}|B5|{scope}")
                self.assertTrue(checkpoint.R07_ABSENCE.fullmatch(cmd))
        self.assertFalse({"THU", "FRI"} & {op for _, op in large.COMMANDS.values()})
        grid, master = self.step("WINDOW|B1|08:30-11:30")
        grid, master = self.step("RETURN|B1|10:45")
        data, work = matrices(grid, master)
        self.assertEqual(work[8][6:8], ("Όλη η ημέρα", "Μία συνεδρία"))
        header = (checkpoint.title(grid),) + ("",)*11
        blank = work[8][:6] + ("", "") + work[8][8:]
        previous = ((header, *data), work[:8] + (blank,) + work[9:])
        checkpoint.verify_views(previous, grid, master, legacy_toolbar=True)
        with self.assertRaises(RuntimeError):
            checkpoint.verify_views(previous, grid, master)
        mixed = work[8][:6] + ("", "Παρασκευή") + work[8][8:]
        with self.assertRaises(RuntimeError):
            checkpoint.verify_views(((header, *data), work[:8] + (mixed,) + work[9:]),
                                    grid, master, legacy_toolbar=True)
        old = work[8][:6] + ("Πέμπτη", "Παρασκευή") + work[8][8:]
        sheets = ((header, *data), work[:8] + (old,) + work[9:])
        checkpoint.verify_views(sheets, grid, master, legacy_toolbar=True)
        with self.assertRaises(RuntimeError):
            checkpoint.verify_views(sheets, grid, master)
        with self.assertRaises(RuntimeError):
            checkpoint.verify_views(((header, *data[:-1]), sheets[1]), grid, master, legacy_toolbar=True)
        for cmd, expected in (("TOMORROW",0), ("TODAY",1), ("REFRESH",1)):
            grid, _ = self.step(cmd)
            self.assertEqual((grid.pending_count, grid.route_labels), (expected, 0))

    def test_tomorrow_busy_retries_same_projection(self):
        from tools import start_fictional_live_master as live
        from unittest.mock import patch
        def busy(code):
            exc = RuntimeError("Excel busy")
            exc.hresult = code
            return exc
        original = self.rows
        with patch.object(live, "_draw", side_effect=[busy(-2147418111), busy(-2146777998), None]) as draw, \
                patch.object(live.time, "sleep") as pause:
            grid, master = self.step("TOMORROW")
            live.render(None, grid, master)
            self.assertEqual(len(self.rows), len(original) + 1)
            self.assertEqual(draw.call_count, 3)
            self.assertEqual(pause.call_count, 2)
            for args in draw.call_args_list:
                self.assertIs(args.args[1], grid)
                self.assertIs(args.args[2], master)
        for error, count in [(busy(-2146777998), len(live.RETRY_DELAYS)+1),
                             (ValueError("Invalid data"), 1)]:
            with patch.object(live, "_draw", side_effect=error) as draw, patch.object(live.time, "sleep"):
                with self.assertRaises(type(error)):
                    live.render(None, grid, master)
                self.assertEqual(draw.call_count, count)

    def test_failed_draw_reprotects_both_sheets(self):
        from tools import start_fictional_live_master as live
        from unittest.mock import MagicMock, patch
        grid, master = self.step("TOMORROW")
        book, sheet, pt = MagicMock(), MagicMock(), MagicMock()
        book.Application.ScreenUpdating = True
        book.Worksheets.side_effect = [sheet, pt]
        pt.Range.side_effect = ValueError("failed draw")
        with patch.object(live, "matrices", return_value=((("A",),), ())):
            with self.assertRaisesRegex(ValueError, "failed draw"):
                live.render(book, grid, master)
        for ws in (sheet, pt):
            ws.Protect.assert_called_once_with()
        self.assertTrue(book.Application.ScreenUpdating)

    def test_master_medical_window_keeps_moved_time_as_inactive(self):
        from tools.start_fictional_live_master import style_deferrals
        from unittest.mock import MagicMock
        self.step("WINDOW|B1|08:30-11:30")
        self.step("RETURN|B1|10:45")
        _, before = self.step("MOVE|B5|11:30")
        for cmd in ("MEDICAL|B6|11:30-12:15", "REFRESH"):
            grid, master = self.step(cmd)
            self.assertEqual((grid.pending_count, grid.route_labels), (1, 0))
            self.assertFalse(master[1]["treatments"]["ΦΘ"])
            self.assertEqual(master[1]["status"], "ΦΘ 11:30 — Ιατρική αναβολή")
            data, work = matrices(grid, master)
            self.assertEqual(data[2][2], "11:30\nΦΘ 01")
            self.assertEqual(data[2][:-1], matrices(grid, before)[0][2][:-1])
            self.assertEqual(data[1][2], "08:30\nΦΘ 01")
            sheet = MagicMock()
            style_deferrals(sheet, master)
            sheet.Cells.assert_any_call(3, 3)
            sheet.Cells.assert_any_call(4, 3)
            self.assertIs(sheet.Cells.return_value.Font.Strikethrough, True)
            self.assertEqual(sheet.Cells.return_value.Font.Color, 0x0000CC)
        old, _ = matrices(grid, [dict(r, status=r["legacy_status"], deferred={}) for r in master])
        sheets = (((checkpoint.title(grid),) + ("",)*11, *old), work)
        checkpoint.verify_views(sheets, grid, master, legacy_toolbar=True)
        with self.assertRaises(RuntimeError):
            checkpoint.verify_views(sheets, grid, master)
        _, tomorrow = self.step("TOMORROW")
        self.assertNotIn("deferred", tomorrow[1])
        _, today = self.step("TODAY")
        self.assertEqual(today, master)
        _, restored = self.step("RESTORE|B6|HERE")
        self.assertEqual(restored, before)

    def test_all_day_and_single_absences_keep_only_assigned_slots(self):
        for op in ("TRANSFER|B5|DAY", "LEAVE|B5|DAY", "MEDICAL|B5|DAY",
                   "MEDICAL|B5|HERE", "DEPT|B5|HERE", "NOSHOW|B5|HERE"):
            with self.subTest(op=op):
                self.rows = self.base
                _, initial = project(self.path, self.facts, self.base)
                grid, master = self.step(op)
                expected = {k for k, v in initial[1]["treatments"].items() if v}
                if not op.endswith("DAY"):
                    expected = {"ΦΘ"}
                self.assertEqual(set(master[1]["deferred"]), expected)
                self.assertTrue(all(not master[1]["treatments"][k] for k in expected))
                self.assertEqual(matrices(grid, master)[0][2][2:-1],
                                 matrices(grid, initial)[0][2][2:-1])
                self.assertEqual(master[0], initial[0])
                self.assertEqual(self.step("RESTORE|B5|HERE")[1], initial)

    def test_pending_cover_withdrawal_and_return_master_marks(self):
        for cmd, marked, value in [
            ("WINDOW|B1|08:30-11:30", True, "10:45\nΦΘ 01"),
            ("COVER|B5|11:30", False, "11:30\nDEMO COVER PT"),
            ("WITHDRAW|D6", True, "10:45\nΦΘ 01"),
            ("CLEAR|B1|DAY", False, "10:45\nΦΘ 01"),
        ]:
            grid, master = self.step(cmd)
            self.assertEqual("ΦΘ" in master[1].get("deferred", {}), marked)
            self.assertEqual(matrices(grid, master)[0][2][2], value)

    def test_treatment_reason_survives_refresh_and_does_not_count_pending(self):
        from tools.pilot_live_master import missed_sessions
        self.step("WINDOW|B1|08:30-11:30")
        self.step("RETURN|B1|10:45")
        self.step("MOVE|B5|11:30")
        for cmd in ("MEDICAL|B6|11:30-12:15", "REFRESH", "REFRESH"):
            grid, master = self.step(cmd)
            self.assertEqual(master[0]["status"], "ΦΘ 08:30 — Εκκρεμεί αναπλήρωση")
            self.assertEqual(master[1]["status"], "ΦΘ 11:30 — Ιατρική αναβολή")
            self.assertEqual(master[2]["status"], "Στο πρόγραμμα")
            self.assertEqual(list(missed_sessions(master).values()),
                             [("R07-002", grid.date, "ΦΘ", "MEDICAL")])
        _, restored = self.step("RESTORE|B6|HERE")
        self.assertFalse(missed_sessions(restored))
        self.assertEqual(restored[1]["status"], "Στο πρόγραμμα")

    def test_full_day_counts_each_treatment_once(self):
        from tools.pilot_live_master import missed_sessions
        _, master = self.step("TRANSFER|B5|DAY")
        self.assertEqual(master[1]["status"], "Διακομιδή — Όλη η ημέρα")
        records = list(missed_sessions(master).values())
        self.assertEqual(len(records), 6)
        self.assertEqual(sum(r[2] == "ΦΘ" for r in records), 1)
        self.assertTrue(all(r[3] == "TRANSFER" for r in records))

    def test_strike_only_one_of_two_appointments_in_one_cell(self):
        from tools.start_fictional_live_master import style_deferrals
        from unittest.mock import MagicMock
        sheet = MagicMock()
        row = dict(treatments={"ΦΘ":[dict(time="08:30", therapist="ΦΘ 01")]},
                   deferred={"ΦΘ":[dict(time="11:30", therapist="ΦΘ 02")]})
        style_deferrals(sheet, [row])
        cell = sheet.Cells.return_value
        cell.GetCharacters.assert_called_once_with(13, 11)
        self.assertIs(cell.GetCharacters.return_value.Font.Strikethrough, True)
        self.assertIsNot(cell.Font.Strikethrough, True)

    def test_isolation(self):
        self.assertEqual(checkpoint.prefix(self.path),"EKA_R07_")
        self.path.write_bytes(b"changed")
        with self.assertRaises(RuntimeError):
            large.bind(self.path.parent)

    def test_master_initial_position_and_return(self):
        from tools.start_fictional_live_master import position_master
        from unittest.mock import MagicMock

        class Window:
            def __init__(self, fit):
                self.fit = fit

            @property
            def Zoom(self):
                return self.current

            @Zoom.setter
            def Zoom(self, value):
                self.current = self.fit if value is True else value

        for fit, expected in ((55,65),(73,73),(110,110)):
            sheet, window = MagicMock(), Window(fit)
            position_master(window, sheet, fit=True)
            self.assertEqual((window.Zoom,window.SplitColumn,window.SplitRow),(expected,2,2))
            self.assertTrue(window.FreezePanes)
            self.assertEqual((window.ScrollColumn,window.ScrollRow),(3,3))
            window.ScrollColumn,window.ScrollRow,window.Zoom = 5,66,92
            position_master(window,sheet)
            self.assertEqual((window.ScrollColumn,window.ScrollRow,window.Zoom),(3,66,92))

    def test_restore_down_repairs_chrome_without_navigation(self):
        from tools.start_fictional_live_master import ApplicationView
        from unittest.mock import MagicMock
        from types import SimpleNamespace
        book = MagicMock(Name="Demo")
        window = book.Windows.return_value
        window.Zoom, window.ScrollRow = 82, 12
        app = SimpleNamespace(WindowState=-4140, ActiveWorkbook=book,
                              DisplayFullScreen=False, DisplayFormulaBar=True,
                              DisplayStatusBar=True, Caption="Excel", StatusBar=False)
        view = ApplicationView(app, book)
        view.maintain()
        self.assertFalse(app.DisplayFullScreen)
        self.assertEqual(app.WindowState, -4140)
        app.WindowState = -4143
        app.ActiveWorkbook = SimpleNamespace(Name="Other")
        view.maintain()
        self.assertFalse(app.DisplayFullScreen)
        app.ActiveWorkbook = book
        view.maintain()
        self.assertFalse(app.DisplayFullScreen)
        self.assertEqual(app.WindowState, -4143)
        self.assertFalse(app.DisplayFormulaBar or app.DisplayStatusBar)
        self.assertFalse(window.DisplayGridlines or window.DisplayHeadings or window.DisplayWorkbookTabs)
        app.WindowState = -4137
        view.maintain()
        window.DisplayHeadings = True
        view.maintain()
        self.assertFalse(window.DisplayHeadings)
        self.assertEqual((window.Zoom, window.ScrollRow), (82, 12))
        window.Activate.assert_not_called()
        book.Activate.assert_not_called()

    def test_windowed_ribbon_is_hidden_once_and_restored_on_exit(self):
        from tools.start_fictional_live_master import ApplicationView
        from unittest.mock import MagicMock, call
        app, book = MagicMock(), MagicMock()
        app.DisplayFullScreen = False
        app.ActiveWorkbook = book
        ribbon = app.CommandBars.return_value
        ribbon.Visible = True
        app.ExecuteExcel4Macro.side_effect = lambda cmd: setattr(ribbon, "Visible", cmd.endswith("1)"))
        view = ApplicationView(app, book)
        view.show(MagicMock(), None)
        self.assertFalse(ribbon.Visible)
        for state in (-4143, -4143, -4140, -4143, -4137):
            app.WindowState = state
            view.maintain()
            self.assertEqual(app.WindowState, state)
            self.assertFalse(app.DisplayFullScreen)
        view.restore()
        self.assertTrue(ribbon.Visible)
        self.assertEqual(app.ExecuteExcel4Macro.call_args_list, [
            call('SHOW.TOOLBAR("Ribbon",0)'), call('SHOW.TOOLBAR("Ribbon",1)')])

    def test_ribbon_locale_and_formula_rejection(self):
        from tools.start_fictional_live_master import ApplicationView
        from unittest.mock import MagicMock, call
        for rejected in (False, True):
            app = MagicMock()
            app.International.return_value = ";"
            ribbon = app.CommandBars.return_value
            ribbon.Visible = True
            def command(cmd):
                if rejected and ";" in cmd:
                    exc = RuntimeError("formula")
                    exc.excepinfo = (0, "Excel", "formula", None, 0, -2146827284)
                    raise exc
                ribbon.Visible = cmd.endswith("1)")
            app.ExecuteExcel4Macro.side_effect = command
            view = ApplicationView(app, MagicMock())
            view._hide_ribbon()
            self.assertFalse(ribbon.Visible)
            view.restore()
            self.assertTrue(ribbon.Visible)
            calls = [call('SHOW.TOOLBAR("Ribbon";0)')]
            if rejected:
                calls.append(call('SHOW.TOOLBAR("Ribbon",0)'))
            calls.append(call('SHOW.TOOLBAR("Ribbon",1)' if rejected else 'SHOW.TOOLBAR("Ribbon";1)'))
            self.assertEqual(app.ExecuteExcel4Macro.call_args_list, calls)

    def test_application_view_and_snapshot(self):
        from tools.start_fictional_live_master import ApplicationView
        from unittest.mock import MagicMock, patch
        from types import SimpleNamespace
        app = SimpleNamespace(WindowState=-4143, DisplayFullScreen=False,
                              DisplayFormulaBar=True, DisplayStatusBar=True,
                              Caption="Excel", StatusBar=False)
        app.CommandBars = MagicMock()
        app.ExecuteExcel4Macro = MagicMock(side_effect=RuntimeError("Unavailable"))
        original = vars(app).copy()
        book, sheet, pt = MagicMock(), MagicMock(), MagicMock()
        window = book.Windows.return_value
        view = ApplicationView(app, book)
        states = []
        sheet.Activate.side_effect = lambda: states.append(("master", window.DisplayHeadings))
        pt.Activate.side_effect = lambda: states.append(("pt", window.DisplayHeadings))
        view.show(sheet,pt)
        self.assertTrue(app.DisplayFullScreen)
        self.assertFalse(app.DisplayFormulaBar or app.DisplayStatusBar)
        self.assertFalse(window.DisplayGridlines or window.DisplayHeadings or window.DisplayWorkbookTabs)
        self.assertEqual(states[1:], [("pt",False),("master",False)])
        pt.Range.assert_any_call("A1:K18")
        self.assertEqual((window.SplitColumn,window.SplitRow),(2,2))
        def save(*args):
            self.assertTrue(window.DisplayWorkbookTabs)
            return "copy"
        with patch.object(checkpoint,"save",side_effect=save):
            self.assertEqual(view.save(book),"copy")
        self.assertFalse(window.DisplayWorkbookTabs)
        with patch.object(checkpoint,"save",side_effect=RuntimeError("write error")):
            with self.assertRaises(RuntimeError):
                view.save(book)
        self.assertFalse(window.DisplayWorkbookTabs)
        app.DisplayFullScreen = False
        app.WindowState = -4143
        app.ActiveWorkbook = book
        app.CommandBars.GetPressedMso.side_effect = [False, True]
        view.maintain()
        view.maintain()
        app.CommandBars.ExecuteMso.assert_called_once_with("MinimizeRibbon")
        self.assertEqual(app.WindowState, -4143)
        self.assertFalse(app.DisplayFullScreen)
        del app.ActiveWorkbook
        view.restore()
        self.assertEqual(app.CommandBars.ExecuteMso.call_count, 2)
        self.assertEqual(vars(app),original)

    def test_entire_pt_team_can_open_the_daily_grid(self):
        from rehab_core.application_access_policy import AccessRole
        from rehab_core.workbook_access_surfaces import can_view_workbook_sheet, can_invoke_read_macro
        for role in AccessRole:
            allowed = role in (AccessRole.SUPERUSER, AccessRole.PHYSIOTHERAPIST)
            for name in ("PT_DAILY", "THERAPIST_DAILY"):
                self.assertEqual(can_view_workbook_sheet(role, name), allowed, (role, name))
            self.assertEqual(can_invoke_read_macro(role, "ToolbarTherapistDaily"), allowed)
        for report in ("PATIENT_HISTORY_REPORT", "THERAPIST_HISTORY_REPORT"):
            self.assertFalse(can_view_workbook_sheet(AccessRole.PHYSIOTHERAPIST, report))

    def test_sidebar_uses_monitor_work_area(self):
        from tools.start_fictional_live_master import rail_geometry
        for bounds in ((0,0,1920,1020),(-1920,0,0,1020),(64,40,1366,768)):
            width,x,y,fraction = rail_geometry(bounds)
            self.assertLess(x+width,bounds[2])
            self.assertTrue(bounds[1]<y<bounds[3])
            self.assertLess((bounds[2]-bounds[0])*fraction,x-bounds[0])

    def test_doctor_style_preserves_patient(self):
        from tools.start_fictional_live_master import style_doctors
        from unittest.mock import MagicMock
        sheet = MagicMock()
        style_doctors(sheet, [(),("Α01","Ασθενής 001\n✚ Ιατρός 01"),("Α02","Ασθενής 002")])
        sheet.Cells.assert_called_once_with(3,2)
        getter = sheet.Cells.return_value.GetCharacters
        getter.assert_called_once_with(len("Ασθενής 001")+2,len("✚ Ιατρός 01"))
        self.assertEqual(getter.return_value.Font.Size,9)
        self.assertFalse(getter.return_value.Font.Bold)

    def test_master_only_has_no_private_sheets(self):
        from tools.start_fictional_live_master import master_preview, ApplicationView
        from unittest.mock import MagicMock, call
        excel = MagicMock()
        book = excel.Workbooks.Add.return_value
        book.Sheets.Count = 1
        sheet = book.Worksheets.return_value
        areas = {"L3": MagicMock(RowHeight=25)}
        sheet.Range.side_effect = lambda name: areas.setdefault(name, MagicMock())
        _, _ = self.step("WINDOW|B1|08:30-11:30")
        grid, rows = self.step("COVER|B5|11:30")
        master_preview(excel,grid,rows)
        excel.Workbooks.Add.assert_called_once_with(-4167)
        self.assertEqual(book.Worksheets.call_args_list,[call(1),call("MASTER")])
        book.Worksheets.Add.assert_not_called()
        sheet.Protect.assert_called_once()
        self.assertEqual(areas["L3"].RowHeight, 34)
        data = areas["A2:L102"].Value2
        self.assertEqual(data,matrices(grid,rows)[0])
        self.assertNotIn("ΕΚΚΡΕΜΕΙ",str(data))
        self.assertNotIn("Ανάκληση",str(data))
        ApplicationView(excel,book).show(sheet,None)
        self.assertEqual(book.Worksheets.call_count,2)

    def test_master_only_rejects_extra_sheet(self):
        from tools.start_fictional_live_master import master_preview
        from unittest.mock import MagicMock
        excel = MagicMock()
        book = excel.Workbooks.Add.return_value
        book.Sheets.Count = 2
        with self.assertRaises(RuntimeError):
            master_preview(excel,None,None)
        book.Close.assert_called_once_with(SaveChanges=False)

class ToolbarPollingTest(unittest.TestCase):
    def setUp(self):
        from unittest.mock import MagicMock
        self.excel, self.panel, self.status, self.execute = [MagicMock() for _ in range(4)]
        book = self.excel.ActiveWorkbook
        book.ActiveSheet.Name = "PT_DAILY"
        self.pt = MagicMock()
        self.select = self.pt.Range.return_value.Select
        self.select.side_effect = lambda: self.point(1, 9)
        large.attach(self.panel, self.excel, book, self.pt, self.execute, None, None, self.status)

    def point(self, col, row):
        self.excel.ActiveCell.Column = col
        self.excel.ActiveCell.Row = row

    def tick(self):
        self.panel.after.call_args.args[1]()

    def busy(self, code=-2146777998):
        exc = RuntimeError("OLE busy")
        exc.hresult = code
        return exc

    def test_three_rejections_then_one_day_change(self):
        self.point(6, 9)
        self.select.side_effect = [self.busy(), self.busy(-2147418111), self.busy()]
        for _ in range(3):
            self.tick()
        self.execute.assert_not_called()
        self.status.set.assert_not_called()
        self.select.side_effect = lambda: self.point(1, 9)
        self.tick()
        self.tick()
        self.execute.assert_called_once_with("TOMORROW")

    def test_busy_read_keeps_armed_absence(self):
        from unittest.mock import PropertyMock, patch
        self.point(1, 10)
        self.tick()
        with patch.object(type(self.excel), "ActiveCell", new_callable=PropertyMock,
                          side_effect=self.busy(), create=True):
            for _ in range(5):
                self.tick()
        self.status.set.assert_called_with("Αναμονή απόκρισης του Excel…")
        self.point(2, 1)
        self.tick()
        self.tick()
        self.execute.assert_called_once_with("WINDOW")

    def test_failure_after_dispatch_is_not_replayed(self):
        self.point(6, 9)
        self.execute.side_effect = self.busy()
        self.tick()
        self.tick()
        self.execute.assert_called_once_with("TOMORROW")
        self.status.set.assert_called_with("Excel • OLE busy")
