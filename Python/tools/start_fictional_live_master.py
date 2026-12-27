"""Fictional R06B, R07 and R08 daily views. No production writes."""
import argparse
from contextlib import ExitStack
import time
from pathlib import Path
import sys
from re import fullmatch

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_cover_withdraw_pilot as accepted
from tools import pilot_master_checkpoint as checkpoint
from tools import pilot_large_day as large
from tools import pilot_registry_day as registry
from tools.pilot_live_master import day, project, matrices, cover, require

PARENT = "DIOMIL_FUNCTIONAL_PILOT_2e44411efaab.xlsm"


def bind(root):
    return accepted.previous.bind(root, PARENT, previous=accepted, expected_name=PARENT,
                                  grandparent=accepted.engine.PARENT, scope=accepted.SCOPE,
                                  version=accepted.VERSION)


def advance(path, facts, rows, cmd):
    grid, master = project(path, facts, rows, cmd)
    updated = (*rows, (grid.date, cmd, f"R04_memory{len(rows)}", str(grid.count)))
    require(project(path, facts, updated) == (grid, master), "Preview and replay differ")
    return updated, grid, master


def style_doctors(sheet, data):
    """Style only the second line. Excel uses a one-based character offset."""
    for row, values in enumerate(data[1:], 3):
        name, _, doctor = values[1].partition("\n")
        if not doctor:
            continue
        cell = sheet.Cells(row, 2)
        start = len(name.encode("utf-16-le")) // 2 + 2
        try:
            getter = getattr(cell, "GetCharacters", None) or cell.Characters
            font = getter(start, len(doctor)).Font
            font.Bold = False
            font.Size = 9
            font.Color = 0x705238
        except Exception as exc:
            # COM wrappers vary by installed Excel/pywin32 version.
            print(f"R07_DOCTOR_STYLE_WARNING={exc}", flush=True)
            return


EXCEL_BUSY = large.EXCEL_BUSY
RETRY_DELAYS = (0.10, 0.20, 0.40, 0.80, 1.20)


def retry_display(action, stage):
    """Retry only repeatable display operations, never an event or a dialog."""
    for attempt in range(len(RETRY_DELAYS) + 1):
        try:
            return action()
        except Exception as exc:
            code = getattr(exc, "hresult", None)
            if code not in EXCEL_BUSY or attempt == len(RETRY_DELAYS):
                raise
            print(f"EXCEL_RETRY={stage} ATTEMPT={attempt+1} HRESULT={code}", flush=True)
            time.sleep(RETRY_DELAYS[attempt])


def render(book, grid, master, *, master_only=False):
    # A retry reuses the already computed projection, including the same event log.
    return retry_display(lambda: _draw(book, grid, master, master_only), grid.date)


def style_deferrals(sheet, master):
    from tools.pilot_live_master import public, treatment_display
    for index, row in enumerate(master, 3):
        for kind in row.get("deferred", {}):
            cell = sheet.Cells(index, 3 + list(public.COLUMNS).index(kind))
            text, spans = treatment_display(row, kind)
            for start, length in spans:
                if start == 1 and length == len(text.encode("utf-16-le")) // 2:
                    font = cell.Font
                else:
                    getter = getattr(cell, "GetCharacters", None) or cell.Characters
                    font = getter(start, length).Font
                font.Color = 0x0000CC  # Excel RGB(204, 0, 0)
                font.Strikethrough = True


def _draw(book, grid, master, master_only):
    data, work = matrices(grid, master)
    sheet = book.Worksheets("MASTER")
    pt = None if master_only else book.Worksheets("PT_DAILY")
    last = len(data)+1
    app = book.Application
    with ExitStack() as cleanup:
        previous = app.ScreenUpdating
        cleanup.callback(retry_display, lambda: setattr(app, "ScreenUpdating", previous), "SCREEN")
        app.ScreenUpdating = False
        tables = [(sheet, f"A2:L{last}", data)]
        if pt is not None:
            tables.append((pt, "A1:K18", work))
        for ws, address, values in tables:
            ws.Unprotect()
            cleanup.callback(retry_display, lambda ws=ws: ws.Protect(), "PROTECT")
            if ws is sheet and grid.large_demo and (last < 102 or getattr(grid, "working", False)):
                # A smaller R08 checkpoint must remove rows from the previous view.
                used = ws.UsedRange
                end = int(used.Row) + int(used.Rows.Count) - 1
                if end > last:
                    ws.Range(f"A{last+1}:L{end}").Clear()
            cells = ws.Range(address)
            cells.NumberFormat = "@"
            cells.Value2 = values
            actual = tuple(tuple("" if v is None else str(v) for v in row) for row in cells.Value2)
            require(actual == values, "Η ανάγνωση του πίνακα διαφέρει από το πρόγραμμα.")
            cells.WrapText = True
            cells.HorizontalAlignment = -4108
            cells.VerticalAlignment = -4108
            cells.Font.Size = 10
            cells.RowHeight = 42
            cells.ColumnWidth = 17
            cells.Interior.Color = 0xFAF5EF
            cells.Font.Color = 0x523518
            cells.Font.Bold = False
            cells.Font.Italic = False
            cells.Font.Strikethrough = False
        sheet.Range("A1").Value2 = checkpoint.title(grid)
        sheet.Columns(2).ColumnWidth = 28
        last = max(3, last)
        sheet.Range(f"B3:B{last}").Font.Bold = True
        for col, color in zip("CDEFGHIJK", (0xF9EBDC,0xF5E9E8,0xF4EFDB,0xF6EFE8,0xDDF2E7,
                                            0xD9F3FE,0xE2F3ED,0xDEEBFB,0xF8EBF1)):
            sheet.Range(f"{col}3:{col}{last}").Interior.Color = color
        headings = [sheet.Range("A1:L2")]
        if pt is not None:
            pt.Range("K2:K18").Interior.Color = 0xDAF6FF
            headings.extend(pt.Range(addr) for addr in ("A1:K1","A11:K11","A9:K9"))
        for block in headings:
            block.Interior.Color = 0x603C1C
            block.Font.Color = 0xFFFFFF
            block.Font.Bold = True
        if grid.large_demo:
            large.decorate(sheet, pt, grid, last)
            style_doctors(sheet, data)
            style_deferrals(sheet, master)
            for index, row in enumerate(master, 3):
                if row.get("deferred"):
                    sheet.Range(f"L{index}").EntireRow.AutoFit()
                    line = sheet.Range(f"L{index}")
                    if line.RowHeight < 34:
                        line.RowHeight = 34
        if pt is not None:
            for addr in grid.struck:
                pt.Range(addr).Font.Strikethrough = True


def initialize(book, parent_hash, base, rows, grid, master):
    checkpoint.native_layout(book, "template")
    sheet, pt = book.Worksheets("MASTER"), book.Worksheets("PT_DAILY")
    log = book.Worksheets(checkpoint.LOG)
    sheet.Activate()
    checkpoint.write_journal(log, checkpoint.journal(parent_hash, base, rows))
    sheet.Range("A1:L1").Merge()
    render(book, grid, master)
    return sheet, pt


def presentation_steps(path, facts, base):
    """The same repeatable fictional scenario for the Windows check and live demo."""
    require(registry.enabled(base), "Η παρουσίαση απαιτεί το εικονικό μητρώο R08.")
    rows = tuple(base)
    for cmd, clock in (("ADMIT|A02|0|0|1|5", "09:15"), ("MOVE|B3|11:30", "11:30"),
                       ("TOMORROW", "09:15"), ("TODAY", "11:30")):
        rows, grid, master = advance(path, facts, rows, cmd)
        registry.check_example(grid, master, clock)
        yield rows, grid, master


def native_check(root, *, scaled=False, registration=False):
    """Run on Windows without user input. Leave the verified snapshot for review."""
    import win32com.client
    excel = win32com.client.DispatchEx("Excel.Application")
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        excel.Visible = False
        require(int(excel.AutomationSecurity) == 3 and not excel.EnableEvents, "Excel isolation failed")
        checkpoint.preflight(excel)
        if registration:
            evidence, raw, facts, _, _, base = registry.bind(root, bind, PARENT)
        else:
            evidence, raw, facts, _, _, base = (large.bind if scaled else bind)(root)
        base = tuple(base)
        parent_hash, path = checkpoint.digest(raw), root / (large.SEED if scaled and not registration else PARENT)
        book = checkpoint.new_book(excel)
        try:
            rows = base
            grid, master = project(path, facts, rows)
            initialize(book, parent_hash, base, rows, grid, master)
            if registration:
                for rows, grid, master in presentation_steps(path, facts, base):
                    render(book, grid, master)
            elif scaled:
                # Exercise the new toolbar operations on the synthetic census only.
                # Preserve the original cover/withdraw snapshot at the end.
                from tools.pilot_live_master import missed_sessions
                original = matrices(grid, master)
                for menu, choices in large.ABSENCE_CHOICES.items():
                    for label, _, scope in choices:
                        cmd = large.absence_command(menu, "B5", label)
                        rows, grid, master = advance(path, facts, rows, cmd)
                        require(len(missed_sessions(master)) == (6 if scope == "DAY" else 1),
                                "Unexpected absence scope")
                        render(book, grid, master)
                        rows, grid, master = advance(path, facts, rows, "RESTORE|B5|HERE")
                        require(matrices(grid, master) == original, "Incomplete absence restore")
                        render(book, grid, master)
                for cmd, expected_day in (("TOMORROW", 2), ("TODAY", 1), ("REFRESH", 1)):
                    rows, grid, master = advance(path, facts, rows, cmd)
                    require(grid.index == expected_day, "Unexpected demo day")
                    render(book, grid, master)
            if not registration:
                for cmd in ("TODAY", *accepted.STEPS[:4]):
                    rows, grid, master = advance(path, facts, rows, cmd)
                    render(book, grid, master)
                require((grid.pending_count,grid.route_labels) == (1,1), "Unexpected withdrawal")
            dest = checkpoint.save(book, path, parent_hash, base, rows, grid, master)
        finally:
            book.Close(SaveChanges=False)
        replayed = checkpoint.resume(dest, path, parent_hash, base, facts, advance)
        require(replayed == (rows, grid, master), "Resume differs from saved state")
        saved_book = excel.Workbooks.Open(str(dest), UpdateLinks=0, ReadOnly=True, AddToMru=False)
        try:
            checkpoint.native_layout(saved_book, "Excel reopen")
            require(saved_book.ReadOnly, "Read-only verification required")
            ranges = (("MASTER", f"A1:L{len(master)+2}"), ("PT_DAILY", "A1:K18"))
            sheets = tuple(tuple(tuple("" if v is None else str(v) for v in row)
                                 for row in saved_book.Worksheets(name).Range(addr).Value2)
                           for name, addr in ranges)
            checkpoint.verify_views(sheets, grid, master)
        finally:
            saved_book.Close(SaveChanges=False)
        book = checkpoint.new_book(excel)
        try:
            rows, grid, master = replayed
            initialize(book, parent_hash, base, rows, grid, master)
            if registration:
                registry.check_example(grid, master, "11:30")
                rows, grid, master = advance(path, facts, rows, "TOMORROW")
                registry.check_example(grid, master, "09:15")
                render(book, grid, master)
            else:
                for cmd, expected in zip(accepted.STEPS[4:], ((1,1),(0,2),(0,0)), strict=True):
                    rows, grid, master = advance(path, facts, rows, cmd)
                    require((grid.pending_count,grid.route_labels) == expected, "Unexpected resume totals")
                    render(book, grid, master)
        finally:
            book.Close(SaveChanges=False)
        require(checkpoint.digest(path.read_bytes()) == parent_hash, "R05D changed")
        evidence.unchanged()
    finally:
        excel.Quit()
    if registration:
        print("R08_REGISTRY=PASS PATIENTS=3 PT=YES OT=YES DAILY_MOVE=YES WEEKLY_UNCHANGED=YES")
        print("R08_SNAPSHOT=" + str(dest))
        print("R08_NATIVE_REOPEN=PASS R05D_UNCHANGED=YES PRODUCTION_APPLY_INVOKED=NO")
        return
    if scaled:
        print("R07_ABSENCE_REPLAY=PASS ACTIONS=5 NAVIGATION=PASS")
        print("R07_SNAPSHOT=" + str(dest))
        print("R07_NATIVE_REOPEN=PASS PRODUCTION_APPLY_INVOKED=NO")
        return
    print("R06B_SNAPSHOT=" + str(dest))
    print("R06B_NATIVE_REOPEN=PASS R05D_UNCHANGED=YES PRODUCTION_APPLY_INVOKED=NO")


def position_master(window, sheet, *, fit=False, fraction=1.0):
    """Fit the twelve columns at startup. Keep user zoom on toolbar returns."""
    sheet.Activate()
    if fit:
        window.FreezePanes = False
        window.SplitColumn = 0
        window.SplitRow = 0
        window.ScrollColumn = 1
        window.ScrollRow = 1
        sheet.Range("A1:L2").Select()
        window.Zoom = True  # Excel fits the selected range to the active window.
        window.Zoom = max(65, min(110, int(window.Zoom * fraction)))
        sheet.Range("C3").Select()
        window.SplitColumn = 2
        window.SplitRow = 2
        window.FreezePanes = True
        window.ScrollRow = 3
    window.ScrollColumn = 3


def rail_geometry(bounds):
    # Work excludes the Windows taskbar and other reserved desktop space.
    left, top, right, bottom = bounds
    width = max(146, min(194, (right-left)//10))
    return width, right-width-10, top+(bottom-top)//2, 1-(width+40)/(right-left)


class ApplicationView:
    """Only for the isolated interactive Excel process created by DispatchEx."""
    def __init__(self, excel, book):
        self.excel = excel
        self.book = book
        self._ribbon_separator = None
        self._collapsed = False
        self._fallback_pending = False
        self.window = book.Windows(1)
        self.original = {key: getattr(excel, key) for key in
                         ("DisplayFullScreen", "DisplayFormulaBar", "DisplayStatusBar",
                          "WindowState", "Caption", "StatusBar")}

    def _hide_ribbon(self):
        app = self.excel
        ribbon = app.CommandBars("Ribbon")
        if not ribbon.Visible:
            return
        try:
            local = app.International(5)  # xlListSeparator
        except Exception:
            local = ","
        # Only fixed syntax variants. Do not interpolate arbitrary locale text.
        for sep in ((";", ",") if local == ";" else (",", ";")):
            try:
                app.ExecuteExcel4Macro(f'SHOW.TOOLBAR("Ribbon"{sep}0)')
            except Exception as exc:
                if getattr(exc, "excepinfo", None) and exc.excepinfo[-1] == -2146827284:
                    continue  # Excel rejected this formula syntax.
                raise
            self._ribbon_separator = sep
            if not ribbon.Visible:
                mode = "SEMICOLON" if sep == ";" else "COMMA"
                print(f"R07_RIBBON=HIDDEN_{mode}", flush=True)
                return
        raise RuntimeError("Excel did not hide the ribbon")

    def show(self, sheet, pt, *, fraction=1.0):
        app, window = self.excel, self.window
        window.Activate()
        app.WindowState = -4137  # xlMaximized
        # Stay in a normal resizable Excel window. Full screen forces maximize
        # on Restore Down. Only use it at launch if ribbon control is unavailable.
        try:
            self._hide_ribbon()
        except Exception as exc:
            self._fallback_pending = True
            print(f"R07_WINDOWED_RIBBON_UNAVAILABLE={exc}", flush=True)
            app.DisplayFullScreen = True
        app.Caption = "ΕΚΑ"
        window.Caption = "Ημερήσιο πρόγραμμα"
        app.DisplayFormulaBar = False
        app.DisplayStatusBar = False
        window.DisplayWorkbookTabs = False
        for ws in ((sheet,) if pt is None else (sheet, pt)):
            ws.Activate()
            window.DisplayHeadings = False
            window.DisplayGridlines = False
        if pt is None:
            position_master(window, sheet, fit=True)
            return
        # Fit the complete PT day including the last two appointments.
        pt.Range("A1:K1").Select()
        window.Zoom = True
        width_zoom = int(window.Zoom * fraction)
        pt.Range("A1:K18").Select()
        window.Zoom = True
        window.Zoom = max(65, min(100, width_zoom, int(window.Zoom * 0.94)))
        pt.Range("A1").Select()
        window.ScrollColumn = 1
        window.ScrollRow = 1
        position_master(window, sheet, fit=True, fraction=fraction)

    def maintain(self):
        """Repair Excel chrome in place, without activating a sheet or resetting zoom."""
        app, window = self.excel, self.window
        if app.WindowState == -4140:  # xlMinimized
            return
        active = app.ActiveWorkbook
        if active is None or active.Name != self.book.Name:
            return
        # If full hiding failed, collapse commands once after Restore Down.
        # Tabs may remain visible. Never toggle on every mouse movement.
        if (self._fallback_pending
                and app.WindowState == -4143 and not app.DisplayFullScreen):
            try:
                bars = app.CommandBars
                if bars("Ribbon").Visible and not bars.GetPressedMso("MinimizeRibbon"):
                    bars.ExecuteMso("MinimizeRibbon")
                    self._collapsed = True
                    print("R07_RIBBON=COLLAPSED", flush=True)
            except Exception as exc:
                print(f"R07_RIBBON_FALLBACK={exc}", flush=True)
            self._fallback_pending = False
        # Never change WindowState or DisplayFullScreen during user interaction.
        for target, key in ((app, "DisplayFormulaBar"), (app, "DisplayStatusBar"),
                            (window, "DisplayWorkbookTabs"), (window, "DisplayHeadings"),
                            (window, "DisplayGridlines")):
            if getattr(target, key):
                setattr(target, key, False)

    def save(self, book, *args):
        # A standalone snapshot must remain navigable without our application bar.
        try:
            self.window.DisplayWorkbookTabs = True
            return checkpoint.save(book, *args)
        finally:
            self.window.DisplayWorkbookTabs = False

    def restore(self):
        if self._collapsed:
            try:
                bars = self.excel.CommandBars
                if bars.GetPressedMso("MinimizeRibbon"):
                    bars.ExecuteMso("MinimizeRibbon")
                self._collapsed = False
            except Exception as exc:
                print(f"R07_RESTORE_WARNING=Collapse {exc}", flush=True)
        if self._ribbon_separator is not None:
            try:
                self.excel.ExecuteExcel4Macro(f'SHOW.TOOLBAR("Ribbon"{self._ribbon_separator}1)')
                self._ribbon_separator = None
            except Exception as exc:
                print(f"R07_RESTORE_WARNING=Ribbon {exc}", flush=True)
        # Leave full screen before restoring normal-view options.
        for key, value in self.original.items():
            try:
                setattr(self.excel, key, value)
            except Exception as exc:
                print(f"R07_RESTORE_WARNING={key} {exc}", flush=True)


def application_bar(tk, panel, status, execute, stop, bounds, *, registration=False, management=False):
    """Keep the operators' controls outside the public schedule cells."""
    panel.withdraw()
    panel.overrideredirect(True)
    left, top, right, bottom = bounds
    panel.configure(bg="#173652", padx=6, pady=6)
    grip = tk.Label(panel, text="⁝    Ε Κ Α    ⁝", bg="#173652", fg="#FFFFFF",
                    font=("Segoe UI", 12, "bold"), cursor="fleur", pady=6)
    grip.pack(side="left")
    offset = [0, 0]

    def move(px, py):
        px = max(left, min(px, right-width))
        py = max(top, min(py, bottom-panel.winfo_reqheight()))
        panel.geometry(f"{width}x{panel.winfo_reqheight()}+{px}+{py}")

    def drag_start(event):
        offset[:] = [event.x_root - panel.winfo_x(), event.y_root - panel.winfo_y()]

    def drag(event):
        move(event.x_root - offset[0], event.y_root - offset[1])

    grip.bind("<ButtonPress-1>", drag_start)
    grip.bind("<B1-Motion>", drag)
    tk.Label(panel, textvariable=status, font=("Segoe UI", 9), fg="#FFFFFF",
             bg="#173652", width=31, anchor="w").pack(side="left", padx=4)
    if management:
        tk.Button(panel, text="Διαχείριση", command=lambda: execute("MANAGE"),
                  bg="#106C68", fg="white", relief="flat", font=("Segoe UI", 10, "bold"),
                  pady=4).pack(side="left", padx=2)
    if registration:
        tk.Button(panel, text="Νέος ασθενής", command=lambda: execute("ADMIT"),
                  bg="#106C68", fg="white", relief="flat", font=("Segoe UI", 10, "bold"),
                  pady=4).pack(side="left", padx=2)
    for label, fn, color in (("MASTER", lambda: execute("MASTER"), "#28577C"),
                              ("PT DAILY", lambda: execute("PT_DAILY"), "#106C68"),
                              ("Έξοδος", stop, "#713C45")):
        tk.Button(panel, text=label, command=fn, relief="flat", borderwidth=0,
                  fg="white", bg=color, activebackground="#375B74", activeforeground="white",
                  font=("Segoe UI", 10, "bold"), pady=4).pack(side="left", padx=2)
    panel.update_idletasks()
    width = panel.winfo_reqwidth()
    move(right-width-10, bottom-panel.winfo_reqheight()-36)
    panel.deiconify()
    panel.lift()


def master_preview(excel, grid, master):
    """Build only the public surface. No hidden PT sheet or event history."""
    book = excel.Workbooks.Add(-4167)  # xlWBATWorksheet
    try:
        require(book.Sheets.Count == 1, "Expected a single public worksheet")
        sheet = book.Worksheets(1)
        sheet.Name = "MASTER"
        sheet.Range("A1:L1").Merge()
        render(book, grid, master, master_only=True)
        require(sheet.ProtectContents and book.Sheets.Count == 1, "MASTER preview incomplete")
        book.Saved = True
        return book, sheet
    except Exception:
        book.Close(SaveChanges=False)
        raise


def run_observer(root):
    """Synthetic presentation only. This switch is not an authentication mechanism."""
    import pythoncom
    import win32com.client
    evidence, _, facts, _, _, rows = large.bind(root)
    grid, master = project(root / large.SEED, facts, rows)
    excel = win32com.client.DispatchEx("Excel.Application")
    book = view = None
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        book, sheet = master_preview(excel, grid, master)
        excel.Visible = True
        view = ApplicationView(excel, book)
        view.show(sheet, None)
        print("R07_MASTER_ONLY=YES PT_CONTROLS=NO", flush=True)
        name = book.Name
        while True:
            try:
                if not any(w.Name == name for w in excel.Workbooks):
                    book = None
                    break
                view.maintain()
            except pythoncom.com_error as exc:
                if exc.hresult in (-2147417848, -2147023174, -2147023170):
                    excel = None  # The user closed the Excel process.
                    break
                if exc.hresult not in EXCEL_BUSY:
                    raise
            time.sleep(0.35)
    finally:
        try:
            if excel is not None:
                if view is not None:
                    view.restore()
                if book is not None:
                    book.Close(SaveChanges=False)
                if not excel.Workbooks.Count:
                    excel.Quit()
                else:
                    excel.EnableEvents = True
        finally:
            evidence.unchanged()


def session_input(excel, op, prompt, missing):
    """Keep keyboard input in an Excel-owned modal dialog, away from locked cells."""
    default = "08:30-11:30" if op == "WINDOW" else ""
    title = "ΕΚΑ • Απουσία ΦΘ" if op == "WINDOW" else "ΕΚΑ • PT DAILY"
    # Positional arguments also work with late-bound DispatchEx. Type 2 is text.
    value = excel.InputBox(prompt, title, default, missing, missing, missing, missing, 2)
    if value is False or value is None:
        return None
    require(isinstance(value, str), "Δεν ήταν δυνατή η ανάγνωση της ώρας.")
    return value.strip().replace("–", "-")


def choose_absence(tk, panel, menu, address):
    """Choose one reason, keeping the original cell fixed until preview."""
    dialog = tk.Toplevel(panel)
    dialog.withdraw()
    dialog.transient(panel)
    dialog.title("ΕΚΑ • PT DAILY")
    dialog.resizable(False, False)
    dialog.attributes("-topmost", True)
    choice = None

    def select(label):
        nonlocal choice
        choice = label
        dialog.destroy()

    scope = "Όλες οι θεραπείες της ημέρας" if menu == "ABSENCE_DAY" else "Μόνο η επιλεγμένη συνεδρία"
    tk.Label(dialog, text=scope, font=("Segoe UI", 11, "bold"), pady=10).pack()
    for label, _, _ in large.ABSENCE_CHOICES[menu]:
        tk.Button(dialog, text=label, command=lambda value=label: select(value),
                  width=30, font=("Segoe UI", 10)).pack(fill="x", padx=14, pady=3)
    tk.Button(dialog, text="Ακύρωση", command=dialog.destroy).pack(fill="x", padx=14, pady=10)
    dialog.bind("<Escape>", lambda event: dialog.destroy())
    dialog.update_idletasks()
    x = panel.winfo_rootx() + (panel.winfo_width() - dialog.winfo_reqwidth()) // 2
    y = panel.winfo_rooty() - dialog.winfo_reqheight() - 40
    if y < 0:
        y = panel.winfo_rooty() + panel.winfo_height() + 10
    dialog.geometry(f"+{x}+{y}")
    dialog.deiconify()
    dialog.wait_visibility()
    dialog.grab_set()
    panel.wait_window(dialog)
    return large.absence_command(menu, address, choice)


def run(root, *, scaled=False, registration=False, presentation=False):
    import tkinter as tk
    from tkinter import messagebox, simpledialog, filedialog
    import win32com.client
    if registration:
        evidence, raw, facts, _, _, rows = registry.bind(root, bind, PARENT)
    else:
        evidence, raw, facts, _, _, rows = (large.bind if scaled else bind)(root)
    base = saved = rows = tuple(rows)
    parent_hash = checkpoint.digest(raw)
    path = root / (large.SEED if scaled and not registration else PARENT)
    if presentation:
        rows, grid, master = tuple(presentation_steps(path, facts, base))[-1]
        saved = rows  # The initial presentation can always be rebuilt on demand.
        evidence.unchanged()
    else:
        grid, master = project(path, facts, rows)
    panel = tk.Tk()
    version = "R08" if registration else "R07" if scaled else "R06B"
    panel.title("ΕΚΑ  •  " + version + " • Δοκιμή ΦΘ")
    panel.attributes("-topmost", True)
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    view = None
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        require(int(excel.AutomationSecurity) == 3 and not excel.EnableEvents, "Excel isolation failed")
        book = checkpoint.new_book(excel)
        sheet, pt = initialize(book, parent_hash, base, rows, grid, master)
        excel.Visible = True
        if scaled:
            view = ApplicationView(excel, book)
            import win32api
            monitor = win32api.MonitorFromWindow(excel.Hwnd, 2)
            bounds = win32api.GetMonitorInfo(monitor)["Work"]
            view.show(sheet, pt, fraction=rail_geometry(bounds)[3])
        else:
            for ws in (sheet, pt):
                ws.Activate()
                excel.ActiveWindow.Zoom = 80
            sheet.Activate()
            excel.ActiveWindow.SplitRow = 2
            excel.ActiveWindow.FreezePanes = True

        status = tk.StringVar(value="Ημερήσιο πρόγραμμα" if scaled else "Εικονική ημέρα • R05D")

        def save():
            nonlocal saved
            try:
                evidence.unchanged()
                writer = view.save if scaled else checkpoint.save
                dest = writer(book, path, parent_hash, base, rows, grid, master)
                saved = rows
                status.set("Αποθηκεύτηκε • " + grid.date)
                print(version + "_SAVED=" + str(dest), flush=True)
                messagebox.showinfo("Αποθήκευση δοκιμής", str(dest), parent=panel)
                return True
            except Exception as exc:
                messagebox.showerror("Αποτυχία αποθήκευσης", str(exc), parent=panel)
                return False

        def leave_current():
            if rows == saved:
                return True
            answer = messagebox.askyesnocancel("Εκκρεμείς αλλαγές",
                "Να αποθηκευτεί η τρέχουσα δοκιμή πριν συνεχίσετε;", parent=panel)
            return answer is False or (answer is True and save())

        def reopen():
            nonlocal rows, grid, master, saved
            name = filedialog.askopenfilename(parent=panel, initialdir=str(root),
                title="Συνέχεια δοκιμής", filetypes=[("ΕΚΑ "+version,checkpoint.prefix(path, base)+"*.xlsx")])
            if not name:
                return
            try:
                evidence.unchanged()
                restored = checkpoint.resume(Path(name), path, parent_hash, base, facts, advance)
                if not leave_current():
                    return
                try:
                    render(book, restored[1], restored[2])
                except Exception:
                    render(book, grid, master)
                    raise
                rows, grid, master = restored
                saved = rows
                status.set("Επαναφορά • " + grid.date)
                print(version + "_RESUMED=" + name, flush=True)
            except Exception as exc:
                messagebox.showerror("Αποτυχία επαναφοράς", str(exc), parent=panel)

        def execute(op):
            nonlocal rows, grid, master
            try:
                if scaled and op == "MASTER":
                    sheet.Activate()
                    position_master(excel.ActiveWindow, sheet)
                    return
                if op in ("MASTER", "PT_DAILY"):
                    book.Worksheets(op).Activate()
                    return
                current, daily, _ = registry.resolve(facts, rows)
                command = op
                if registration and op == "ADMIT":
                    require(grid.index == 1, "Επιστρέψτε στο Σήμερα για νέα εγγραφή.")
                    command = registry.dialog(tk, panel, current)
                    if command is None:
                        return
                elif op not in (*day.ACTIONS, "REFRESH"):
                    require(excel.ActiveWorkbook.FullName == book.FullName and
                            book.ActiveSheet.Name == pt.Name, "Επιλέξτε πρώτα θέση στο PT DAILY.")
                    cell = excel.ActiveCell
                    require(2 <= cell.Column <= 10, "Επιλέξτε στήλη ΦΘ.")
                    addr = chr(64 + cell.Column) + str(cell.Row)
                    require(addr in (day.HEADER_CELLS if op in ("WINDOW","CLEAR","RETURN")
                                     else day.ADDRESSES), "Επιλέξτε όνομα ΦΘ ή συνεδρία αντίστοιχα.")
                    command += "|" + addr
                    if scaled and op in large.ABSENCE_CHOICES:
                        command = choose_absence(tk, panel, op, addr)
                        if command is None:
                            return
                        op = command.split("|", 1)[0]
                    elif op in ("CLEAR","TRANSFER"):
                        command += "|DAY"
                    elif op == "RESTORE":
                        command += "|HERE"
                    elif op != "WITHDRAW":
                        prompt = "Ώρα ΩΩ:ΛΛ"
                        if op == "COVER":
                            prompt = accepted.engine.choices(current, daily, "OPTIONS|" + addr)
                        if op in ("WINDOW","MEDICAL"):
                            prompt = "Από–έως σε μορφή ΩΩ:ΛΛ-ΩΩ:ΛΛ"
                        if scaled and len(prompt) <= 255:
                            value = session_input(excel, op, prompt, pythoncom.Missing)
                        else:
                            value = simpledialog.askstring("ΕΚΑ", prompt, parent=panel)
                        if not value:
                            return
                        value = value.strip().replace("–","-")
                        fmt = r"[0-2][0-9]:[0-5][0-9]"
                        if op in ("WINDOW", "MEDICAL"):
                            fmt += "-" + fmt
                        require(fullmatch(fmt, value), "Ελέγξτε την ώρα ή το διάστημα.")
                        command += "|" + value
                new_rows, new_grid, new_master = advance(path, facts, rows, command)
                message = (registry.preview(current, command) if op == "ADMIT"
                           else cover.preview(current, daily, command))
                if op == "MOVE":
                    message = f"Μετακίνηση της επιλεγμένης συνεδρίας στις {value};"
                if message and not messagebox.askyesno("Επιβεβαίωση", message, parent=panel):
                    return
                try:
                    render(book, new_grid, new_master)
                except Exception:
                    render(book, grid, master)
                    raise
                rows, grid, master = new_rows, new_grid, new_master
                status.set("Χωρίς αποθήκευση • " + grid.date)
                if scaled:
                    print(f"{version}_EVENT={op} PENDING={grid.pending_count} COVERS={grid.route_labels}", flush=True)
            except Exception as exc:
                if scaled:
                    print(f"{version}_ACTION_ERROR={op} {exc}", flush=True)
                messagebox.showerror("Δεν ολοκληρώθηκε η αλλαγή", str(exc), parent=panel)

        def stop():
            if leave_current():
                panel.quit()
        panel.protocol("WM_DELETE_WINDOW",stop)
        if scaled:
            import pythoncom

            def check_view():
                try:
                    view.maintain()
                except pythoncom.com_error as exc:
                    if exc.hresult in (-2147417848, -2147023174, -2147023170):
                        return
                    # Excel can reject calls while a dialog or cell edit is active.
                panel.after(350, check_view)

            panel.after(350, check_view)
            application_bar(tk, panel, status, execute, stop, bounds, registration=registration)
            large.attach(panel, excel, book, pt, execute, save, reopen, status)
        else:
            tk.Label(panel, textvariable=status, pady=6).grid(row=0,columnspan=2)
            buttons = [("MASTER","MASTER"),("PT DAILY","PT_DAILY"),("Σήμερα","TODAY"),
                       ("Αύριο","TOMORROW"),("Δευτέρα","WED"),("Πέμπτη","THU"),("Παρασκευή","FRI"),
                       ("Ανανέωση","REFRESH"),("Απουσία ΦΘ","WINDOW"),("Πρόωρη επιστροφή","RETURN"),
                       ("Επιστροφή ΦΘ","CLEAR"),("Αναπλήρωση","COVER"),("Ανάκληση","WITHDRAW"),
                       ("Μετακίνηση","MOVE"),("Διακομιδή","TRANSFER"),("Επαναφορά","RESTORE"),
                       ("Ιατρική αναβολή","MEDICAL")]
            for i,(label,op) in enumerate(buttons):
                tk.Button(panel,text=label,width=19,command=lambda action=op: execute(action)).grid(
                    row=1+i//2,column=i%2,sticky="ew")
            tk.Button(panel,text="Κλείσιμο",command=stop).grid(row=9,column=1,sticky="ew")
            tk.Button(panel,text="Αποθήκευση δοκιμής",command=save).grid(row=10,column=0,sticky="ew")
            tk.Button(panel,text="Άνοιγμα δοκιμής",command=reopen).grid(row=10,column=1,sticky="ew")
        if presentation:
            status.set("Παρουσίαση • " + grid.date)
            print("R08_PRESENTATION=READY PATIENTS=3 PT=11:30 OT=12:15", flush=True)
        panel.mainloop()
    finally:
        if view is not None:
            view.restore()
        panel.destroy()
        try:
            if book is not None and excel.Workbooks.Count:
                book.Close(SaveChanges=False)
            if excel.Workbooks.Count == 0:
                excel.Quit()
            else:
                excel.EnableEvents = True
        finally:
            evidence.unchanged()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--check-excel", action="store_true", help="Run the native save/reopen check")
    parser.add_argument("--presentation", action="store_true", help="Start a fresh interactive R08 presentation with three fictional patients")
    parser.add_argument("--registry-demo", action="store_true", help="R08 verified R05D registry and weekly programme")
    parser.add_argument("--large-demo", action="store_true", help="R07 synthetic 100 patient day")
    parser.add_argument("--master-only", action="store_true", help="R07 synthetic read-only MASTER without PT controls")
    args = parser.parse_args()
    if args.presentation and (args.check_excel or args.master_only or args.large_demo):
        parser.error("--presentation opens an interactive R08 session only")
    if args.registry_demo and (args.large_demo or args.master_only):
        parser.error("--registry-demo is a separate fictional session")
    if args.master_only and args.check_excel:
        parser.error("--master-only is an interactive preview")
    require(sys.platform == "win32", "Requires desktop Excel for Windows")
    if args.presentation:
        run(ROOT / "Excel" / "previews", scaled=True, registration=True, presentation=True)
    elif args.registry_demo:
        (native_check if args.check_excel else run)(ROOT / "Excel" / "previews", scaled=True, registration=True)
    elif args.master_only:
        run_observer(ROOT / "Excel" / "previews")
    else:
        (native_check if args.check_excel else run)(ROOT / "Excel" / "previews", scaled=args.large_demo)
