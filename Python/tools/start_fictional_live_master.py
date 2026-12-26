"""R06A. Two disposable Excel views driven by verified R05D data. No production writes."""
import argparse
from pathlib import Path
import sys
from re import fullmatch

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_cover_withdraw_pilot as accepted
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


def render(book, grid, master):
    data, work = matrices(grid, master)
    sheet, pt = book.Worksheets(1), book.Worksheets(2)
    last = len(data)+1
    app = book.Application
    app.ScreenUpdating = False
    try:
        for ws, address, values in ((sheet, f"A2:L{last}", data), (pt, "A1:K18", work)):
            ws.Unprotect()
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
            cells.Font.Strikethrough = False
        sheet.Range("A1").Value2 = "Ημερήσιο πρόγραμμα   •   " + grid.fields()[2] + "   •   Εικονικό δείγμα"
        sheet.Columns(2).ColumnWidth = 28
        sheet.Range(f"B3:B{last}").Font.Bold = True
        for col, color in zip("CDEFGHIJK", (0xF9EBDC,0xF5E9E8,0xF4EFDB,0xF6EFE8,0xDDF2E7,
                                            0xD9F3FE,0xE2F3ED,0xDEEBFB,0xF8EBF1)):
            sheet.Range(f"{col}3:{col}{last}").Interior.Color = color
        pt.Range("K2:K18").Interior.Color = 0xDAF6FF
        for block in (sheet.Range("A1:L2"), pt.Range("A1:K1"), pt.Range("A11:K11"),
                      pt.Range("A9:K9")):
            block.Interior.Color = 0x603C1C
            block.Font.Color = 0xFFFFFF
            block.Font.Bold = True
        for addr in grid.struck:
            pt.Range(addr).Font.Strikethrough = True
        for ws in (sheet, pt):
            ws.Protect()
    finally:
        app.ScreenUpdating = True


def run(root):
    import tkinter as tk
    from tkinter import messagebox, simpledialog
    import win32com.client
    evidence, _, facts, _, _, rows = bind(root)
    path = root / PARENT
    grid, master = project(path, facts, rows)
    panel = tk.Tk()
    panel.title("ΕΚΑ  •  Προσωρινή δοκιμή ΦΘ")
    panel.attributes("-topmost", True)
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        require(int(excel.AutomationSecurity) == 3 and not excel.EnableEvents, "Excel isolation failed")
        book = excel.Workbooks.Add(-4167)
        sheet = book.Worksheets(1)
        sheet.Name = "MASTER"
        pt = book.Worksheets.Add(After=sheet)
        pt.Name = "PT_DAILY"
        sheet.Range("A1:L1").Merge()
        render(book, grid, master)
        excel.Visible = True
        for ws in (sheet, pt):
            ws.Activate()
            excel.ActiveWindow.Zoom = 80
        sheet.Activate()
        excel.ActiveWindow.SplitRow = 2
        excel.ActiveWindow.FreezePanes = True

        def execute(op):
            nonlocal rows, grid, master
            try:
                if op in ("MASTER", "PT_DAILY"):
                    book.Worksheets(op).Activate()
                    return
                command = op
                if op not in (*day.ACTIONS, "REFRESH"):
                    require(excel.ActiveWorkbook.FullName == book.FullName and
                            book.ActiveSheet.Name == pt.Name, "Επιλέξτε πρώτα θέση στο PT DAILY.")
                    cell = excel.ActiveCell
                    require(2 <= cell.Column <= 10, "Επιλέξτε στήλη ΦΘ.")
                    addr = chr(64 + cell.Column) + str(cell.Row)
                    require(addr in (day.HEADER_CELLS if op in ("WINDOW","CLEAR","RETURN")
                                     else day.ADDRESSES), "Επιλέξτε όνομα ΦΘ ή συνεδρία αντίστοιχα.")
                    command += "|" + addr
                    if op in ("CLEAR","TRANSFER"):
                        command += "|DAY"
                    elif op == "RESTORE":
                        command += "|HERE"
                    elif op != "WITHDRAW":
                        prompt = "Ώρα ΩΩ:ΛΛ"
                        if op == "COVER":
                            prompt = accepted.engine.choices(facts, rows, "OPTIONS|" + addr)
                        if op in ("WINDOW","MEDICAL"):
                            prompt = "Από–έως σε μορφή ΩΩ:ΛΛ-ΩΩ:ΛΛ"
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
                message = cover.preview(facts, rows, command)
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
            except Exception as exc:
                messagebox.showerror("Δεν ολοκληρώθηκε η αλλαγή", str(exc), parent=panel)

        tk.Label(panel, text="Εικονική ημέρα • Χωρίς αποθήκευση", pady=6).grid(row=0,columnspan=2)
        buttons = [("MASTER","MASTER"),("PT DAILY","PT_DAILY"),("Σήμερα","TODAY"),
                   ("Αύριο","TOMORROW"),("Δευτέρα","WED"),("Πέμπτη","THU"),("Παρασκευή","FRI"),
                   ("Ανανέωση","REFRESH"),("Απουσία ΦΘ","WINDOW"),("Πρόωρη επιστροφή","RETURN"),
                   ("Επιστροφή ΦΘ","CLEAR"),("Αναπλήρωση","COVER"),("Ανάκληση","WITHDRAW"),
                   ("Μετακίνηση","MOVE"),("Διακομιδή","TRANSFER"),("Επαναφορά","RESTORE"),
                   ("Ιατρική αναβολή","MEDICAL")]
        for i,(label,op) in enumerate(buttons):
            tk.Button(panel,text=label,width=19,command=lambda action=op: execute(action)).grid(
                row=1+i//2,column=i%2,sticky="ew")
        def stop():
            if messagebox.askyesno("Κλείσιμο δοκιμής","Κλείσιμο χωρίς αποθήκευση αλλαγών;",parent=panel):
                panel.quit()
        panel.protocol("WM_DELETE_WINDOW",stop)
        tk.Button(panel,text="Κλείσιμο",command=stop).grid(row=9,column=1,sticky="ew")
        panel.mainloop()
    finally:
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
    parser.parse_args()
    require(sys.platform == "win32", "Requires desktop Excel for Windows")
    run(ROOT / "Excel" / "previews")
