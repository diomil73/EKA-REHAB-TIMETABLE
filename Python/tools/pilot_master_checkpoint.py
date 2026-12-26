"""R06B: immutable fictional Excel checkpoints, replayed against the verified R05D."""
from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from tools import pilot_registry_day as registry
from tools.pilot_live_master import day, matrices, project, require

LOG = "R06B_EVENTS"
VERSION = "R06B_FICTIONAL_ONLY"
NAME = re.compile(r"EKA_R06B_\d{8}_\d{6}_[a-f0-9]{8}_([a-f0-9]{16})\.xlsx")
CLOCK = r"(?:[01][0-9]|2[0-3]):[0-5][0-9]"
SLOT = r"[B-J](?:[2-8]|1[2-8])"
HEAD = r"[B-J](?:1|11)"
ACTION = re.compile(
    rf"WINDOW\|{HEAD}\|{CLOCK}-{CLOCK}|RETURN\|{HEAD}\|{CLOCK}|CLEAR\|{HEAD}\|DAY"
    rf"|MOVE\|{SLOT}\|{CLOCK}|COVER\|{SLOT}\|{CLOCK}|WITHDRAW\|{SLOT}"
    rf"|TRANSFER\|{SLOT}\|DAY|RESTORE\|{SLOT}\|HERE|MEDICAL\|{SLOT}\|{CLOCK}-{CLOCK}")
R07_ABSENCE = re.compile(rf"(?:LEAVE|MEDICAL)\|{SLOT}\|DAY|(?:MEDICAL|DEPT|NOSHOW)\|{SLOT}\|HERE")
digest = day.r1.digest


LAYOUT = (("MASTER", "visible"), ("PT_DAILY", "visible"), (LOG, "veryHidden"))


def check_layout(actual, stage):
    details = ", ".join(f"{name!r}={state}" for name, state in actual)
    require(tuple(actual) == LAYOUT, f"R06B_LAYOUT [{stage}] {details}. "
            f"Αναμένονται MASTER=visible, PT_DAILY=visible, {LOG}=veryHidden.")


def new_book(excel):
    """Use one explicit macro-free template independent of local Excel defaults."""
    with TemporaryDirectory(prefix="EKA_R06B_") as folder:
        template = Path(folder) / "EKA_R06B.xltx"
        wb = Workbook()
        try:
            wb.template = True
            wb.active.title = "MASTER"
            wb.create_sheet("PT_DAILY")
            wb.create_sheet(LOG).sheet_state = "veryHidden"
            wb.save(template)
        finally:
            wb.close()
        return excel.Workbooks.Add(str(template))


def native_layout(book, stage):
    states = {-1:"visible", 0:"hidden", 2:"veryHidden"}
    actual = []
    for i in range(1, int(book.Sheets.Count)+1):
        ws = book.Sheets(i)
        value = int(ws.Visible)
        actual.append((str(ws.Name), states.get(value, f"Visible({value})")))
    check_layout(actual, stage)


def preflight(excel):
    """Check Excel's actual saved sheet metadata before replaying the long R05D chain."""
    book = new_book(excel)
    try:
        native_layout(book, "preflight/template")
        write_journal(book.Worksheets(LOG), journal("preflight", (), ()))
        with TemporaryDirectory(prefix="EKA_layout_") as folder:
            dest = Path(folder) / "probe.xlsx"
            book.SaveCopyAs(str(dest))
            wb = load_workbook(dest, read_only=True, keep_links=False)
            try:
                check_layout([(n, wb[n].sheet_state) for n in wb.sheetnames], "preflight/XLSX")
            finally:
                wb.close()
    finally:
        book.Close(SaveChanges=False)
    print("R06B_LAYOUT_PREFLIGHT=PASS", flush=True)


def title(grid):
    return "Ημερήσιο πρόγραμμα   •   " + grid.fields()[2] + "   •   Εικονικό δείγμα"


def journal(parent_hash, base, rows):
    require(tuple(rows[:len(base)]) == tuple(base), "Άλλαξε το αρχικό ιστορικό.")
    return (("R08_FICTIONAL_ONLY" if registry.enabled(base) else VERSION, parent_hash, str(len(base))), ("Ημέρα", "Ενέργεια", "Πλήθος"),
            *((date, action, count) for date, action, _, count in rows[len(base):]))


def write_journal(ws, values):
    ws.Unprotect()
    ws.UsedRange.ClearContents()
    target = ws.Range(f"A1:C{len(values)}")
    target.NumberFormat = "@"
    target.Value2 = values
    ws.Protect()
    if int(ws.Visible) != 2:
        ws.Visible = 2  # xlSheetVeryHidden


def read_book(data, parent_hash, base):
    require(len(data) <= 8_000_000, "Υπερβολικά μεγάλο αρχείο.")
    with ZipFile(BytesIO(data)) as archive:
        require(sum(i.file_size for i in archive.infolist()) <= 32_000_000
                and not any("vbaproject" in n.lower() or "externalLinks/" in n
                            for n in archive.namelist()), "Μη αναμενόμενο περιεχόμενο Excel.")
    book = load_workbook(BytesIO(data), read_only=True, keep_links=False)
    try:
        check_layout([(n, book[n].sheet_state) for n in book.sheetnames], "XLSX")
        log = book[LOG]
        require(log.max_column == 3 and log.max_row <= 10000, "Μη έγκυρο ιστορικό.")
        values = list(log.values)
        while values and values[-1] == (None,None,None):
            values.pop()
        require(tuple(values[:2]) == journal(parent_hash, base, base),
                "Το αντίγραφο ανήκει σε διαφορετική δοκιμή.")
        large_demo = bool(base and base[0][1] == "ASOF24")
        for date, cmd, count in values[2:]:
            require(isinstance(cmd, str) and (cmd in (*day.ACTIONS, "REFRESH") or ACTION.fullmatch(cmd)
                    or (large_demo and R07_ABSENCE.fullmatch(cmd))
                    or (registry.enabled(base) and registry.ADMIT.fullmatch(cmd)))
                    and date in {d.isoformat() for d in day.DATES}
                    and isinstance(count,str) and count.isdecimal(), "Άγνωστη ενέργεια.")
        sheets = []
        for name, width, limit in (("MASTER",12,10000),("PT_DAILY",11,18)):
            ws = book[name]
            require(ws.max_column == width and ws.max_row <= limit, "Λάθος διαστάσεις πίνακα.")
            values_read = [tuple("" if x is None else x for x in row) for row in ws.values]
            if registry.enabled(base) and name == "MASTER":
                # Excel may retain cleared row dimensions when opening a smaller registry.
                while values_read and all(x == "" for x in values_read[-1]):
                    values_read.pop()
            sheets.append(tuple(values_read))
        return tuple(values), tuple(sheets)
    finally:
        book.close()


def verify_views(sheets, grid, master, *, legacy_toolbar=False):
    data, work = matrices(grid, master)
    # Both previous R07 toolbar layouts are import-only. Compare all other cells.
    buttons = sheets[1][8][6:8] if len(sheets[1]) > 8 else None
    if legacy_toolbar and grid.large_demo and buttons in (("", ""), ("Πέμπτη", "Παρασκευή")):
        old_row = work[8][:6] + buttons + work[8][8:]
        work = work[:8] + (old_row,) + work[9:]
    # Match complete previous display formats only, never individual edited cells.
    if legacy_toolbar and grid.large_demo and sheets[0][1:] != data:
        prior = [dict(row, status=row["legacy_status"]) for row in master]
        medical = [dict(row, deferred={
            kind: [v for v in values if v.get("medical_window")]
            for kind, values in row.get("deferred", {}).items()
        }) for row in prior]
        for version in (prior, medical, [dict(row, deferred={}) for row in prior]):
            old_data, _ = matrices(grid, version)
            if sheets[0][1:] == old_data:
                data = old_data
                break
    require(sheets == (((title(grid),) + ("",)*11, *data), work),
            "Οι αποθηκευμένες προβολές διαφέρουν από το ιστορικό.")


def prefix(path, base=()):
    if registry.enabled(base):
        return "EKA_R08_"
    from tools.pilot_large_day import SEED
    return "EKA_R07_" if path.name == SEED else "EKA_R06B_"


def save(book, path, parent_hash, base, rows, grid, master):
    require(digest(path.read_bytes()) == parent_hash, "Άλλαξε το αρχικό βιβλίο.")
    values = journal(parent_hash, base, rows)
    native_layout(book, "before save")
    write_journal(book.Worksheets(LOG), values)
    with TemporaryDirectory(dir=path.parent, prefix="R06B_") as folder:
        temp = Path(folder) / "check.xlsx"
        book.SaveCopyAs(str(temp))
        data = temp.read_bytes()
        log, sheets = read_book(data, parent_hash, base)
        require(values == log, "Ατελής αποθήκευση κινήσεων.")
        verify_views(sheets, grid, master)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = path.parent / f"{prefix(path, base)}{stamp}_{uuid4().hex[:8]}_{digest(data)[:16]}.xlsx"
        # Publish only a complete, verified file, without replacing an earlier save.
        if sys.platform == "win32":
            temp.rename(dest)  # Windows rename fails if the destination exists.
        else:
            dest.hardlink_to(temp)
        return dest


def resume(file, path, parent_hash, base, facts, advance):
    start = prefix(path, base)
    require(file.name.startswith(start), "Άλλη έκδοση δοκιμής.")
    match = NAME.fullmatch("EKA_R06B_" + file.name[len(start):])
    require(match and not file.is_symlink() and file.resolve().parent == path.resolve().parent
            and file.stat().st_size <= 8_000_000, "Επιλέξτε αντίγραφο της δοκιμής από το Excel/previews.")
    require(digest(path.read_bytes()) == parent_hash, "Άλλαξε το αρχικό βιβλίο.")
    data = file.read_bytes()
    require(digest(data)[:16] == match[1], "Το αρχείο τροποποιήθηκε μετά την αποθήκευση.")
    log, sheets = read_book(data, parent_hash, base)
    rows = tuple(base)
    grid, master = project(path, facts, rows)
    for date, cmd, count in log[2:]:
        rows, grid, master = advance(path, facts, rows, cmd)
        require((date,count) == (grid.date,str(grid.count)), "Διαφορετική ημέρα ή πλήθος.")
    verify_views(sheets, grid, master, legacy_toolbar=not registry.enabled(base))
    if grid.large_demo and grid.index > 2:
        # Validate the original history first, then navigate to demo today.
        return advance(path, facts, rows, "TODAY")
    return rows, grid, master
