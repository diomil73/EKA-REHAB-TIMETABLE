"""Reproducible, entirely synthetic R07 census. No clinical source workbook."""
from dataclasses import asdict, dataclass
from datetime import time
import json
from rehab_core.models import Patient, BaseScheduleEntry
from tools import pilot_day_check as day

EXCEL_BUSY = {-2147418111, -2146777998, -2147417846}
SEED = "EKA_R07_100_V1.json"
OTHER = ("Πισίνα","Ανακλινόμενο","Εργο","Λογο","ΕΦΑ","Ψυχ")
WEEK = "Δε-Τρ-Τε-Πε-Πα"


@dataclass(frozen=True)
class LargeTeam(day.staff.Staff):
    reserve_demo_cover = True


def build():
    team = LargeTeam(tuple(f"ΦΘ {i:02}" for i in range(1,17)))
    patients, entries = [], []
    slots = day.THERAPIST_DAILY_TIMES
    for i in range(100):
        pid = f"R07-{i+1:03}"
        room = ("Α" if i < 50 else "Β") + f"{(i%50)//3+1:02}"
        patients.append(Patient(pid, f"Ασθενής {i+1:03}", room=room, status="παρών",
                                responsible_doctor=f"Ιατρός {i%8+1:02}"))
        provider, slot = ((0, i*3) if i < 2 else (1+(i-2)%15, (i-2)//15))
        entries.append(BaseScheduleEntry(pid+"-pt", pid, "ΦΘ", slots[slot], WEEK,
                                         team.therapists[provider]))
        # Keep the original demonstration's two free alternate times.
        if i < 2:
            free = ((1,3,6,7,8),(2,0,1,6,7))[i]
            clocks = (*slots, time(13,45), time(14,30))
            kinds = ("Εργο","Πισίνα","Ανακλινόμενο","Λογο","ΕΦΑ")
        else:
            free = tuple((slot+k)%7 for k in range(1,6))
            clocks = slots
            kinds = tuple(OTHER[(i+k)%6] for k in range(5))
        for k, (kind, pos) in enumerate(zip(kinds,free,strict=True)):
            entries.append(BaseScheduleEntry(pid+f"-{k}", pid, kind, clocks[pos],
                                             WEEK if k < 4 else "Τρ-Πε"))
    return (tuple(patients),tuple(entries),team,(),(),())


def bind(root):
    facts = build()
    raw = json.dumps([asdict(x) for x in (*facts[0],*facts[1],facts[2])],
                     sort_keys=True, default=str, ensure_ascii=False).encode("utf-8")
    root.mkdir(exist_ok=True,parents=True)
    file = root / SEED
    if not file.exists():
        with file.open("xb") as stream:
            stream.write(raw)

    class Evidence:
        def unchanged(self):
            day.require(not file.is_symlink() and file.read_bytes() == raw, "R07 sample differs")

    evidence = Evidence()
    evidence.unchanged()
    rows = ((day.DATES[1].isoformat(),"ASOF24","R04_memory0","100"),)
    return evidence, raw, facts, None, None, rows


# Toolbar lives between the two grids. Selecting a command arms just one target.
COMMANDS = {
    "D9": ("Δευτέρα","WED"), "E9": ("Τρίτη · Σήμερα","TODAY"),
    "F9": ("Τετάρτη · Αύριο","TOMORROW"),
    "G9": ("Όλη η ημέρα","ABSENCE_DAY"), "H9": ("Μία συνεδρία","ABSENCE_SESSION"),
    "I9": ("Ανανέωση","REFRESH"),
    "J9": ("MASTER","MASTER"), "K9": ("Ακύρωση επιλογής","CANCEL"),
    "A10": ("Απουσία ΦΘ","WINDOW"), "B10": ("Πρόωρη επιστροφή","RETURN"),
    "C10": ("Επιστροφή ΦΘ","CLEAR"), "D10": ("Αναπλήρωση","COVER"),
    "E10": ("Ανάκληση","WITHDRAW"), "F10": ("Μετακίνηση","MOVE"),
    "G10": ("Διακομιδή","TRANSFER"), "H10": ("Ιατρική αναβολή","MEDICAL"),
    "I10": ("Επαναφορά","RESTORE"), "J10": ("Αποθήκευση","SAVE"), "K10": ("Άνοιγμα","OPEN")
}
HEAD_OPS = ("WINDOW","RETURN","CLEAR")
ABSENCE_CHOICES = {
    "ABSENCE_DAY": (("Προσωρινό εξιτήριο", "LEAVE", "DAY"),
                    ("Ιατρική αναβολή", "MEDICAL", "DAY")),
    "ABSENCE_SESSION": (("Ιατρική αναβολή", "MEDICAL", "HERE"),
                        ("Αναβολή τμήματος", "DEPT", "HERE"),
                        ("Δεν προσήλθε", "NOSHOW", "HERE")),
}


def absence_command(menu, address, choice):
    day.require(address in day.ADDRESSES, "Επιλέξτε θέση θεραπείας.")
    if choice is None:
        return None
    for label, action, scope in ABSENCE_CHOICES[menu]:
        if choice == label:
            return f"{action}|{address}|{scope}"
    raise ValueError("Άγνωστη αιτία.")


CELL_OPS = ("COVER","WITHDRAW","MOVE","TRANSFER","MEDICAL","RESTORE", *ABSENCE_CHOICES)


def toolbar_transition(armed, address):
    if address in COMMANDS:
        op = COMMANDS[address][1]
        if op in HEAD_OPS + CELL_OPS:
            return op, None
        return None, op
    if armed and address in (day.HEADER_CELLS if armed in HEAD_OPS else day.ADDRESSES):
        return None, armed
    return None, None


def decorate(sheet, pt, grid, last):
    """Style only the large pilot. Leave the two-person read-back unchanged."""
    regions = [sheet.Range(f"A2:L{last}")]
    if pt is not None:
        regions.append(pt.Range("A1:K18"))
    for region in regions:
        region.Borders.LineStyle = 1
        region.Borders.Weight = 2
        region.Borders.Color = 0xDACEBF
    sheet.Range("A1:L1").RowHeight = 28
    sheet.Range("A1:L1").HorizontalAlignment = -4108
    sheet.Range("A1:L1").Font.Size = 14
    sheet.Range("A2:L2").RowHeight = 31
    sheet.Range(f"A3:L{last}").RowHeight = 34
    sheet.Columns(1).ColumnWidth = 10
    sheet.Columns(12).ColumnWidth = 27
    sheet.Columns(2).ColumnWidth = 19
    sheet.Columns(3).ColumnWidth = 18
    sheet.Range(f"D3:K{last}").ColumnWidth = 12
    sheet.Columns(6).ColumnWidth = 15
    sheet.Columns(11).ColumnWidth = 16
    sheet.Range(f"A3:B{min(52,last)}").Interior.Color = 0xF5EFE1
    if last >= 53:
        sheet.Range(f"A53:B{last}").Interior.Color = 0xE8F4E0
        sheet.Range("A53:L53").Borders.Item(8).Weight = 3
    if pt is None:
        return
    pt.Range("A1:K18").RowHeight = 34
    pt.Range("A1:K1").RowHeight = 24
    pt.Range("A11:K11").RowHeight = 24
    pt.Range("A9:K10").RowHeight = 27
    pt.Range("A9:K10").Font.Size = 9
    pt.Range("A9:K10").Font.Bold = True
    pt.Range("A9:K10").Font.Color = 0xFFFFFF
    pt.Range("D9:K9").Interior.Color = 0x83512B
    pt.Range("G9:H9").Interior.Color = 0x635F0B
    pt.Range("A10:I10").Interior.Color = 0x635F0B
    pt.Range("J10:K10").Interior.Color = 0x503329
    pt.Range("A1:A18").ColumnWidth = 14
    pt.Range("D1:D18").ColumnWidth = 22
    for start in (2,12):
        for row in range(start, start+7):
            if row % 2:
                pt.Range(f"B{row}:J{row}").Interior.Color = 0xFFFFFF
        pt.Range(f"A{start}:A{start+6}").Font.Bold = True
        pt.Range(f"K{start}:K{start+6}").Interior.Color = 0xDEFAFF
    for c in grid.cells:
        text = c.value or ""
        if " → " in text or text.startswith(("ΑΝΑΠΛ.", "ΕΚΚΡΕΜΕΙ")) or c.cell in grid.struck:
            cell = pt.Range(c.cell)
            if " → " in text:
                cell.Interior.Color = 0xF4E7D7
                cell.Font.Italic = True
                cell.Font.Size = 9
            elif text.startswith("ΑΝΑΠΛ."):
                cell.Interior.Color = 0xC9EED2
                cell.Font.Bold = True
            else:
                cell.Interior.Color = 0xAEDEFF if text.startswith("ΕΚΚΡΕΜΕΙ") else 0xD5D5FC


def attach(panel, excel, book, pt, execute, save, reopen, status, *, paused=None):
    armed = None
    busy_count = 0

    def poll():
        nonlocal armed, busy_count
        reading = True
        try:
            if paused and paused():
                armed = None
                return
            if not excel.Workbooks.Count:
                panel.quit()
                return
            active = excel.ActiveWorkbook
            if active is None or active.FullName != book.FullName or book.ActiveSheet.Name != "PT_DAILY":
                armed = None
                return
            target = excel.ActiveCell
            addr = chr(64 + target.Column) + str(target.Row)
            # Finish all Excel reads and reset the button before consuming the click.
            if addr in COMMANDS:
                pt.Range("A9").Select()
            reading = False
            if busy_count >= 5:
                status.set("Επιλέξτε όνομα ΦΘ" if armed in HEAD_OPS else
                           "Επιλέξτε θέση θεραπείας" if armed else "Επιλέξτε ενέργεια στο PT DAILY")
            busy_count = 0
            if armed and addr == "A9":
                return
            if not armed and addr not in COMMANDS:
                return
            armed, op = toolbar_transition(armed, addr)
            if armed:
                prompt = "όνομα ΦΘ" if armed in HEAD_OPS else "θέση θεραπείας"
                status.set("Επιλέξτε " + prompt)
            else:
                status.set("Επιλέξτε ενέργεια στο PT DAILY")
                if op == "SAVE":
                    save()
                elif op == "OPEN":
                    reopen()
                elif op and op != "CANCEL":
                    execute(op)
        except Exception as exc:
            code = getattr(exc, "hresult", None)
            if reading and code in EXCEL_BUSY:
                # The next scheduled poll reads the current selection. Never replay actions.
                busy_count += 1
                if busy_count <= 5:
                    print(f"R07_POLL_BUSY={code} ATTEMPT={busy_count}", flush=True)
                if busy_count == 5:
                    status.set("Αναμονή απόκρισης του Excel…")
                return
            armed, busy_count = None, 0
            print(f"R07_TOOLBAR_ERROR={exc}", flush=True)
            status.set("Excel • " + str(exc)[:48])
        finally:
            panel.after(220, poll)
    panel.after(220, poll)
