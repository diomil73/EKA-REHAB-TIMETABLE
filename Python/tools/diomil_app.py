"""DIOMIL. Single-operator, persistent fictional timetable for desktop Excel."""
from copy import deepcopy
from datetime import date, timedelta
from pathlib import Path
import sys
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import diomil_work as work, start_fictional_live_master as live
from tools.diomil_store import Store, initial, next_day

PREVIEWS = ROOT / "Excel" / "previews"
DB = ROOT / "Excel" / "workspace" / "DIOMIL.sqlite3"
NAV = {"TODAY", "TOMORROW", "WED", "REFRESH"}


def modal(parent, title, build):
    w = tk.Toplevel(parent)
    w.withdraw()
    w.title("DIOMIL  •  " + title)
    w.attributes("-topmost", True)
    frame = ttk.Frame(w, padding=16)
    frame.pack(fill="both", expand=True)
    result = []

    def done(value=None):
        result.append(value)
        w.destroy()

    w.bind("<Escape>", lambda e: done())
    w.protocol("WM_DELETE_WINDOW", done)
    build(frame, done)
    w.update_idletasks()
    left = max(0, (w.winfo_screenwidth()-w.winfo_reqwidth())//2)
    top = max(0, (w.winfo_screenheight()-w.winfo_reqheight())//2)
    w.geometry(f"+{left}+{top}")
    w.deiconify()
    w.wait_visibility()
    w.grab_set()
    parent.wait_window(w)
    return result[0] if result else None


def choose(parent, title, items, *, search=False):
    def build(frame, done):
        ttk.Label(frame, text=title, font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 10))
        if not search:
            for label, key in items:
                ttk.Button(frame, text=label, command=lambda k=key: done(k), width=48).pack(fill="x", pady=3)
        else:
            query = tk.StringVar()
            box = ttk.Entry(frame, textvariable=query)
            box.pack(fill="x", pady=(0, 6))
            box.focus_set()
            area = ttk.Frame(frame)
            area.pack(fill="both", expand=True)
            listing = tk.Listbox(area, height=15, width=82, font=("Segoe UI", 10), exportselection=False)
            scroll = ttk.Scrollbar(area, command=listing.yview)
            listing.configure(yscrollcommand=scroll.set)
            scroll.pack(side="right", fill="y")
            listing.pack(fill="both", expand=True)
            keys = []

            def refresh(*args):
                keys.clear()
                listing.delete(0, "end")
                for label, key in items:
                    if query.get().strip().casefold() in label.casefold():
                        listing.insert("end", label)
                        keys.append(key)
                if keys:
                    listing.selection_set(0)

            def select(*args):
                if listing.curselection():
                    done(keys[listing.curselection()[0]])

            query.trace_add("write", refresh)
            listing.bind("<Double-1>", select)
            listing.bind("<Return>", select)
            box.bind("<Return>", select)
            refresh()
            ttk.Button(frame, text="Επιλογή", command=select).pack(fill="x", pady=4)
        ttk.Button(frame, text="Ακύρωση", command=done).pack(fill="x", pady=(6, 0))
    return modal(parent, title, build)


def form(parent, title, fields):
    def build(frame, done):
        ttk.Label(frame, text=title, font=("Segoe UI", 12, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))
        getters = []
        for i, (label, value, options) in enumerate(fields, 1):
            ttk.Label(frame, text=label).grid(row=i, column=0, sticky="w", padx=(0, 12))
            if options == "days":
                panel = ttk.Frame(frame)
                selected = []
                for n, token in enumerate(work.DAYS):
                    flag = tk.BooleanVar(value=n in work.parse_day_pattern(value))
                    ttk.Checkbutton(panel, text=token, variable=flag).pack(side="left")
                    selected.append((token, flag))
                panel.grid(row=i, column=1, sticky="w")
                getters.append(lambda flags=selected: "-".join(t for t, f in flags if f.get()))
            else:
                var = tk.StringVar(value=value)
                if options:
                    entry = ttk.Combobox(frame, values=options, textvariable=var, state="readonly", width=33)
                else:
                    entry = ttk.Entry(frame, textvariable=var, width=36)
                entry.grid(row=i, column=1, pady=5, sticky="ew")
                getters.append(var.get)
        ttk.Button(frame, text="Ακύρωση", command=done).grid(row=i+1, column=0, pady=(14, 0))
        ttk.Button(frame, text="Καταχώριση", command=lambda: done([f().strip() for f in getters])).grid(
            row=i+1, column=1, pady=(14, 0), sticky="ew")
    return modal(parent, title, build)


def review(panel, records):
    decisions = {}

    def build(frame, done):
        head = ttk.Label(frame, font=("Segoe UI", 11, "bold"))
        head.pack(anchor="w", pady=6)
        area = ttk.Frame(frame)
        area.pack(fill="both", expand=True)
        listing = tk.Listbox(area, height=18, width=92, font=("Segoe UI", 10), selectmode="extended",
                             exportselection=False)
        bar = ttk.Scrollbar(area, command=listing.yview)
        listing.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        listing.pack(fill="both", expand=True)

        def refresh():
            first = listing.yview()[0]
            listing.delete(0, "end")
            left = 0
            for i, item in enumerate(records):
                code = item["reason"] or decisions.get(item["sid"])
                left += not code
                listing.insert("end", f"{work.RESULTS.get(code, 'Εκκρεμεί')}   •   {item['clock']}   "
                               f"{item['name']}   {item['treatment']}   {item['provider']}")
                if item["reason"]:
                    listing.itemconfigure(i, fg="#8a3836")
                elif code:
                    listing.itemconfigure(i, fg="#146354")
            listing.yview_moveto(first)
            head.configure(text=f"{len(records)} συνεδρίες    •    {left} χωρίς τελική έκβαση")
            finish.configure(state="disabled" if left else "normal")

        def mark(code, remaining=False):
            for i in (range(len(records)) if remaining else listing.curselection()):
                item = records[i]
                if not item["reason"] and (not remaining or item["sid"] not in decisions):
                    decisions[item["sid"]] = code
            refresh()

        buttons = ttk.Frame(frame)
        buttons.pack(pady=8)
        for code in ("DONE","NOSHOW","MEDICAL","DEPT"):
            ttk.Button(buttons, text=work.RESULTS[code], command=lambda c=code: mark(c)).pack(side="left", padx=3)
        ttk.Button(frame, text="Επιβεβαιώνω ότι έγιναν όλες οι υπόλοιπες ενεργές συνεδρίες",
                   command=lambda: mark("DONE", True)).pack(pady=4)
        finish = ttk.Button(frame, text="Συνέχεια στο κλείσιμο", command=lambda: done(decisions))
        finish.pack(side="right", pady=6)
        ttk.Button(frame, text="Ακύρωση", command=done).pack(side="left")
        refresh()
    return modal(panel, "Έκβαση ανά συνεδρία", build)


def start_state(panel):
    while True:
        mode = choose(panel, "Νέο μητρώο • μόνο εικονικά δεδομένα", [
            ("Κενό μητρώο", "blank"), ("Επεξεργάσιμο δείγμα 100 ασθενών", "large"),
            ("Εισαγωγή αποθήκευσης R07 ή R08", "import")])
        if not mode:
            return None
        if mode == "import":
            name = filedialog.askopenfilename(parent=panel, initialdir=str(PREVIEWS),
                title="Εικονικό αντίγραφο στο Excel/previews", filetypes=[("DIOMIL", "EKA_R0*.xlsx")])
            if not name:
                continue
            path = Path(name)
            work.require(path.parent.resolve() == PREVIEWS.resolve(), "Επιλέξτε από το Excel/previews.")
            return work.import_snapshot(path, live)
        return initial() if mode == "blank" else work.from_facts(work.large.build(), None)


class App:
    def __init__(self, panel, store, state, excel, book, pt, status):
        self.panel, self.store, self.state = panel, store, state
        self.excel, self.book, self.pt, self.status = excel, book, pt, status
        self.target = self.today()
        self.busy = False

    def today(self):
        return date.fromisoformat(self.state["today"])

    def say(self):
        self.status.set(f"{self.target:%d/%m/%Y}  •  {len(work.patients(self.state, self.target.isoformat()))} ασθενείς")

    def confirm(self, text):
        return messagebox.askyesno("DIOMIL • Επιβεβαίωση", text, parent=self.panel)

    def commit(self, state, label, target=None, *, restore=False, outcomes=None):
        target = target or self.today()
        work.validate(state, None if restore else self.state)
        projection = work.project(state, target)
        try:
            live.render(self.book, *projection)
            self.book.Saved = True
            self.store.commit(state, label, outcomes)
        except Exception:
            live.render(self.book, *work.project(self.state, self.target))
            raise
        self.state, self.target = state, target
        self.say()
        print(f"DIOMIL_SAVED={self.store.revision} DAY={target}", flush=True)

    def patient(self, pid=None):
        p = work.person(self.state, pid) if pid else {}
        values = form(self.panel, "Στοιχεία εικονικού ασθενή", [
            ("Εικονικό όνομα", p.get("display_name", f"Ασθενής DEMO {self.state['next_id']:03}"), None),
            ("Θάλαμος", p.get("room") or "Α01", None),
            ("Ιατρός", p.get("responsible_doctor") or "", None)])
        if values:
            draft = deepcopy(self.state)
            new_id = work.register(draft, *values, pid=pid)
            self.commit(draft, "Στοιχεία ασθενή " + new_id)
            if pid is None:
                self.programme(new_id)

    def programme(self, pid):
        p = work.person(self.state, pid)
        while True:
            entries = [a for a in self.state["programme"] if a["patient_id"] == pid]
            choice = choose(self.panel, p["display_name"] + " • Εβδομαδιαίο πρόγραμμα",
                [("+ Προσθήκη θεραπείας", "new")] +
                [(f"{a['treatment']}  {a['start_time']}  {a['day_pattern']}  {a['therapist_id'] or ''}", a)
                 for a in entries])
            if not choice:
                return
            old = {} if choice == "new" else choice
            if old:
                action = choose(self.panel, old["treatment"], [("Αλλαγή προγράμματος", "edit"),
                                                            ("Αφαίρεση ανάθεσης", "remove")])
                if action == "remove":
                    if self.confirm("Αφαίρεση της συγκεκριμένης εβδομαδιαίας ανάθεσης;"):
                        draft = deepcopy(self.state)
                        work.remove_plan(draft, pid, old["base_entry_id"])
                        self.commit(draft, "Αφαίρεση θεραπείας " + pid)
                    continue
                if not action:
                    continue
            kind = old.get("treatment") or choose(self.panel, "Θεραπεία", [(k, k) for k in work.KINDS])
            if not kind:
                continue
            pt = kind in work.PT
            values = form(self.panel, kind + " • " + p["display_name"], [
                ("Ημέρες", old.get("day_pattern", "Καθ/να"), "days"),
                ("Ώρα", old.get("start_time", "08:30"), work.TIMES if pt else work.ALL_TIMES),
                ("ΦΘ" if pt else "Πάροχος (προαιρετικό)", old.get("therapist_id") or
                 (self.state["therapists"][0] if pt else ""), self.state["therapists"] if pt else None)])
            if values:
                try:
                    draft = deepcopy(self.state)
                    pattern, clock, provider = values
                    work.plan(draft, pid, kind, clock, pattern, provider, old.get("base_entry_id"))
                    self.commit(draft, f"Πρόγραμμα {pid} • {kind}")
                except (ValueError, RuntimeError) as exc:
                    messagebox.showerror("Πρόγραμμα", str(exc), parent=self.panel)

    def roster(self):
        people = self.state["patients"]
        if not people:
            return self.patient()
        pid = choose(self.panel, "Μητρώο • αναζήτηση ονόματος, θαλάμου ή κωδικού",
            [(f"{p['patient_id']}   {p['room']}   {p['display_name']}   " +
              ("Εξιτήριο " + p["exit"] if p["exit"] else ""), p["patient_id"]) for p in people], search=True)
        if not pid:
            return
        p = work.person(self.state, pid)
        if p["exit"]:
            messagebox.showinfo("Εξιτήριο", "Τελευταία ενεργή ημέρα " + p["exit"], parent=self.panel)
            return
        action = choose(self.panel, p["display_name"], [("Στοιχεία ασθενή", "edit"),
            ("Εβδομαδιαίο πρόγραμμα", "plan"), ("Συνεδρίες ημέρας", "sessions"), ("Οριστικό εξιτήριο", "exit")])
        if action == "edit":
            self.patient(pid)
        elif action == "plan":
            self.programme(pid)
        elif action == "sessions":
            _, rows = work.project(self.state, self.target)
            slots = [item for row in rows for item in row.get("work_sessions", ()) if item["patient"] == pid]
            slot = choose(self.panel, p["display_name"] + " • Σήμερα",
                          [(f"{s['clock']}   {s['treatment']}   {s['provider']}   "
                            f"{work.RESULTS.get(s['reason'], '')}", s) for s in slots])
            if not slot:
                return
            options = [("Διακομιδή • ημέρα", "TRANSFER|DAY"), ("Προσωρινό εξιτήριο • ημέρα", "LEAVE|DAY"),
                       ("Ιατρική αναβολή • ημέρα", "MEDICAL|DAY"), ("Ιατρική αναβολή • συνεδρία", "MEDICAL|HERE"),
                       ("Αναβολή τμήματος", "DEPT|HERE"), ("Δεν προσήλθε", "NOSHOW|HERE")]
            if slot["reason"] in work.RESULTS:
                options = [("Επαναφορά της αλλαγής", "RESTORE|HERE")]
            code = choose(self.panel, f"{slot['treatment']}  {slot['clock']}", options)
            if code:
                draft = deepcopy(self.state)
                message = work.daily(draft, self.target, f"SESSION|{code}|{slot['sid']}")
                if message and self.confirm(message):
                    self.commit(draft, f"{pid} • {code}")
        elif action == "exit" and self.confirm(f"{p['display_name']}\nΤελευταία ενεργή ημέρα {self.today():%d/%m/%Y}. Συνέχεια;"):
            draft = deepcopy(self.state)
            work.discharge(draft, pid)
            self.commit(draft, "Εξιτήριο " + pid)

    def staff(self):
        staff = work.team(self.state, self.today())
        action = choose(self.panel, "Προσωπικό", [("Προσθήκη ΦΘ", "new"), ("Αποχώρηση ΦΘ", "leave"),
                                               ("Προσθήκη φοιτητή", "student"), ("Λήξη πρακτικής", "end")])
        cmd = None
        if action == "new":
            values = form(self.panel, "Προσθήκη ΦΘ", [("Εικονικό όνομα", "", None)])
            if values:
                cmd = "ADD_PT|" + work.day.staff.clean_name(values[0])
        elif action == "leave":
            pt = choose(self.panel, "Αποχώρηση ΦΘ", [(t, t) for t in staff.therapists])
            if pt and self.confirm("Αποχώρηση " + pt + ";"):
                cmd = "RETIRE_PT|" + pt
        elif action == "student":
            values = form(self.panel, "Προσθήκη φοιτητή", [("Εικονικό όνομα", "", None),
                ("Έναρξη", self.today().strftime("%d/%m/%Y"), None),
                ("Λήξη", (self.today()+timedelta(days=90)).strftime("%d/%m/%Y"), None),
                ("Επόπτης", staff.therapists[0], staff.therapists)])
            if values:
                work.require(all("|" not in v for v in values), "Μη έγκυρα στοιχεία.")
                cmd = "ADD_STUDENT|" + "|".join(values) + "|1|0"
        elif action == "end":
            sid = choose(self.panel, "Λήξη πρακτικής στο τέλος της ημέρας",
                         [(s.display_name, s.student_id) for s in staff.students if s.is_active(self.today())])
            if sid:
                cmd = "END_STUDENT|" + sid
        if cmd:
            draft = deepcopy(self.state)
            work.change_staff(draft, cmd)
            self.commit(draft, "Προσωπικό • " + cmd.split("|")[1])

    def history(self):
        key = choose(self.panel, "Ιστορικό εκδόσεων", [(f"{n}   {stamp}   {title}", n)
                     for n, stamp, title in self.store.history()], search=True)
        if key and key != self.store.revision and self.confirm(
                f"Επαναφορά της έκδοσης {key} ως νέα έκδοση; Το ιστορικό παραμένει διαθέσιμο."):
            draft = self.store.read(key)
            self.commit(draft, f"Επαναφορά έκδοσης {key}", date.fromisoformat(draft["today"]), restore=True)

    def navigate(self, op):
        today = self.today()
        if op == "WED":
            records = list(self.state["closed"])
            if not records:
                raise ValueError("Δεν υπάρχει προηγούμενη κλεισμένη ημέρα.")
            stamp = records[-1]
            old = self.store.read(self.state["closed"][stamp]["revision"] - 1)
            target = date.fromisoformat(stamp)
            projection = work.project(old, target)
            live.render(self.book, *projection)
            self.book.Saved = True
            self.target = target
            self.status.set(f"{target:%d/%m/%Y} • Μόνο ανάγνωση")
            return
        target = next_day(today) if op == "TOMORROW" else self.target if op == "REFRESH" else today
        if target < today:
            return self.navigate("WED")
        live.render(self.book, *work.project(self.state, target))
        self.book.Saved = True
        self.target = target
        self.say()

    def control(self, op):
        if self.busy:
            return
        self.busy = True
        try:
            if op in ("MASTER", "PT_DAILY"):
                self.book.Worksheets(op).Activate()
                return
            if op in NAV:
                return self.navigate(op)
            if op == "SAVE":
                dest = self.store.backup()
                return messagebox.showinfo("Αντίγραφο βάσης", str(dest), parent=self.panel)
            if op == "OPEN":
                return self.history()
            if op == "MANAGE":
                op = choose(self.panel, "Διαχείριση • εικονικά δεδομένα", [
                    ("Νέος ασθενής", "NEW"), ("Μητρώο ασθενών και πρόγραμμα", "ROSTER"),
                    ("Προσωπικό και φοιτητές", "STAFF"), ("Κλείσιμο ημέρας", "CLOSE"),
                    ("Σύνοψη ημερών", "STATS"), ("Ιστορικό εκδόσεων", "OPEN"),
                    ("Αντίγραφο ασφαλείας", "SAVE")])
                if not op:
                    return
                if op in ("OPEN", "SAVE"):
                    self.busy = False
                    return self.control(op)
                if op == "STATS":
                    stamp = choose(self.panel, "Κλεισμένες ημέρες • αποτελέσματα", [
                        (f"{stamp}   Ασθενείς {s['patients']}   Έγιναν {s['performed']}/{s['scheduled']}   Εξαιρέσεις {s['missed']}", stamp)
                        for stamp, s in reversed(list(self.state["closed"].items()))], search=True)
                    if stamp:
                        rows = self.store.outcomes(self.state["closed"][stamp]["revision"])
                        choose(self.panel, "Αναζήτηση ανά ασθενή, θεραπεία ή πάροχο", [
                            (f"{r['clock']}   {r['name']}   {r['treatment']}   {r['provider']}   "
                             f"{work.RESULTS[r['reason']]}", r["sid"]) for r in rows], search=True)
                    return
                work.require(self.target == self.today(), "Επιλέξτε πρώτα Σήμερα στο PT DAILY.")
                if op == "NEW":
                    return self.patient()
                if op == "ROSTER":
                    return self.roster()
                if op == "STAFF":
                    return self.staff()
                if op == "CLOSE":
                    decisions = review(self.panel, work.sessions(self.state))
                    if decisions is None or not self.confirm("Κλείσιμο ημέρας και μετάβαση στην επόμενη εργάσιμη;"):
                        return
                    draft = deepcopy(self.state)
                    outcomes = work.close_day(draft, decisions, self.store.revision + 1)
                    self.commit(draft, "Κλείσιμο " + self.state["today"], date.fromisoformat(draft["today"]), outcomes=outcomes)
                return
            self.daily(op)
        except Exception as exc:
            print("DIOMIL_ERROR", exc, flush=True)
            messagebox.showerror("Η ενέργεια δεν ολοκληρώθηκε", str(exc), parent=self.panel)
        finally:
            self.busy = False

    def daily(self, op):
        import pythoncom
        work.require(self.target >= self.today(), "Κλεισμένη ημέρα.")
        work.require(self.book.ActiveSheet.Name == "PT_DAILY", "Επιλέξτε θέση στο PT DAILY.")
        cell = self.excel.ActiveCell
        addr = chr(64 + cell.Column) + str(cell.Row)
        work.require(addr in (work.day.HEADER_CELLS if op in work.large.HEAD_OPS else work.day.ADDRESSES),
                     "Επιλέξτε έγκυρη θέση.")
        if op in work.large.ABSENCE_CHOICES:
            cmd = live.choose_absence(tk, self.panel, op, addr)
            if not cmd:
                return
        elif op in ("TRANSFER", "CLEAR"):
            cmd = f"{op}|{addr}|DAY"
        elif op == "RESTORE":
            cmd = f"RESTORE|{addr}|HERE"
        elif op == "WITHDRAW":
            cmd = f"WITHDRAW|{addr}"
        else:
            prompt = "Από–έως ΩΩ:ΛΛ-ΩΩ:ΛΛ" if op in ("MEDICAL", "WINDOW") else "Ώρα ΩΩ:ΛΛ"
            if op == "COVER":
                with work.calendar(self.target):
                    data, rows = work.context(self.state, self.target)
                    prompt = live.accepted.engine.choices(data, rows, "OPTIONS|" + addr)
            value = live.session_input(self.excel, op, prompt, pythoncom.Missing)
            if not value:
                return
            cmd = f"{op}|{addr}|{value}"
        draft = deepcopy(self.state)
        message = work.daily(draft, self.target, cmd)
        if op == "MOVE":
            message = f"Μετακίνηση της επιλεγμένης ΦΘ στις {value};"
        if message and not self.confirm(message):
            return
        self.commit(draft, f"{self.target} • {cmd}", self.target)


def run(panel, store, state):
    import win32api
    import win32com.client
    excel = win32com.client.DispatchEx("Excel.Application")
    book = view = None
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        work.require(int(excel.AutomationSecurity) == 3 and not excel.EnableEvents, "Excel isolation failed")
        book = live.checkpoint.new_book(excel)
        sheet, pt = book.Worksheets("MASTER"), book.Worksheets("PT_DAILY")
        sheet.Range("A1:L1").Merge()
        live.render(book, *work.project(state))
        book.Saved = True
        excel.Visible = True
        view = live.ApplicationView(excel, book)
        monitor = win32api.MonitorFromWindow(excel.Hwnd, 2)
        bounds = win32api.GetMonitorInfo(monitor)["Work"]
        view.show(sheet, pt, fraction=live.rail_geometry(bounds)[3])
        status = tk.StringVar()
        app = App(panel, store, state, excel, book, pt, status)
        app.say()
        live.application_bar(tk, panel, status, app.control, panel.quit, bounds, management=True)
        work.large.attach(panel, excel, book, pt, app.control, lambda: app.control("SAVE"),
                          lambda: app.control("OPEN"), status, paused=lambda: app.busy)

        def maintain():
            if not app.busy:
                try:
                    view.maintain()
                except Exception as exc:
                    if getattr(exc, "hresult", None) in (-2147417848, -2147023174, -2147023170):
                        panel.quit()
                        return
            panel.after(400, maintain)

        panel.after(400, maintain)
        print(f"DIOMIL_READY REVISION={store.revision} PATIENTS={len(work.patients(state))}", flush=True)
        panel.mainloop()
    finally:
        try:
            if view:
                view.restore()
        finally:
            if book is not None and excel.Workbooks.Count:
                book.Close(SaveChanges=False)
            if excel.Workbooks.Count == 0:
                excel.Quit()
            else:
                excel.EnableEvents = True


def main():
    panel = tk.Tk()
    panel.withdraw()
    panel.title("DIOMIL • Εικονικό μητρώο")
    panel.attributes("-topmost", True)
    try:
        store = Store(DB)
        state = store.load()
        if state is None:
            state = start_state(panel)
            if state is None:
                return
            work.validate(state)
            store.commit(state, "Αρχικό μητρώο")
        else:
            work.validate(state)
        run(panel, store, state)
    except Exception as exc:
        messagebox.showerror("DIOMIL", str(exc), parent=panel)
        raise
    finally:
        panel.destroy()


if __name__ == "__main__":
    main()
