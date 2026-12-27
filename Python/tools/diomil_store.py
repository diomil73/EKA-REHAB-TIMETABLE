"""Local fictional workspace. Each committed revision is a complete, recoverable day state."""
from contextlib import closing
from datetime import date, datetime, timedelta
from pathlib import Path
import json
import sqlite3

SCHEMA = 1


def workday(d, step=1):
    while d.weekday() > 4:
        d += timedelta(days=step)
    return d


def next_day(d):
    return workday(d + timedelta(days=1))


def initial(start=None):
    today = workday(start or date.today()).isoformat()
    return dict(today=today, patients=[], programme=[], therapists=["ΦΘ 01"], retired=[],
                students=[], actions={}, closed={}, next_id=1)


class Store:
    def __init__(self, path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with closing(sqlite3.connect(self.path)) as db:
            version = db.execute("PRAGMA user_version").fetchone()[0]
            if version == 0:
                if db.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchone():
                    raise RuntimeError("Άγνωστη βάση δεδομένων.")
                with db:
                    db.execute("BEGIN IMMEDIATE")
                    db.execute("CREATE TABLE revisions(id INTEGER PRIMARY KEY, stamp TEXT, label TEXT, payload TEXT)")
                    db.execute("CREATE TABLE outcomes(revision INTEGER PRIMARY KEY, payload TEXT)")
                    db.execute(f"PRAGMA user_version={SCHEMA}")
            elif version != SCHEMA:
                raise RuntimeError("Απαιτείται συμβατή έκδοση του DIOMIL. Η βάση παραμένει ανέπαφη.")
        self.revision = 0

    def load(self):
        with closing(sqlite3.connect(self.path)) as db:
            row = db.execute("SELECT id,payload FROM revisions ORDER BY id DESC LIMIT 1").fetchone()
        if row is None:
            return None
        self.revision = row[0]
        return json.loads(row[1])

    def history(self):
        with closing(sqlite3.connect(self.path)) as db:
            return db.execute("SELECT id,stamp,label FROM revisions ORDER BY id DESC").fetchall()

    def read(self, revision):
        with closing(sqlite3.connect(self.path)) as db:
            row = db.execute("SELECT payload FROM revisions WHERE id=?", (revision,)).fetchone()
        if row is None:
            raise ValueError("Η έκδοση δεν βρέθηκε.")
        return json.loads(row[0])

    def outcomes(self, revision):
        with closing(sqlite3.connect(self.path)) as db:
            row = db.execute("SELECT payload FROM outcomes WHERE revision=?", (revision,)).fetchone()
        if not row:
            raise RuntimeError("Δεν βρέθηκε κλείσιμο ημέρας.")
        return json.loads(row[0])

    def commit(self, state, label, outcomes=None):
        payload = json.dumps(state, ensure_ascii=False, allow_nan=False)
        with closing(sqlite3.connect(self.path)) as db, db:
            db.execute("BEGIN IMMEDIATE")
            current = db.execute("SELECT COALESCE(MAX(id),0) FROM revisions").fetchone()[0]
            if current != self.revision:
                raise RuntimeError("Το πρόγραμμα άλλαξε σε άλλο παράθυρο. Ανοίξτε το ξανά.")
            new = db.execute("INSERT INTO revisions(stamp,label,payload) VALUES(?,?,?)",
                             (datetime.now().isoformat(timespec="seconds"), label, payload)).lastrowid
            if outcomes is not None:
                db.execute("INSERT INTO outcomes VALUES(?,?)", (new, json.dumps(outcomes, ensure_ascii=False)))
        self.revision = new

    def backup(self):
        dest = self.path.with_name("DIOMIL_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".sqlite3")
        with dest.open("xb"):
            pass
        with closing(sqlite3.connect(self.path)) as src, closing(sqlite3.connect(dest)) as out:
            src.backup(out)
            if out.execute("PRAGMA integrity_check").fetchone() != ("ok",):
                raise RuntimeError("Το αντίγραφο δεν επαληθεύτηκε.")
        return dest
