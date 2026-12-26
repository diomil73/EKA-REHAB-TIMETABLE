"""R04B: replay one-day PT moves on the fictional pilot view only."""
from dataclasses import replace
import json
from pathlib import Path
import re
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))

from tools import pilot_day_check as day
from tools.pilot_daily_scope import check_pilot_request
from rehab_core.base_schedule import pattern_applies_on_date
from rehab_core.patient_schedule import _duration_minutes, _intervals_overlap

require = day.require
PARENT = "DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm"
CLOCKS = {t.strftime("%H:%M"): t for t in day.THERAPIST_DAILY_TIMES}
MOVE = re.compile(r"MOVE\|([B-J](?:[2-8]|1[2-8]))\|([0-9]{2}:[0-9]{2})")


def history(path, *, normalize=None):
    book = day.load_workbook(path, read_only=True, data_only=False)
    try:
        log = book[day.LOG]
        require(log.sheet_state == "veryHidden" and tuple(c.value for c in log[1]) == day.HEADERS,
                "Unexpected date log")
        rows = tuple(log.iter_rows(min_row=2, values_only=True))
        if normalize:
            day.validate_history(normalize(rows))
        else:
            day.validate_history((date, "REFRESH" if MOVE.fullmatch(action) else action, folder, count)
                                 for date, action, folder, count in rows)
        return rows
    finally:
        book.close()


def move(pair, date, headers, address, clock):
    entries, sessions = pair
    row = int(address[1:])
    provider = headers[ord(address[0])-ord("B") + (9 if row > 10 else 0)]
    old = day.THERAPIST_DAILY_TIMES[(row-2) % 10]
    matches = [s for s in sessions if s.therapist_id == provider and s.start_time == old]
    require(len(matches) == 1 and matches[0].treatment == "ΦΘ", "Επιλέξτε μία συνεδρία ΦΘ.")
    target = matches[0]
    require(clock in CLOCKS and CLOCKS[clock] != old, "Επιλέξτε διαφορετική ώρα του πίνακα.")
    new = CLOCKS[clock]
    key = target.session_id.rsplit("@", 1)[0]
    for e in entries:
        if e.base_entry_id == key or not pattern_applies_on_date(e.day_pattern, date):
            continue
        if _intervals_overlap(new, _duration_minutes(target.treatment),
                              e.start_time, _duration_minutes(e.treatment)):
            require(e.patient_id != target.patient_id, "Ο ασθενής έχει άλλη θεραπεία αυτή την ώρα.")
            if e.treatment in day.PHYSIOTHERAPIST_RESOURCE_TREATMENTS:
                require(day._provider_key(e.therapist_id) != day._provider_key(provider),
                        "Η ώρα του φυσικοθεραπευτή είναι κατειλημμένη.")
    return (tuple(replace(e, start_time=new) if e.base_entry_id == key else e for e in entries),
            tuple(replace(s, start_time=new) if s == target else s for s in sessions))


def replay(facts, rows, request=None):
    people, entries, staff, _, _, changes = facts
    week = list(day.week(entries, people, changes, team=staff))
    index = None
    commands = tuple(rows)
    if request is not None:
        commands += ((None, request, None, None),)
    for date, action, _, count in commands:
        match = MOVE.fullmatch(action)
        if match or action == "REFRESH":
            require(index is not None, "Select a date first")
        else:
            index = day.resolve(action, ())
        service = day.DATES[index]
        if match:
            headers, _ = day.team_headers(staff, service)
            week[index] = move(week[index], service, headers, *match.groups())
        if date is not None:
            require(date == service.isoformat() and count == str(len(week[index][1])),
                    "Saved date or count differs")
    return index, tuple(week)


def project(path, facts, rows, request=None):
    index, week = replay(facts, rows, request)
    require(index is not None, "Select a date first")
    return day.render(path, facts[0], facts[2], week, index, pt_team=True)


def main(folder, *, engine=None):
    root = ROOT / "Excel" / "previews"
    require(folder.parent.resolve() == root.resolve() and re.fullmatch(day.FOLDER, folder.name), "R04B path")
    evidence = day.r2._Evidence(root)
    prefix = folder.name + "/"
    try:
        day.r1.validate_package(evidence.read(prefix + "before.xlsm"))
        path = folder / "before.xlsm"
        request = evidence.read(prefix + "request.txt", 64).decode("utf-8-sig")
        facts = day.facts(path, pt_team=True)
        rows = engine.history(path) if engine else history(path)
        parent = root / PARENT
        accepted = json.loads(evidence.read(parent.stem + "-exercise-accepted.json", 65536))
        require(accepted.get("scope") == day.PT_SCOPE and accepted.get("workbook") == PARENT
                and accepted.get("fictional_only") is True and accepted.get("production_acceptance") is False
                and accepted.get("sha256") == day.r1.digest(evidence.read(PARENT)),
                "R04 binding changed")
        prior = day.history(parent)
        require(prior and rows[:len(prior)] == prior and facts == day.facts(parent, pt_team=True),
                "R04B requires unchanged accepted programme and history")
        check_pilot_request(rows, request, day.DATES, day.ACTIONS)
        if engine:
            engine.check_parent(evidence, root, rows)
            day.check_saved(path, engine.project(path, facts, rows))
            if request.startswith("OPTIONS|") and hasattr(engine, "choices"):
                prompt = engine.choices(facts, rows, request)
                evidence.unchanged()
                with (folder / "options.txt").open("x", encoding="utf-8-sig", newline="") as out:
                    out.write(prompt)
                return 0
            answer = engine.project(path, facts, rows, request).wire()
            message = engine.preview(facts, rows, request)
            if message:
                with (folder / "preview.txt").open("x", encoding="utf-8-sig", newline="") as out:
                    out.write(message)
        else:
            answer = project(path, facts, rows, request).wire()
        if not engine and request.startswith("MOVE"):
            day.check_saved(path, project(path, facts, rows))
        evidence.unchanged()
        with (folder / "plan.txt").open("x", encoding="utf-8-sig") as out:
            out.write(answer)
    except Exception as exc:
        with (folder / "failure.log").open("x", encoding="utf-8") as out:
            traceback.print_exc(file=out)
        with (folder / "error.txt").open("x", encoding="utf-8-sig") as out:
            out.write(str(exc)[:240])
        return 2
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(main(Path(sys.argv[1])))
