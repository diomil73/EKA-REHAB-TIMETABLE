"""R05B fictional PT cover bridge. Options are read-only and rechecked at booking."""
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import pilot_day_cover as cover
from tools.pilot_day_cover import day, interval, patient, moves, require, history, replay, plain, preview, project

PARENT = "DIOMIL_FUNCTIONAL_PILOT_377947bf0d83.xlsm"


def check_parent(evidence, root, rows):
    cover.check_parent(evidence, root, rows)
    receipt = json.loads(evidence.read(Path(PARENT).stem+"-exercise-accepted.json", 65536))
    require(receipt.get("scope") == "PT_COVER_1" and receipt.get("parent") == cover.PARENT
            and receipt.get("workbook") == PARENT and receipt.get("fictional_only") is True
            and receipt.get("production_acceptance") is False and receipt.get("reviewed_return") is True
            and receipt.get("sha256") == day.r1.digest(evidence.read(PARENT)), "R05A receipt changed")
    prior = history(root / PARENT)
    require(prior and rows[:len(prior)] == prior, "R05A events changed")


def choices(facts, rows, request):
    clean = plain(rows)
    i, _, pending, _ = interval.replay(facts, clean)
    headers = cover.headers_for(facts, day.DATES[i])
    active = replay(facts, rows)[0]
    found = [s for s in pending if request == "OPTIONS|" + patient.address(headers, s)
             and s.session_id not in active]
    require(len(found) == 1, "Επιλέξτε εκκρεμή συνεδρία ΦΘ.")
    _, week, effects, _ = patient.replay(facts, interval.base.stripped(interval.normalized(clean)))
    slots = cover.available_times(facts, week[i], found[0], active.values(), effects.values())
    require(slots, "Δεν υπάρχει διαθέσιμη ώρα αναπλήρωσης.")
    return (f"{day.DATES[i]:%d/%m/%Y} · {cover.COVER}\r\nΔιαθέσιμες ώρες\r\n"
            + "   ".join(t.strftime("%H:%M") for t in slots) + "\r\nΓράψτε ώρα σε μορφή ΩΩ:ΛΛ.")


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
