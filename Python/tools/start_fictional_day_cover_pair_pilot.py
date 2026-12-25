"""R05C: two PT covers, separate dates and selective release on early return."""
import argparse
from pathlib import Path
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_cover_time_pilot as previous
from tools import pilot_day_cover_pair as engine

require = previous.require
SCOPE, VERSION, PREVIOUS = "PT_COVER_PAIR_1", "5C", "R05B"
ACCEPTED = "R05C_COVER_PAIR_EXERCISE_ACCEPTED=YES"
STEPS = ("WINDOW|B1|08:30-11:30", "COVER|B5|11:30", "COVER|B2|10:00",
         "TOMORROW", "TODAY", "REFRESH", "RETURN|B1|10:45", "CLEAR|B1|DAY")
DATES = (1,1,1,2,1,1,1,1)
EXPECTED = (2,1,0,0,0,0,0,0)
COVERS = (0,1,2,2,2,2,1,0)


def source():
    code = previous.source()
    require(code.count("pilot_day_cover_time.py") == 1, "R05B bridge changed")
    return code.replace("pilot_day_cover_time.py", "pilot_day_cover_pair.py")


def inspect(book, menu):
    previous.inspect(book, menu, build=source)


def install(book, menu):
    previous.install(book, menu, prior=previous, build=source, inspector=inspect)


def bind(root, name):
    return previous.bind(root, name, previous=previous, expected_name=engine.PARENT,
                         grandparent=previous.engine.PARENT, scope=previous.SCOPE, version=previous.VERSION)


def verify(path, facts, menu, pid, original):
    return previous.verify(path, facts, menu, pid, original, spec=sys.modules[__name__])


def operator_guide(provider, done):
    steps = (provider+" → Απουσία ΦΘ → 08:30-11:30 → Ναι",
             "Εκκρεμής 10:45 → Αναπλήρωση ΦΘ → 11:30 → Ναι",
             "Εκκρεμής 08:30 → Αναπλήρωση ΦΘ → ελέγξτε ότι λείπουν 09:15 και 11:30 → 10:00 → Ναι",
             "Αύριο (25/11) → κενή ημέρα",
             "Σήμερα (24/11) → δύο αναπληρώσεις",
             "Ανανέωση → παραμένουν στις 10:00 και 11:30",
             provider+" → Επιστροφή ΦΘ → 1 → 10:45 → Ναι. Παραμένει η αναπλήρωση στις 10:00",
             provider+" → Επιστροφή ΦΘ → 2 → Ναι. Επανέρχεται και η συνεδρία 08:30")
    start = "Αύριο (25/11)" if done == 4 else "Σήμερα (24/11)"
    return "\n".join(("MASTER → Ημερήσιο πρόγραμμα → "+start, *steps[done:], "MASTER → Save & Exit"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r05b", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        previous.run(ROOT / "Excel" / "previews", args.from_r05b, args.resume, spec=sys.modules[__name__])
        return 0
    except Exception:
        traceback.print_exc()
        print("R05C=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
