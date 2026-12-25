"""R05D: withdraw one cover while the therapist remains absent."""
import argparse
from pathlib import Path
import sys
import traceback

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import start_fictional_day_cover_time_pilot as previous
from tools import pilot_day_cover_withdraw as engine
from tools import start_fictional_day_cover_pair_pilot as paired

require = previous.require
SCOPE, VERSION, PREVIOUS = "PT_COVER_WITHDRAW_1", "5D", "R05C"
ACCEPTED = "R05D_COVER_WITHDRAW_EXERCISE_ACCEPTED=YES"
STEPS = (*paired.STEPS[:3], "WITHDRAW|D6", "REFRESH", "COVER|B5|12:15", "CLEAR|B1|DAY")
DATES = (1,) * len(STEPS)
EXPECTED = (2,1,0,1,1,0,0)
COVERS = (0,1,2,1,1,2,0)


def source():
    code = paired.source()
    marker = '    PatientDayEdit "RESTORE"'
    branch = """    If dayBusy Then Exit Sub
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If ActiveSheet.Name <> "THERAPIST_DAILY" Then Exit Sub
    If Not Intersect(ActiveCell, ActiveSheet.Range("D2:D8")) Is Nothing Then
        RenderPilotDay "WITHDRAW|" & ActiveCell.Address(False, False)
        Exit Sub
    End If
"""
    require(code.count(marker) == 1 and code.count("pilot_day_cover_pair.py") == 1,
            "Unexpected R05C bridge")
    return code.replace(marker, branch + marker).replace("pilot_day_cover_pair.py", "pilot_day_cover_withdraw.py")


def inspect(book, menu):
    previous.inspect(book, menu, build=source)


def install(book, menu):
    previous.install(book, menu, prior=paired, build=source, inspector=inspect)


def bind(root, name):
    return previous.bind(root, name, previous=paired, expected_name=engine.PARENT,
                         grandparent=paired.engine.PARENT, scope=paired.SCOPE, version=paired.VERSION)


def verify(path, facts, menu, pid, original):
    return previous.verify(path, facts, menu, pid, original, spec=sys.modules[__name__])


def operator_guide(provider, done):
    steps = (provider+" → Απουσία ΦΘ → 08:30-11:30 → Ναι",
             "Εκκρεμής 10:45 → Αναπλήρωση ΦΘ → 11:30 → Ναι",
             "Εκκρεμής 08:30 → Αναπλήρωση ΦΘ → ελέγξτε ότι λείπουν 09:15 και 11:30 → 10:00 → Ναι",
             "DEMO COVER PT 11:30 → Αναίρεση κελιού → έλεγχος επιστροφής σε εκκρεμότητα → Ναι",
             "Ανανέωση → παραμένει η αναπλήρωση στις 10:00 και μία εκκρεμότητα στις 10:45",
             "Εκκρεμής 10:45 → Αναπλήρωση ΦΘ → 12:15 → Ναι",
             provider+" → Επιστροφή ΦΘ → 2 → έλεγχος και των δύο αλλαγών → Ναι")
    start = "Σήμερα (24/11)"
    return "\n".join(("MASTER → Ημερήσιο πρόγραμμα → "+start, *steps[done:], "MASTER → Save & Exit"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--confirm-fictional-only", required=True, action="store_true")
    parser.add_argument("--from-r05c", required=True)
    parser.add_argument("--resume")
    args = parser.parse_args()
    try:
        require(sys.platform == "win32", "Native Windows Excel required")
        previous.run(ROOT / "Excel" / "previews", args.from_r05c, args.resume, spec=sys.modules[__name__])
        return 0
    except Exception:
        traceback.print_exc()
        print("R05D=SAFETY_STOP PRESERVE_ALL_EVIDENCE=YES")
        return 2
    finally:
        print("PRODUCTION_APPLY_INVOKED=NO PRODUCTION_ACCEPTANCE=NO")


if __name__ == "__main__":
    raise SystemExit(main())
