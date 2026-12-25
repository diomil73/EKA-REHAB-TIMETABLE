"""R05D bridge requiring the accepted R05C evidence before any daily action."""
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "Python"))
from tools import pilot_day_cover_pair as previous
from tools.pilot_day_cover_pair import day, moves, require, history, choices, preview, project, replay

PARENT = "DIOMIL_FUNCTIONAL_PILOT_394bdf2a8fde.xlsm"


def check_parent(evidence, root, rows):
    previous.check_parent(evidence, root, rows)
    receipt = json.loads(evidence.read(Path(PARENT).stem+"-exercise-accepted.json", 65536))
    expected = dict(scope="PT_COVER_PAIR_1", release="5C", parent=previous.PARENT,
                    workbook=PARENT, sha256=day.r1.digest(evidence.read(PARENT)),
                    parent_sha256=day.r1.digest(evidence.read(previous.PARENT)))
    require(all(receipt.get(k) == v for k,v in expected.items())
            and receipt.get("fictional_only") is True and receipt.get("production_acceptance") is False
            and receipt.get("weekly_unchanged") is True and receipt.get("reviewed_return") is True,
            "R05C receipt changed")
    prior = history(root / PARENT)
    require(prior and rows[:len(prior)] == prior, "R05C events changed")


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[2] != "--pt-team":
        raise SystemExit(2)
    raise SystemExit(moves.main(Path(sys.argv[1]), engine=sys.modules[__name__]))
