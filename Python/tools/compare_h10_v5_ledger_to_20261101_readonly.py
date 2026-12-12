"""Find the exact *locations* of V5 ledger deviations without exposing VBA text.

No workbook writes, macros, module installation, or output of clinical content.
Uses native Excel read-only source readback and the verified 2026-11-01 Git blob.
"""
from __future__ import annotations

import argparse
from difflib import SequenceMatcher
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
PYTHON_ROOT = REPO_ROOT / "Python"
if str(PYTHON_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_ROOT))

from tools.trace_h10_v5_ledger_historical_source_readonly import (
    SafetyStop, _private_candidate, _read_v5_source, _git_source,
    canonical_source, digest,
)

HISTORICAL_COMMIT = "96ecd6ccb938aabb1630e14d166569317b5167cd"
ACTUAL_SHA = "9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826"
HISTORICAL_SHA = "b80c31c16eeb672f8d5d56e0aff68526377caa9fa1e78c95a47eadcbbacc5c57"


def report_difference(expected: str, actual: str) -> list[dict[str, object]]:
    """Compare by logical line and reveal only ranges and change classifications."""
    before = canonical_source(expected).splitlines()
    after = canonical_source(actual).splitlines()
    entries = []
    matcher = SequenceMatcher(None, before, after, autojunk=False)
    for tag, i, j, k, n in matcher.get_opcodes():
        if tag == "equal":
            continue
        old = before[i:j]
        new = after[k:n]
        no_white_space_diff = (
            "".join("".join(old).split()) == "".join("".join(new).split())
        )
        entries.append({
            "kind": tag.upper(),
            "old_lines": f"{i+1}-{j}" if i < j else "NONE",
            "v5_lines": f"{k+1}-{n}" if k < n else "NONE",
            "old_count": len(old),
            "v5_count": len(new),
            "whitespace_only": no_white_space_diff,
            "old_sha256": digest("\n".join(old)),
            "v5_sha256": digest("\n".join(new)),
        })
    return entries


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args()
    try:
        if sys.platform != "win32":
            raise SafetyStop("native_windows_excel_required")
        candidate = _private_candidate(args.workbook, args.private_root)
        previous = _git_source(HISTORICAL_COMMIT)
        if digest(previous) != HISTORICAL_SHA:
            raise SafetyStop("historical_commit_hash_changed")
        actual, _ = _read_v5_source(candidate)
        if digest(actual) != ACTUAL_SHA:
            raise SafetyStop("v5_module_hash_changed")
        differences = report_difference(previous, actual)
        print("V5_LEDGER_SCOPED_DIFF=COMPLETE")
        print(f"HISTORICAL_COMMIT={HISTORICAL_COMMIT}")
        print(f"DIFFERENCE_BLOCKS={len(differences)}")
        print("WHITESPACE_ONLY_ALL=" + ("YES" if all(d["whitespace_only"] for d in differences) else "NO"))
        for index, row in enumerate(differences, 1):
            print(
                f"DIFF_{index}: TYPE={row['kind']} "
                f"OLD_LINES={row['old_lines']} V5_LINES={row['v5_lines']} "
                f"OLD_COUNT={row['old_count']} V5_COUNT={row['v5_count']} "
                f"WHITESPACE_ONLY={'YES' if row['whitespace_only'] else 'NO'} "
                f"OLD_SHA256={row['old_sha256']} V5_SHA256={row['v5_sha256']}"
            )
        print("VBA_SOURCE_PRINTED=NO")
        print("WORKBOOK_SAVED=NO")
        print("MACROS_EXECUTED=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except SafetyStop as exc:
        print("V5_LEDGER_SCOPED_DIFF=SAFETY_STOP")
        print(f"REASON_CODE={exc.args[0]}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
