"""Read the EXISTING private four-group XML CSV, without opening the workbook.

The Microsoft 2014 revision UID is a documented ST_Guid. Only an attribute on
an element named dataValidation is a candidate for the *specific*
CT_DataValidation relationship. Other parent contexts remain unknown.

No files are created or changed. Default console output is aggregate only.
--show-private-names prints local XML name labels to the PRIVATE PC console:
NEVER paste that screen/transcript into chat or push it to GitHub.
No privacy or operational clearance is granted by this diagnostic.
"""
from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / 'Python') not in sys.path:
    sys.path.insert(0, str(ROOT / 'Python'))

from tools.review_private_v5_unknown_xml_pairs_local import load_report, SafetyStop

EXPECTED_TOTAL = 21
EXPECTED_DATA_VALIDATION = 7
EXPECTED_OTHER = 14


def classify_existing_report(rows: list[dict[str, str]]) -> Counter[str]:
    result: Counter[str] = Counter()
    for row in rows:
        try:
            count = int(row["matching_field_count"])
        except (ValueError, KeyError, TypeError) as exc:
            raise SafetyStop("invalid_private_group_count") from exc
        if row.get("review_status") != "NOT_CLEARED":
            raise SafetyStop("unexpected_clearance_status")
        if row.get("xml_attribute_name_private") != "uid":
            result["uid_name_unmatched"] += count
        elif row.get("xml_element_name_private") == "dataValidation":
            # Parent namespace is NOT recorded in existing CSV: context is a
            # name-only candidate, NOT a proven Microsoft CT_DataValidation.
            result["datavalidation_name_candidate"] += count
        else:
            result["other_parent_context"] += count
        result["total"] += count
    if result["total"] != EXPECTED_TOTAL:
        raise SafetyStop("expected_21_matches")
    return result


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--private-root", type=Path, required=True)
    p.add_argument("--show-private-names", action="store_true")
    args = p.parse_args(argv)
    try:
        rows = load_report(args.private_root)
        result = classify_existing_report(rows)
        if args.show_private_names:
            print("PRIVATE_LOCAL_CONSOLE_ONLY=YES")
            print("NEVER_PASTE_PRIVATE_NAME_DETAILS=YES")
            for index, row in enumerate(rows, 1):
                print("LOCAL_GROUP=" + str(index))
                print("LOCAL_ELEMENT_NAME=" + row["xml_element_name_private"])
                print("LOCAL_ATTRIBUTE_NAME=" + row["xml_attribute_name_private"])
                print("LOCAL_DETECTOR=" + row["detector"])
                print("LOCAL_COUNT=" + row["matching_field_count"])
        print("V5_UID_PARENT_CONTEXT_REVIEW=COMPLETE")
        print("PRIVATE_GROUPS=" + str(len(rows)))
        print("MATCHED_FIELDS=" + str(result["total"]))
        print("UID_NAME_UNMATCHED=" + str(result["uid_name_unmatched"]))
        print("DATAVALIDATION_PARENT_NAME_CANDIDATES=" + str(result["datavalidation_name_candidate"]))
        print("OTHER_PARENT_CONTEXTS=" + str(result["other_parent_context"]))
        consistent = (result["uid_name_unmatched"] == 0
                      and result["datavalidation_name_candidate"] == EXPECTED_DATA_VALIDATION
                      and result["other_parent_context"] == EXPECTED_OTHER)
        print("PRIOR_AGGREGATE_RECONCILED=" + ("YES" if consistent else "NO"))
        print("PARENT_NAMESPACES_VERIFIED_BY_THIS_TOOL=NO")
        print("WORKBOOK_OPENED=NO")
        print("FILES_WRITTEN=NO")
        print("ALL_FINDINGS_REMAIN_NOT_CLEARED=YES")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0 if consistent else 2
    except (SafetyStop, OSError, UnicodeError) as exc:
        print("V5_UID_PARENT_CONTEXT_REVIEW=SAFETY_STOP")
        print("REASON_CODE=" + (str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__))
        print("FILES_WRITTEN=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
