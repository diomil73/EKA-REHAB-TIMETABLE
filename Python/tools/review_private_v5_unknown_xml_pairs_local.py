"""Interactive, private-only review of the FOUR already generated XML pairs.

Prints XML names ONLY to the local PC console. DO NOT paste the interactive
transcript here or upload private files. It does not read or modify the XLSM.
Records human preliminary decisions in an exclusive-create CSV under
DIOMIL_PRIVATE. All findings remain NOT_CLEARED pending independent proof.
"""
from __future__ import annotations

import argparse
import csv
from pathlib import Path
import sys

from tools.prepare_private_v5_unknown_xml_pairs_report import (
    REPORT_BASENAME, PRIVATE_ROOT_NAME, SafetyStop,
)

INPUT_COLUMNS = (
    "xml_element_name_private", "xml_attribute_name_private", "detector",
    "matching_field_count", "review_status",
)
OUTPUT_NAME = "DIOMIL_V5_XML_PAIR_REVIEW_DECISIONS_PRIVATE.csv"
DECISIONS = {
    "1": "POSSIBLE_STANDARD_TECHNICAL_NEEDS_EVIDENCE",
    "2": "UNKNOWN_REQUIRES_REVIEW",
    "3": "POSSIBLE_PERSONAL_CONTENT_ESCALATE",
}


def load_report(private_root: Path) -> list[dict[str, str]]:
    if (private_root.is_symlink() or private_root.resolve().name != PRIVATE_ROOT_NAME
            or not private_root.is_dir()):
        raise SafetyStop("invalid_private_root")
    report = private_root / REPORT_BASENAME
    if report.is_symlink() or not report.is_file() or report.stat().st_size > 64_000:
        raise SafetyStop("invalid_private_report")
    with report.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        if tuple(reader.fieldnames or ()) != INPUT_COLUMNS:
            raise SafetyStop("unexpected_report_schema")
        rows = list(reader)
    if len(rows) != 4:
        raise SafetyStop("unexpected_group_count")
    total = 0
    for row in rows:
        try:
            count = int(row["matching_field_count"])
        except (ValueError, TypeError):
            raise SafetyStop("invalid_group_count") from None
        if not 1 <= count <= 21 or row["review_status"] != "NOT_CLEARED":
            raise SafetyStop("invalid_group_fields")
        if row["detector"] not in ("email", "phone_like", "identifier_like"):
            raise SafetyStop("invalid_detector")
        for field in ("xml_element_name_private", "xml_attribute_name_private"):
            value = row[field]
            if not value or len(value) > 80 or not value.isascii() or not all(
                c.isalnum() or c in "_-." for c in value
            ):
                raise SafetyStop("invalid_xml_name")
        total += count
    if total != 21:
        raise SafetyStop("unexpected_finding_count")
    return rows


def review(rows: list[dict[str, str]], input_fn=input, print_fn=print) -> list[dict[str, str]]:
    print_fn("LOCAL PRIVATE XML REVIEW. Do not copy this screen into chat or GitHub.")
    print_fn("1 = possibly technical; requires standards evidence")
    print_fn("2 = unknown; keep for specialist review")
    print_fn("3 = possible personal content; escalate privately")
    result = []
    for index, row in enumerate(rows, start=1):
        print_fn("LOCAL GROUP " + str(index))
        print_fn("XML element: " + row["xml_element_name_private"])
        print_fn("XML attribute: " + row["xml_attribute_name_private"])
        print_fn("Detector: " + row["detector"])
        print_fn("Matched fields: " + row["matching_field_count"])
        answer = input_fn("Select 1/2/3 (default 2): ").strip() or "2"
        if answer not in DECISIONS:
            raise SafetyStop("invalid_review_choice")
        result.append({**row, "local_reviewer_classification": DECISIONS[answer],
                       "clearance": "NOT_CLEARED"})
    return result


def save_decisions(private_root: Path, rows: list[dict[str, str]]) -> None:
    target = private_root / OUTPUT_NAME
    if target.is_symlink() or target.exists() or target.resolve().parent != private_root.resolve():
        raise SafetyStop("decisions_report_already_exists_or_unsafe")
    columns = (*INPUT_COLUMNS, "local_reviewer_classification", "clearance")
    # Exclusive-create; never overwrite an existing human review.
    with target.open("x", encoding="utf-8", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--private-root", type=Path, required=True)
    args = p.parse_args(argv)
    try:
        # Fail before prompting if review has already been saved.
        target = args.private_root / OUTPUT_NAME
        if target.exists() or target.is_symlink():
            raise SafetyStop("decisions_report_already_exists_or_unsafe")
        rows = load_report(args.private_root)
        result = review(rows)
        save_decisions(args.private_root, result)
        print("PRIVATE_XML_REVIEW_DECISIONS=SAVED")
        print("REVIEWED_GROUPS=4")
        print("MATCHED_FIELDS=21")
        for status in DECISIONS.values():
            print("REVIEW_" + status + "=" + str(sum(
                row["local_reviewer_classification"] == status for row in result
            )))
        print("DECISIONS_FILE_LOCAL_ONLY=YES")
        print("PRIVATE_CONSOLE_TRANSCRIPT_MUST_NOT_BE_SHARED=YES")
        print("WORKBOOK_OPENED=NO")
        print("WORKBOOK_SAVED=NO")
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 0
    except (SafetyStop, OSError, UnicodeError, csv.Error, KeyboardInterrupt) as exc:
        # No private values or file paths in error output.
        reason = str(exc) if isinstance(exc, SafetyStop) else type(exc).__name__
        print("PRIVATE_XML_REVIEW_DECISIONS=SAFETY_STOP")
        print("REASON_CODE=" + reason)
        print("PRIVACY_ACCEPTANCE=NO")
        print("OPERATIONAL_ACCEPTANCE=NO")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
