"""Small synthetic contract check; never accesses private files or workbooks."""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Python"))
from tools.review_private_v5_uid_parent_contexts_local import classify_existing_report, main


def test_uid_context_aggregate_and_fail_closed(capsys, tmp_path):
    def row(parent, count, detector="phone_like", name="uid"):
        return dict(xml_element_name_private=parent,
                    xml_attribute_name_private=name, detector=detector,
                    matching_field_count=str(count), review_status="NOT_CLEARED")
    rows = [row("dataValidation", 7), row("otherA", 10),
            row("otherB", 3), row("otherC", 1, "identifier_like")]
    stats = classify_existing_report(rows)
    assert stats["total"] == 21
    assert stats["datavalidation_name_candidate"] == 7
    assert stats["other_parent_context"] == 14
    assert stats["uid_name_unmatched"] == 0
    rows[0]["xml_attribute_name_private"] = "value"
    assert classify_existing_report(rows)["uid_name_unmatched"] == 7
    # Invalid/missing private root must not reveal names or succeed.
    assert main(["--private-root", str(tmp_path)]) == 2
    output = capsys.readouterr().out
    assert "V5_UID_PARENT_CONTEXT_REVIEW=SAFETY_STOP" in output
    assert "PRIVACY_ACCEPTANCE=NO" in output
