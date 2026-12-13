from __future__ import annotations

import importlib.util
from pathlib import Path

SCRIPT = (
    Path(__file__).resolve().parents[1]
    / "Python"
    / "tools"
    / "audit_private_v5_uid_parent_contexts_readonly.py"
)
SPEC = importlib.util.spec_from_file_location("uid_parent_audit", SCRIPT)
assert SPEC and SPEC.loader
MODULE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(MODULE)

XR = "{http://schemas.microsoft.com/office/spreadsheetml/2014/revision}"
X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
GUID = "{01234567-89AB-CDEF-0123-456789ABCDEF}"


def fixture():
    groups = {
        ("datavalidation", "uid", "phone_like"): 7,
        ("row", "uid", "phone_like"): 10,
        ("ext", "uid", "phone_like"): 3,
        ("extlst", "uid", "identifier_like"): 1,
    }
    occurrences = (
        [(X14 + "dataValidation", XR + "uid", "phone_like", GUID)] * 7
        + [(MAIN + "row", XR + "uid", "phone_like", GUID)] * 10
        + [(MAIN + "ext", XR + "uid", "phone_like", GUID)] * 3
        + [(MAIN + "extLst", XR + "uid", "identifier_like", GUID)]
    )
    return groups, list(occurrences)


def test_reconciles_only_the_four_reviewed_detector_groups():
    groups, occurrences = fixture()
    result = MODULE.summarize_flagged_occurrences(occurrences, groups)
    assert result["total"] == 21
    assert result["data_validation"] == 7
    assert result["other_context"] == 14
    assert result["invalid_guid"] == 0
    assert result["duplicate_values"] == 20
    assert result["namespace_counts"]["MSXLSX_04"] == 7
    assert result["namespace_counts"]["SPREADSHEETML_MAIN"] == 14
    assert result["role_counts"]["DATA_VALIDATION"] == 7
    assert result["role_counts"]["SPREADSHEETML_ELEMENT"] == 10
    assert result["role_counts"]["EXTENSION_CONTAINER"] == 4


def test_rejects_fields_outside_the_four_reviewed_groups():
    groups, occurrences = fixture()
    occurrences.append((MAIN + "row", XR + "uid", "email", GUID))
    try:
        MODULE.summarize_flagged_occurrences(occurrences, groups)
    except MODULE.SafetyStop as exc:
        assert str(exc) == "unexpected_flagged_group"
    else:
        raise AssertionError("unreviewed finding was incorrectly included")


def test_rejects_non_revision_attribute_and_invalid_guid():
    groups, occurrences = fixture()
    bad_namespace = list(occurrences)
    bad_namespace[0] = (X14 + "dataValidation", "{urn:other}uid", "phone_like", GUID)
    try:
        MODULE.summarize_flagged_occurrences(bad_namespace, groups)
    except MODULE.SafetyStop as exc:
        assert str(exc) == "flagged_field_not_revision_uid"
    else:
        raise AssertionError("non-revision attribute was accepted")

    bad_guid = list(occurrences)
    bad_guid[0] = (X14 + "dataValidation", XR + "uid", "phone_like", "not-a-guid")
    try:
        MODULE.summarize_flagged_occurrences(bad_guid, groups)
    except MODULE.SafetyStop as exc:
        assert str(exc) == "invalid_guid_lexical_value"
    else:
        raise AssertionError("invalid GUID was accepted")


def test_local_audit_is_hash_pinned_read_only_and_reconciles_private_review():
    source = SCRIPT.read_text(encoding="utf-8")
    assert MODULE.EXPECTED_SHA256 in source
    assert "load_report(private_root)" in source
    assert "UNKNOWN_REQUIRES_REVIEW" in source
    assert "private_group_observation_mismatch" in source
    assert 'zipfile.ZipFile(workbook, "r")' in source
    assert "XML_NAMES_PRINTED=NO" in source
    assert "NAMESPACE_URIS_PRINTED=NO" in source
    assert "MATCHED_VALUES_PRINTED=NO" in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert "subprocess" not in source


def test_wrong_private_root_fails_closed(capsys, tmp_path):
    assert MODULE.main(["--private-root", str(tmp_path)]) == 2
    output = capsys.readouterr().out
    assert "V5_UID_PARENT_CONTEXT_AUDIT=SAFETY_STOP" in output
    assert "PRIVACY_ACCEPTANCE=NO" in output
