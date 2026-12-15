from __future__ import annotations

import inspect
from pathlib import Path

import pytest

from tools import build_h10_v5_ledger_private_candidate as builder
from tools.diagnose_h10_v5_daily_input_ledger_patch_readonly import _installer_marker_literals


def _patched_source() -> str:
    markers = _installer_marker_literals()
    return "\n".join(
        markers[key] for key in (
            "new_preflight", "new_apply", "rollback_replacement",
            "error_replacement", "normalized_refresh_replacement",
        )
    )


def test_candidate_builder_accepts_five_distinct_existing_patch_anchors():
    builder._validate_prepatched_daily_input(_patched_source())
    builder._validate_prepatched_daily_input(_patched_source().replace("\n", "\r\n"))


def test_candidate_builder_refuses_missing_duplicated_or_legacy_patch_anchors():
    source = _patched_source()
    with pytest.raises(RuntimeError, match="exclusively PATCHED"):
        builder._validate_prepatched_daily_input("Option Explicit")
    markers = _installer_marker_literals()
    with pytest.raises(RuntimeError, match="exclusively PATCHED"):
        builder._validate_prepatched_daily_input(source + "\n" + markers["old_apply"])
    with pytest.raises(RuntimeError, match="duplicated"):
        builder._validate_prepatched_daily_input(source + "\n" + markers["new_apply"])
    with pytest.raises(RuntimeError, match="refresh marker"):
        builder._validate_prepatched_daily_input(
            source + "\n" + markers["base_refresh_replacement"]
        )


def test_candidate_builder_only_accepts_new_sibling_in_private_folder(tmp_path):
    folder = tmp_path / "DIOMIL_PRIVATE"
    folder.mkdir()
    original = folder / builder.V5_BASENAME
    original.write_bytes(b"synthetic-only")
    output = folder / "DIOMIL_H10_LEDGER_NEW_CANDIDATE_TEST.xlsm"
    assert builder._check_private_paths(original, output) == (original, output)
    output.write_bytes(b"existing-output")
    with pytest.raises(RuntimeError):
        builder._check_private_paths(original, output)
    with pytest.raises(RuntimeError):
        builder._check_private_paths(original, original)
    with pytest.raises(RuntimeError):
        builder._check_private_paths(original, tmp_path / "escape.xlsm")
    with pytest.raises(RuntimeError):
        builder._check_private_paths(original, folder / "candidate.xlsx")
    link = folder / "link.xlsm"
    try:
        link.symlink_to(original)
    except (OSError, NotImplementedError):
        return
    with pytest.raises(RuntimeError):
        builder._check_private_paths(link, folder / "other.xlsm")


def test_candidate_builder_fails_closed_before_excel_for_invalid_source(tmp_path, capsys):
    source = tmp_path / builder.V5_BASENAME
    output = tmp_path / "candidate.xlsm"
    assert builder.build_candidate(source, output, "bad") == 2
    assert not output.exists()
    assert "SAFETY STOP" in capsys.readouterr().out


def test_candidate_builder_never_opens_real_file_for_write_or_runs_macros():
    source = inspect.getsource(builder.build_candidate)
    assert 'original = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)' in source
    assert 'candidate = excel.Workbooks.Open(str(output), UpdateLinks=0, ReadOnly=False)' in source
    assert 'reopened = excel.Workbooks.Open(str(output), UpdateLinks=0, ReadOnly=True)' in source
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open(")
    assert 'with output.open("xb") as destination:' in source
    assert "shutil.copyfileobj(origin, destination)" in source
    assert source.count("assert_clean_native_demo_shell(") == 2
    assert source.index("assert_clean_native_demo_shell(output)") < source.index("reopened = excel.Workbooks.Open(")
    assert "assert_clean_native_demo_shell(source)" in source
    assert 'target_components.Remove(target_components.Item(MODULE_NAME))' in source
    assert "replacement.CodeModule.AddFromString(expected_ledger)" in source
    assert "patch_daily_input_for_ledger(" not in source
    assert "install_daily_change_ledger(" not in source
    assert "candidate.Save()" in source
    assert "original.Save(" not in source
    assert "excel.Run(" not in source
    assert "PRODUCTION_RESTORE_APPLY=NOT_INVOKED" in source
    assert "OPERATIONAL_DEMO_ACCEPTANCE=NO" in source


def test_candidate_builder_requires_exact_old_ledger_identity_and_preserves_every_other_component():
    source = inspect.getsource(builder.build_candidate)
    assert "before[MODULE_NAME][1] != ORIGINAL_LEDGER_SHA256" in source
    assert "candidate_before != before" in source
    assert "set(after) != set(before)" in source
    assert "if name != MODULE_NAME" in source
    assert "after[MODULE_NAME][0] != 1" in source
    assert "_persisted_ledger_matches(" in source
    assert "SOURCE_SHA256_UNCHANGED=YES" in source
    assert "PRESERVE_CREATED_OUTPUT=" in source



def test_native_vba_readback_accepts_identifier_recasing_only():
    expected = 'Option Explicit\nDim myVariable As String\nmyVariable = "ClinicalCase"'
    recased = 'Option Explicit\nDim MyVariable As String\nMYVARIABLE = "ClinicalCase"'
    assert builder._persisted_ledger_matches(expected, expected)
    assert builder._persisted_ledger_matches(expected, recased)


@pytest.mark.parametrize("actual", [
    'Option Explicit\nDim myVariable As String\nmyVariable = "clinicalcase"',
    'Option Explicit\nDim myVariable As Integer\nmyVariable = "ClinicalCase"',
    'Option Explicit\nDim myVariable As String\nmyVariable = "ClinicalCase"\n',
    'Option Explicit\nDim myVariable As String\nmyVariable = "ClinicalCase"\nExit Sub',
    'Option Explicit\nDim myVariable As String\nmyVariable = "ClinicalCase"\nAnotherInstruction',
])
def test_native_vba_readback_rejects_literal_type_and_structure_changes(actual):
    expected = 'Option Explicit\nDim myVariable As String\nmyVariable = "ClinicalCase"'
    assert not builder._persisted_ledger_matches(expected, actual)


def test_native_vba_readback_does_not_log_private_code():
    source = inspect.getsource(builder.build_candidate)
    assert "print(expected_ledger)" not in source
    assert "print(_component_source(" not in source
    assert "PRODUCTION_RESTORE_APPLY=NOT_INVOKED" in source
