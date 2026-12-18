"""Locked-owner contract over actual production-embedded VBA code."""
from dataclasses import replace

import pytest

from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from rehab_excel.daily_input_journal_vba import JOURNAL_MODULE_CODE
from rehab_excel.daily_input_single_owner_contract import (
    SingleOwnerContractError,
    inspect_single_owner_sources,
    inspect_operation_call_edges,
    require_single_owner_sources,
)


def test_current_legacy_inner_writers_are_not_safely_single_owned():
    writers = inspect_single_owner_sources(
        DAILY_INPUT_MODULE_CODE, GLOBAL_REPLACEMENT_MODULE_CODE,
    )
    assert [(writer.module, writer.procedure) for writer in writers] == [
        ("modDailyInputAction", "ApplyValidatedDailyInputPayload"),
        ("modGlobalReplacementAction", "PersistReplacementPayload"),
        ("modGlobalReplacementAction", "ResolveDailyReplacementsInPlace"),
    ]
    assert all(writer.durable_save_lines for writer in writers)
    assert all(writer.backup_lines for writer in writers[:2])
    assert all(writer.recovery_lines for writer in writers[:2])
    with pytest.raises(SingleOwnerContractError, match="Nested durable"):
        require_single_owner_sources(
            DAILY_INPUT_MODULE_CODE, GLOBAL_REPLACEMENT_MODULE_CODE,
        )
    assert "DailyInputJournalApplyEnabled = False" in JOURNAL_MODULE_CODE


def test_single_owner_gate_accepts_proven_removed_inner_write_ownership():
    # Source-only hypothetical future state, NOT deployed to production VBA.
    action = """
Public Sub ApplyDailyInputPreview()
    If Not ApplyValidatedDailyInputPayload(payloadPath) Then Exit Sub
    If Not ResolveDailyReplacementsInPlace() Then Exit Sub
End Sub
Public Function ApplyValidatedDailyInputPayload(ByVal payloadPath As String) As Boolean
    ApplyValidatedDailyInputPayload = True
End Function
"""
    replacement = """
Private Function PersistReplacementPayload(ByVal payloadPath As String) As Boolean
    If Not ApplyValidatedDailyInputPayload(payloadPath) Then Exit Function
    PersistReplacementPayload = True
End Function
Public Function ResolveDailyReplacementsInPlace() As Boolean
    If Not PersistReplacementPayload(payloadPath, True) Then Exit Function
    ResolveDailyReplacementsInPlace = True
End Function
"""
    writers = require_single_owner_sources(action, replacement)
    assert len(writers) == 3
    assert all(not writer.has_competing_owner for writer in writers)


@pytest.mark.parametrize("snippet", [
    "ThisWorkbook.Save",
    "ActiveWorkbook.Save",
    "book.Save",
    "ThisWorkbook.SaveCopyAs rollbackPath",
    "RestoreReplacementTransaction rollbackPath",
    "Resume RecoveryAttempt",
    "GoTo PersistRollback",
])
def test_any_introduced_nested_ownership_fails_closed(snippet):
    action = """
Public Function ApplyValidatedDailyInputPayload() As Boolean
End Function
"""
    replacement = f"""
Private Function PersistReplacementPayload() As Boolean
    {snippet}
End Function
Public Function ResolveDailyReplacementsInPlace() As Boolean
End Function
"""
    with pytest.raises(SingleOwnerContractError):
        require_single_owner_sources(action, replacement)


def test_missing_or_duplicate_writer_fails_closed():
    action = "Public Function ApplyValidatedDailyInputPayload()\nEnd Function"
    replacement = "Private Function PersistReplacementPayload()\nEnd Function\nPublic Function ResolveDailyReplacementsInPlace()\nEnd Function"
    with pytest.raises(SingleOwnerContractError):
        inspect_single_owner_sources(action, "")
    with pytest.raises(SingleOwnerContractError):
        inspect_single_owner_sources(action + "\n" + action, replacement)


def test_comments_cannot_fake_a_clean_or_unsafe_writer():
    action = """
Public Function ApplyValidatedDailyInputPayload() As Boolean
    ' ThisWorkbook.Save
End Function
"""
    replacement = """
Private Function PersistReplacementPayload() As Boolean
    ' RestoreReplacementTransaction
End Function
Public Function ResolveDailyReplacementsInPlace() As Boolean
End Function
"""
    assert not any(
        item.has_competing_owner
        for item in inspect_single_owner_sources(action, replacement)
    )


def test_replacement_entrypoint_is_also_competing_save_owner():
    action = "Public Function ApplyValidatedDailyInputPayload()\nEnd Function"
    replacement = (
        "Private Function PersistReplacementPayload()\nEnd Function\n"
        "Public Function ResolveDailyReplacementsInPlace()\n"
        "    ThisWorkbook.Save\nEnd Function"
    )
    with pytest.raises(SingleOwnerContractError):
        require_single_owner_sources(action, replacement)


def test_production_outer_to_inner_and_reentrant_writer_edges_are_present():
    edges = inspect_operation_call_edges(
        DAILY_INPUT_MODULE_CODE, GLOBAL_REPLACEMENT_MODULE_CODE,
    )
    assert [(edge.caller_procedure, edge.callee_procedure) for edge in edges] == [
        ("ApplyDailyInputPreview", "ApplyValidatedDailyInputPayload"),
        ("ApplyDailyInputPreview", "ResolveDailyReplacementsInPlace"),
        ("ResolveDailyReplacementsInPlace", "PersistReplacementPayload"),
        ("PersistReplacementPayload", "ApplyValidatedDailyInputPayload"),
    ]
    assert all(len(edge.call_lines) >= 1 for edge in edges)


def test_comment_or_literal_cannot_forge_reentrant_operation_edge():
    action = """
Public Sub ApplyDailyInputPreview()
    ' ApplyValidatedDailyInputPayload(payloadPath)
    MsgBox "ResolveDailyReplacementsInPlace()"
End Sub
Public Function ApplyValidatedDailyInputPayload() As Boolean
End Function
"""
    replacement = """
Public Function ResolveDailyReplacementsInPlace() As Boolean
    ' PersistReplacementPayload(payloadPath)
End Function
Private Function PersistReplacementPayload() As Boolean
    MsgBox "ApplyValidatedDailyInputPayload(patchPath)"
End Function
"""
    with pytest.raises(SingleOwnerContractError, match="edge missing"):
        inspect_operation_call_edges(action, replacement)


def test_production_edge_disappearance_is_detected():
    changed = GLOBAL_REPLACEMENT_MODULE_CODE.replace(
        "If Not ApplyValidatedDailyInputPayload(patchPath)",
        "If Not RenamedNestedWriter(patchPath)",
    )
    assert changed != GLOBAL_REPLACEMENT_MODULE_CODE
    with pytest.raises(SingleOwnerContractError, match="edge missing"):
        inspect_operation_call_edges(DAILY_INPUT_MODULE_CODE, changed)


def test_vba_string_literal_with_apostrophe_cannot_hide_active_save():
    action = """
Public Function ApplyValidatedDailyInputPayload() As Boolean
    MsgBox "Today's log": ThisWorkbook.Save
End Function
"""
    replacement = """
Private Function PersistReplacementPayload() As Boolean
End Function
Public Function ResolveDailyReplacementsInPlace() As Boolean
End Function
"""
    owners = inspect_single_owner_sources(action, replacement)
    assert owners[0].durable_save_lines


def test_vba_string_literal_containing_save_does_not_count_as_mutation():
    action = """
Public Function ApplyValidatedDailyInputPayload() As Boolean
    MsgBox "ThisWorkbook.Save"
End Function
"""
    replacement = """
Private Function PersistReplacementPayload() As Boolean
    MsgBox "SaveCopyAs ' for diagnostics"
End Function
Public Function ResolveDailyReplacementsInPlace() As Boolean
End Function
"""
    owners = inspect_single_owner_sources(action, replacement)
    assert all(not owner.has_competing_owner for owner in owners)
