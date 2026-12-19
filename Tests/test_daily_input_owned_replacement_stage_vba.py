"""Detached parent-owned replacement candidate must never commit autonomously."""
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from rehab_excel.daily_input_journal_vba import JOURNAL_MODULE_CODE
from rehab_excel.daily_input_owned_replacement_stage_vba import (
    OWNED_REPLACEMENT_STAGE_PROCEDURE, OWNED_REPLACEMENT_STAGE_VBA,
)


def test_replacement_owned_stage_is_private_and_not_installed():
    assert OWNED_REPLACEMENT_STAGE_PROCEDURE == "StageReplacementPayloadOwned"
    assert OWNED_REPLACEMENT_STAGE_PROCEDURE not in GLOBAL_REPLACEMENT_MODULE_CODE
    assert OWNED_REPLACEMENT_STAGE_VBA.startswith(
        "Private Function StageReplacementPayloadOwned("
    )
    assert "DailyInputJournalApplyEnabled = False" in JOURNAL_MODULE_CODE


def test_replacement_stage_reuses_production_fact_and_suspension_helpers():
    source = OWNED_REPLACEMENT_STAGE_VBA
    for name in (
        "ReadUtf8Text", "PersistReplacementFacts", "PersistSuspensions",
        "WritePatchPayload",
    ):
        assert name in source and name in GLOBAL_REPLACEMENT_MODULE_CODE
    assert source.index("Case \"REPLACEMENT\"") < source.index(
        "PersistReplacementFacts("
    )
    assert source.index("Case \"SUSPENSION\"") < source.index(
        "PersistSuspensions("
    )
    assert source.index("Case \"PATCH\"") < source.index(
        "WritePatchPayload("
    )


def test_replacement_stage_never_owns_save_backup_restore_or_terminal_success():
    source = OWNED_REPLACEMENT_STAGE_VBA
    forbidden = (
        "ThisWorkbook.Save", "SaveCopyAs", "SaveAs", "ThisWorkbook.Close",
        "RestoreReplacementTransaction", "RollbackAttempt:",
        "RecoveryAttempt:", "Kill ", "ApplyValidatedDailyInputPayload(",
        "ROLLED_BACK = True", "MsgBox",
    )
    assert all(value not in source for value in forbidden)
    assert "If Not DailyInputJournalApplyEnabled() Then Exit Function" in source
    assert "If ThisWorkbook.ReadOnly Then Exit Function" in source
    assert "ByRef patchPath As String" in source


def test_replacement_stage_rejects_bad_payload_before_fact_writes():
    source = OWNED_REPLACEMENT_STAGE_VBA
    assert 'If UBound(parts) <> 10 Then' in source
    assert 'If UBound(parts) <> 6 Then' in source
    assert 'If UBound(parts) <> 12 Then' in source
    assert "Case Else" in source
    assert source.index("PreflightNext:") < source.index(
        "PersistReplacementFacts("
    )
    assert source.index("patchLines.Count = 0") < source.index(
        "PersistReplacementFacts("
    )


def test_partial_replacement_stage_returns_failure_to_parent_with_ui_restored():
    source = OWNED_REPLACEMENT_STAGE_VBA
    assert "On Error GoTo StageError" in source
    assert "StageReplacementPayloadOwned = False" in source
    assert "Resume StageExit" in source
    assert "Application.ScreenUpdating = previousScreenUpdating" in source
    assert "Application.EnableEvents = previousEvents" in source
    assert source.index("StageReplacementPayloadOwned = True") < source.index(
        "StageError:"
    )


def test_owned_preflight_rejects_duplicate_or_cross_kind_target_before_any_write():
    source = OWNED_REPLACEMENT_STAGE_VBA
    preflight = source[:source.index("Application.EnableEvents = False")]
    assert "seenReplacementIds.Exists(recordId) Or seenTargets.Exists(targetId)" in preflight
    assert "seenSuspensionIds.Exists(recordId) Or seenTargets.Exists(targetId)" in preflight
    assert preflight.count("seenTargets.Add targetId, True") == 2
    assert preflight.count("If Len(recordId) = 0 Or Len(targetId) = 0 Then") == 2
    assert 'UCase$(Trim$(PayloadValue(parts(10)))) <> "ACTIVE"' in preflight
    assert "PersistReplacementFacts(" not in preflight
    assert "PersistSuspensions(" not in preflight


def test_owned_stage_clears_stale_patch_path_before_locked_exit():
    source = OWNED_REPLACEMENT_STAGE_VBA
    assert source.index('patchPath = ""') < source.index(
        "If Not DailyInputJournalApplyEnabled() Then Exit Function"
    )
