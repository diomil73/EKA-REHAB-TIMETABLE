"""Detached in-memory patch candidate cannot accidentally own durable commit."""
from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from rehab_excel.daily_input_journal_vba import JOURNAL_MODULE_CODE
from rehab_excel.daily_input_owned_patch_stage_vba import (
    OWNED_PATCH_STAGE_PROCEDURE, OWNED_PATCH_STAGE_VBA,
)


def test_parent_owned_candidate_is_detached_not_public_deployed_vba():
    assert OWNED_PATCH_STAGE_PROCEDURE == "StageDailyInputPayloadOwned"
    assert OWNED_PATCH_STAGE_PROCEDURE not in DAILY_INPUT_MODULE_CODE
    assert "DailyInputJournalApplyEnabled = False" in JOURNAL_MODULE_CODE
    assert OWNED_PATCH_STAGE_VBA.startswith(
        "Private Function StageDailyInputPayloadOwned("
    )
    assert "End Function" in OWNED_PATCH_STAGE_VBA


def test_candidate_reuses_existing_preflight_and_patch_verification_primitives():
    source = OWNED_PATCH_STAGE_VBA
    for name in (
        "ReadUtf8Text", "ValidatePatchTarget", "ApplyPatch",
        "VerifyPatch",
    ):
        assert name in source and name in DAILY_INPUT_MODULE_CODE
    assert source.index("ValidatePatchTarget parts") < source.index(
        "ApplyPatch parts"
    )
    assert source.index("ApplyPatch parts") < source.index("VerifyPatch(parts)")


def test_in_memory_stage_has_no_durable_or_compensating_owner():
    source = OWNED_PATCH_STAGE_VBA
    forbidden = (
        "ThisWorkbook.Save", "SaveCopyAs", "SaveAs", "Kill ",
        "RestorePatchesFromRollback", "RestoreDailyChangeLedgerFromRollback",
        "RestoreReplacementTransaction", "ROLLED_BACK = True",
        "rollbackPath =", "Application.Run ",
    )
    assert all(token not in source for token in forbidden)
    assert "If Not DailyInputJournalApplyEnabled() Then Exit Function" in source
    assert "If ThisWorkbook.ReadOnly Then Exit Function" in source


def test_failure_returns_false_and_restores_excel_ui_state():
    source = OWNED_PATCH_STAGE_VBA
    assert "On Error GoTo StageError" in source
    assert "StageError:" in source
    assert "StageDailyInputPayloadOwned = False" in source
    assert "Resume StageExit" in source
    assert "StageExit:" in source
    assert "Application.ScreenUpdating = previousScreenUpdating" in source
    assert "Application.EnableEvents = previousEvents" in source
    assert source.index("StageDailyInputPayloadOwned = True") < source.index(
        "StageError:"
    )
