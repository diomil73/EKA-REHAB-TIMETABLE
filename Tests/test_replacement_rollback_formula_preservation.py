"""Source contract: cross-book recovery preserves local formulas.

This test is not a native Excel rollback acceptance or recovery proof.
"""
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE


def _restore_body() -> str:
    return GLOBAL_REPLACEMENT_MODULE_CODE.split(
        "Private Sub RestoreReplacementTransaction(", 1
    )[1].split("Private Function ActiveReplacementCount(", 1)[0]


def test_patch_cell_formula_is_restored_after_cross_workbook_copy():
    body = _restore_body()
    assert "sourceCell.Copy Destination:=targetCell" in body
    assert "If sourceCell.HasFormula Then targetCell.Formula = sourceCell.Formula" in body
    assert body.index("sourceCell.Copy Destination:=targetCell") < body.index(
        "If sourceCell.HasFormula Then targetCell.Formula = sourceCell.Formula"
    )


def test_suspension_cell_formulas_are_restored_after_cross_workbook_copy():
    body = _restore_body()
    assert "sourceSuspension.Copy Destination:=targetSuspension" in body
    assert "For columnIndex = 1 To 5" in body
    assert "If sourceSuspension.Cells(1, columnIndex).HasFormula Then" in body
    assert (
        "targetSuspension.Cells(1, columnIndex).Formula = "
        "sourceSuspension.Cells(1, columnIndex).Formula"
    ) in body
    assert body.index("sourceSuspension.Copy Destination:=targetSuspension") < body.index(
        "For columnIndex = 1 To 5"
    )


def test_unverified_recovery_still_fails_closed():
    code = GLOBAL_REPLACEMENT_MODULE_CODE
    assert "RecoveryUnverified:" in code
    assert "If PersistReplacementPayload Then" in code
    assert "If Not DailyInputJournalApplyEnabled() Then Exit Function" in code
