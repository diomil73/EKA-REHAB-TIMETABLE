"""Prevent evidence loss after partial DAILY_INPUT persistence; source only."""
from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from rehab_excel.daily_input_journal_vba import JOURNAL_MODULE_CODE


def test_failed_parent_operation_keeps_original_payload_and_response():
    code = DAILY_INPUT_MODULE_CODE
    cleanup = code.split("\nCleanUp:\n", 1)[1].split("\nActionError:\n", 1)[0]
    assert "If transactionStarted And transactionComplete Then" in cleanup
    assert "If Not transactionStarted Or transactionComplete Then" in cleanup
    keep_boundary = cleanup.index("If Not transactionStarted Or transactionComplete Then")
    assert keep_boundary < cleanup.index("Kill payloadPath")
    assert keep_boundary < cleanup.index("Kill responsePath")
    assert cleanup.index("Kill payloadPath") < cleanup.index("End If", keep_boundary)
    assert cleanup.index("Kill responsePath") < cleanup.index("End If", keep_boundary)
    assert "Kill transactionRollbackPath" in cleanup


def test_incomplete_operation_never_claims_verified_rollback():
    code = DAILY_INPUT_MODULE_CODE
    incomplete = code.split("\nIncompleteApply:\n", 1)[1].split("\nCleanUp:\n", 1)[0]
    assert "Ενδέχεται να έχουν αποθηκευτεί μερικές αλλαγές" in incomplete
    assert "GoTo CleanUp" in incomplete
    assert "transactionComplete = True" not in incomplete


def test_production_apply_stays_locked():
    assert "DailyInputJournalApplyEnabled = False" in JOURNAL_MODULE_CODE
