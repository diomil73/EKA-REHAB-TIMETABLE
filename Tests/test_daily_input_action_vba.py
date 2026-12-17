import inspect

from rehab_excel.daily_input_action_vba import (
    DAILY_INPUT_MACRO_NAME,
    DAILY_INPUT_MODULE_CODE,
    DAILY_INPUT_MODULE_NAME,
    install_daily_input_action,
)


def _messages(source: str) -> str:
    return "\n".join(line for line in source.splitlines() if "MsgBox" in line).casefold()


def test_daily_input_action_component_names_are_stable():
    assert DAILY_INPUT_MODULE_NAME == "modDailyInputAction"
    assert DAILY_INPUT_MACRO_NAME == "ApplyDailyInputPreview"


def test_daily_input_action_saves_before_hidden_validation():
    save_pos = DAILY_INPUT_MODULE_CODE.index("ThisWorkbook.Save")
    run_pos = DAILY_INPUT_MODULE_CODE.index('CreateObject("WScript.Shell").Run(commandLine, 0, True)')
    assert save_pos < run_pos
    assert ".Exec(" not in DAILY_INPUT_MODULE_CODE


def test_daily_input_initial_save_disables_events_and_restores_them():
    source = DAILY_INPUT_MODULE_CODE
    initial_pos = source.index('currentPhase = "initial save"')
    disable_pos = source.index("Application.EnableEvents = False", initial_pos)
    save_pos = source.index("ThisWorkbook.Save", disable_pos)
    restore_pos = source.index("Application.EnableEvents = previousEvents", save_pos)

    assert initial_pos < disable_pos < save_pos < restore_pos
    assert 'WriteDailyInputDiagnostic Err.Number, Err.Description, currentPhase' in source


def test_daily_input_preparation_failure_is_diagnostic_not_operator_technical_detail():
    source = DAILY_INPUT_MODULE_CODE
    messages = _messages(source)

    assert 'currentPhase = "python preparation"' in source
    assert 'backendError = Trim$(responseText)' in source
    assert 'WriteDailyInputDiagnostic exitCode, backendError, currentPhase' in source
    assert "backenderror" not in messages
    assert "responsepath" not in messages


def test_daily_input_action_uses_in_place_write_plan():
    source = DAILY_INPUT_MODULE_CODE

    assert "prepare_daily_input_in_place.py" in source
    assert '" --input "' in source
    assert '" --payload "' in source
    assert '" --response "' in source
    assert "Public Function ApplyValidatedDailyInputPayload" in source
    assert "ApplyPatch" in source
    assert "VerifyPatch" in source
    assert "RestorePatchesFromRollback" in source
    assert "ThisWorkbook.SaveCopyAs rollbackPath" in source


def test_daily_input_action_has_no_close_reopen_commit_handoff():
    source = DAILY_INPUT_MODULE_CODE

    assert "ThisWorkbook.Close" not in source
    assert "Application.OnTime" not in source
    assert "authoritative_commit_worker_cli.py" not in source
    assert "StartAuthoritativeCommit" not in source
    assert "post_reopen_target" not in source
    assert "DAILY_INPUT_APPLIED_PREVIEW.xlsm" not in source


def test_daily_input_action_reports_operator_facing_results_only():
    source = DAILY_INPUT_MODULE_CODE
    messages = _messages(source)

    assert "Η ημερήσια κατάσταση δεν εφαρμόστηκε" in source
    assert "Η ημερήσια κατάσταση εφαρμόστηκε επιτυχώς." in source
    assert "Η ημερήσια κατάσταση και οι αναπληρώσεις εφαρμόστηκαν επιτυχώς." in source
    assert "backend" not in messages
    assert "worker" not in messages
    assert "preview" not in messages
    assert "hash" not in messages
    assert "κλείσει προσωρινά" not in messages
    assert "ανοίξει ξανά" not in messages


def test_daily_input_action_routes_to_global_replacement_workflow_only_when_needed():
    source = DAILY_INPUT_MODULE_CODE

    assert 'replacementsNeeded = JsonLongValue(responseText, "replacement_sessions_needed")' in source
    assert "If replacementsNeeded > 0 Then" in source
    assert "ResolveDailyReplacementsInPlace()" in source
    assert "ActivateReplacementScreen" not in source
    assert 'Worksheets("REPLACEMENTS").Activate' not in source
    assert "GoToMaster" in source


def test_daily_input_success_refreshes_operational_views_without_retired_master_workload_shape():
    source = DAILY_INPUT_MODULE_CODE

    assert "RefreshOperationalViews" in source
    # Active workload module is calculation-only; the retired rendering entrypoint
    # must not be referenced by this VBA module.
    assert "RenderTherapistWorkloadStrip" not in source
    assert 'master.Shapes("ekaWorkload_Refresh")' not in source
    assert "ApplyMasterView" in source
    assert 'Worksheets("THERAPIST_DAILY")' in source


def test_daily_input_installer_adds_guided_replacement_and_workload_modules():
    source = inspect.getsource(install_daily_input_action)

    assert "install_global_replacement_action(vbproject)" in source
    assert "install_double_booking_review(vbproject)" in source
    assert "WORKLOAD_MODULE_NAME" in source
    assert "WORKLOAD_MODULE_CODE" in source
    assert "install_daily_input_journal(vbproject)" in source


def test_daily_input_patch_application_preserves_presentation_contract():
    source = DAILY_INPUT_MODULE_CODE

    assert "infectious_yellow" in source
    assert "robotic_pink" in source
    assert "outpatient_light_blue" in source
    assert "student_active_green" in source
    assert "robotic_orange" in source
    assert "ApplyTextRuns" in source
    assert "VerifyTextRuns" in source


def test_daily_input_mixed_font_cells_are_handled_without_cdbl_null_failure():
    source = DAILY_INPUT_MODULE_CODE

    assert "fontSizeValue = cell.Font.Size" in source
    assert "If IsNull(fontSizeValue) Then" in source
    assert "Len(textRuns) = 0" in source
    assert "If CDbl(cell.Font.Size) < CDbl(minFontToken)" not in source


def test_daily_input_native_failure_writes_hidden_temp_diagnostic_only():
    source = DAILY_INPUT_MODULE_CODE
    messages = _messages(source)

    assert "WriteDailyInputDiagnostic" in source
    assert "eka_daily_input_last_error.log" in source
    assert 'Print #handle, "phase=" & phase' in source
    assert 'Print #handle, "patch_index=" & CStr(patchIndex)' in source
    assert 'Print #handle, "sheet=" & sheetName' in source
    assert 'Print #handle, "cell=" & cellAddress' in source
    assert "eka_daily_input_last_error.log" not in messages


def test_failed_apply_never_claims_verified_rollback_and_retains_backup():
    """Safety regression: a failed copy-back cannot report success or erase evidence."""
    source = DAILY_INPUT_MODULE_CODE
    function = source.split("Public Function ApplyValidatedDailyInputPayload", 1)[1]
    function = function.split("Private Sub PreserveDailyInputFailureArtifacts", 1)[0]
    assert "Resume RollbackAttempt" in function
    assert "RollbackAttempt:" in function
    assert "On Error GoTo RollbackFailed" in function
    assert "RollbackFailed:" in function
    assert "Resume RollbackUnverified" in function
    assert "RollbackUnverified:" in function
    assert "Δεν έχει επαληθευτεί πλήρης επαναφορά" in function
    assert "Μην συνεχίσετε καταχωρίσεις" in function
    assert "οι αλλαγές αναιρέθηκαν" not in function
    assert "If ApplyValidatedDailyInputPayload Then" in function
    assert "If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> \"\" Then Kill rollbackPath" in function
    cleanup = function.split("ApplyExit:", 1)[1].split("ApplyError:", 1)[0]
    assert cleanup.index("If ApplyValidatedDailyInputPayload Then") < cleanup.index("Kill rollbackPath")
    assert "Kill rollbackPath" not in function.split("ApplyError:", 1)[1]
    assert "previousEvents = Application.EnableEvents" in function.split('currentPhase = "read payload"', 1)[0]
    assert "previousScreenUpdating = Application.ScreenUpdating" in function.split(
        'currentPhase = "read payload"', 1
    )[0]


def test_canonical_ledger_patch_remains_inside_guarded_rollback_attempt():
    from rehab_excel.daily_change_ledger_in_place_vba import patch_daily_input_for_ledger

    patched = patch_daily_input_for_ledger(DAILY_INPUT_MODULE_CODE)
    rollback = patched.split("RollbackAttempt:", 1)[1].split("RollbackFailed:", 1)[0]
    assert rollback.index("On Error GoTo RollbackFailed") < rollback.index(
        "RestorePatchesFromRollback rollbackPath, lines"
    )
    assert rollback.index("RestorePatchesFromRollback rollbackPath, lines") < rollback.index(
        "RestoreDailyChangeLedgerFromRollback rollbackPath"
    )
    assert rollback.index("RestoreDailyChangeLedgerFromRollback rollbackPath") < rollback.index(
        "ThisWorkbook.Save"
    )
    assert "Δεν έχει επαληθευτεί πλήρης επαναφορά" in patched


def test_daily_apply_outer_transaction_keeps_backup_until_refresh_and_replacements_finish():
    source = DAILY_INPUT_MODULE_CODE
    action = source.split("Public Sub ApplyDailyInputPreview()", 1)[1].split(
        "Public Function ApplyValidatedDailyInputPayload", 1
    )[0]
    start = action.index('currentPhase = "capture complete operation rollback"')
    backup = action.index("ThisWorkbook.SaveCopyAs transactionRollbackPath")
    patch = action.index("If Not ApplyValidatedDailyInputPayload(payloadPath) Then")
    refresh = action.index("If Not RefreshOperationalViews() Then GoTo IncompleteApply")
    replacements = action.index("If Not ResolveDailyReplacementsInPlace() Then GoTo IncompleteApply")
    final_save = action.index('currentPhase = "save after all dependent steps"')
    complete = action.index("transactionComplete = True")
    success = action.index('MsgBox "Η ημερήσια κατάσταση και οι αναπληρώσεις εφαρμόστηκαν επιτυχώς."')
    assert start < backup < patch < refresh < replacements < final_save < complete < success
    assert action.index("ThisWorkbook.Save\n    transactionComplete = True") == final_save + len(
        'currentPhase = "save after all dependent steps"\n    '
    )
    assert "If Not RefreshOperationalViews() Then GoTo IncompleteApply" in action
    assert "GoTo IncompleteApply" in action
    assert "Ενδέχεται να έχουν αποθηκευτεί μερικές αλλαγές." in action
    assert "If transactionStarted And transactionComplete Then" in action
    cleanup = action.split("CleanUp:", 1)[1].split("ActionError:", 1)[0]
    assert "Kill transactionRollbackPath" in cleanup
    assert cleanup.index("If transactionStarted And transactionComplete Then") < cleanup.index(
        "Kill transactionRollbackPath"
    )
    assert "Kill transactionRollbackPath" not in action.split("ActionError:", 1)[1]
    assert "Μην συνεχίσετε καταχωρίσεις" in action
    assert "Public Sub ApplyDailyInputPreview()" in source
    assert "Public Function ApplyValidatedDailyInputPayload(ByVal payloadPath As String) As Boolean" in source


def test_apply_is_fail_closed_until_full_journal_lifecycle_is_enabled():
    source = DAILY_INPUT_MODULE_CODE
    action = source.split("Public Sub ApplyDailyInputPreview()", 1)[1].split(
        "Public Function ApplyValidatedDailyInputPayload", 1
    )[0]
    guard = action.split("If Not DailyInputJournalApplyEnabled() Then", 1)[1].split(
        "End If", 1
    )[0]
    assert "Exit Sub" in guard
    assert "Δεν έγιναν αλλαγές" in guard
    assert action.index("DailyInputJournalApplyEnabled()") < action.index("ThisWorkbook.Save")

def test_public_patch_executor_cannot_bypass_disabled_apply_gate():
    """Calling the exported VBA function directly must not start a mutation."""
    source = DAILY_INPUT_MODULE_CODE
    procedure = source.split(
        "Public Function ApplyValidatedDailyInputPayload(ByVal payloadPath As String) As Boolean", 1
    )[1].split("End Function", 1)[0]
    guard = "If Not DailyInputJournalApplyEnabled() Then Exit Function"
    assert guard in procedure
    assert procedure.index(guard) < procedure.index("On Error GoTo ApplyError")
    assert procedure.index(guard) < procedure.index("ReadUtf8Text(payloadPath)")
    assert procedure.index(guard) < procedure.index("ThisWorkbook.SaveCopyAs rollbackPath")
    assert procedure.index(guard) < procedure.index("ApplyPatch parts")
    assert procedure.index(guard) < procedure.index("ThisWorkbook.Save")

    # The actual installer applies other source patches; the safety guard must survive.
    from rehab_excel.daily_change_ledger_in_place_vba import patch_daily_input_for_ledger
    patched = patch_daily_input_for_ledger(source)
    patched_executor = patched.split(
        "Public Function ApplyValidatedDailyInputPayload(ByVal payloadPath As String) As Boolean", 1
    )[1].split("End Function", 1)[0]
    assert guard in patched_executor
    assert patched_executor.index(guard) < patched_executor.index("ApplyPatch parts")
