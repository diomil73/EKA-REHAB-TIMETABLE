import pytest

from rehab_excel.daily_change_ledger_vba import VBA_CODE
from rehab_excel.daily_restore_in_session_vba import (
    build_in_session_ledger_vba,
    build_in_session_modern_ledger_vba,
)
from rehab_excel.daily_change_ledger_in_place_vba import VBA_CODE as MODERN_LEDGER_VBA_CODE


def test_transformer_replaces_close_reopen_bridge_with_in_session_apply():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert 'exitCode = CLng(shell.Run(commandLine, 0, True))' in transformed
    assert 'ApplyAuthoritativeRestorePreview previewPath, manifestPath' in transformed
    assert 'ResolveInSessionRestoreBridgeScript' in transformed
    assert 'sync_daily_restore_transaction_in_session.py' in transformed
    assert 'ThisWorkbook.SaveCopyAs rollbackPath' in transformed
    assert 'SyncRestoreSheetSet previewWorkbook, ThisWorkbook, manifestPath' in transformed
    assert 'ThisWorkbook.Close SaveChanges:=True' not in transformed
    assert 'Set exec = shell.Exec(commandLine)' not in transformed
    assert 'authoritative_commit_worker_cli.py' not in transformed


def test_in_session_restore_avoids_redundant_success_path_saves():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert 'ApplyAuthoritativeRestorePreview previewPath\n    RefreshDailyChangeLedgerView\n    ThisWorkbook.Save' not in transformed
    assert 'ThisWorkbook.Save\n    ThisWorkbook.SaveCopyAs rollbackPath' not in transformed
    assert 'ThisWorkbook.SaveCopyAs rollbackPath' in transformed
    assert 'SyncRestoreSheetSet previewWorkbook, ThisWorkbook, manifestPath' in transformed
    assert 'saveSeconds = 0#' in transformed
    assert 'Πενταπλός συγχρονισμός και save:' in transformed


def test_in_session_sync_invokes_exact_five_adapter_python_bridge_without_bounding_copy():
    transformed = build_in_session_ledger_vba(VBA_CODE)
    sync = transformed.split("Private Sub SyncRestoreSheetSet", 1)[1].split(
        "End Sub", 1
    )[0]

    assert "ResolveInSessionRestoreBridgeScript" in sync
    assert '" --target "' in sync
    assert '" --preview "' in sync
    assert '" --manifest "' in sync
    assert '" --excel-hwnd "' in sync
    assert "transactionRollbackVerified" in sync
    assert "transactionCommitted" in sync
    assert "MeaningfulRestoreRange" not in sync
    assert "sourceWorkbook.UsedRange" not in sync


def test_restore_success_reports_phase_timings_for_performance_diagnosis():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert 'backendStarted = Timer' in transformed
    assert 'backendSeconds = ElapsedRestoreSeconds(backendStarted)' in transformed
    assert 'rollbackSeconds = ElapsedRestoreSeconds(phaseStarted)' in transformed
    assert 'previewOpenSeconds = ElapsedRestoreSeconds(phaseStarted)' in transformed
    assert 'syncSeconds = ElapsedRestoreSeconds(phaseStarted)' in transformed
    assert 'saveSeconds = 0#' in transformed
    assert 'Private Function ElapsedRestoreSeconds(ByVal startedAt As Double) As Double' in transformed
    assert '"Διαγνωστικοί χρόνοι:"' in transformed
    assert '"Backend: "' in transformed
    assert '"Rollback copy: "' in transformed
    assert '"Άνοιγμα preview: "' in transformed
    assert '"Πενταπλός συγχρονισμός και save: "' in transformed


def test_transformer_keeps_atomic_selected_and_all_backend_arguments():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert 'Call RunAuthoritativeRestore(replacementArgs, False)' in transformed
    assert 'Call RunAuthoritativeRestore("", True)' in transformed
    assert 'commandLine = commandLine & " --all-active"' in transformed
    assert 'replacementArgs = replacementArgs & " --replacement-id " & QuoteArg(replacementId)' in transformed


def test_success_message_is_user_facing_not_implementation_facing():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert 'Η επαναφορά ολοκληρώθηκε επιτυχώς.' in transformed
    assert 'χωρίς κλείσιμο του αρχείου' not in transformed


def test_ledger_reason_uses_greek_business_label_for_legacy_technical_reasons():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert (
        'wsDaily.Cells(displayRow, 5).Value = '
        'GreekLedgerReason(CStr(wsLedger.Cells(ledgerRow, 9).Value))'
    ) in transformed
    assert 'GreekLedgerReason = "Απουσία θεραπευτή"' in transformed
    assert 'Case "", "temporary replacement", "daily_input therapist absence", "daily input therapist absence"' in transformed
    assert 'wsDaily.Cells(displayRow, 5).Value = wsLedger.Cells(ledgerRow, 9).Value' not in transformed


def test_transformer_requires_known_bridge_markers():
    with pytest.raises(ValueError, match="markers were not found"):
        build_in_session_ledger_vba("Option Explicit")


def test_in_session_failure_distinguishes_no_start_verified_rollback_and_unverified_rollback():
    transformed = build_in_session_ledger_vba(VBA_CODE)
    block = transformed.split("Private Sub ApplyAuthoritativeRestorePreview", 1)[1].split(
        "Private Function ElapsedRestoreSeconds", 1
    )[0]
    assert "ApplyError:" in block
    assert "Resume RollbackAttempt" in block
    assert "RollbackAttempt:" in block
    assert "If Not transactionStarted Then" in block
    assert "If transactionRollbackVerified Then GoTo RollbackVerifiedFailure" in block
    assert "If transactionCommitted Then GoTo CommitCleanupFailure" in block
    assert "RollbackVerifiedFailure:" in block
    assert "CommitCleanupFailure:" in block
    assert "RollbackUnverified:" in block
    assert "Μην συνεχίσετε καταχωρίσεις" in block
    assert "SyncRestoreSheetSet rollbackWorkbook" not in block


def test_restore_preflight_requires_lazily_created_replacement_fact_sheet():
    """Characterize the existing restore precondition; not a native pass claim."""
    source = build_in_session_ledger_vba(VBA_CODE)
    sheet_set = source.split("Private Function RestoreSheetNames()", 1)[1].split(
        "End Function", 1
    )[0]
    required = (
        "DAILY_REPLACEMENT_FACTS",
        "DAILY_CHANGE_LEDGER",
        "THERAPIST_DAILY",
        "MASTER_SCHEDULE",
        "DAILY_STATISTICS",
    )
    assert all(f'"{name}"' in sheet_set for name in required)
    preflight = source.split("Private Sub ValidateRestoreSheetSet", 1)[1].split(
        "End Sub", 1
    )[0]
    assert "If ws Is Nothing Then" in preflight
    assert "Err.Raise vbObjectError + 2911" in preflight


def test_restore_bridge_does_not_use_bounding_rectangle_or_unqualified_sheet_copy():
    source = build_in_session_ledger_vba(VBA_CODE)
    sync = source.split("Private Sub SyncRestoreSheetSet", 1)[1].split(
        "End Sub", 1
    )[0]
    assert "sync_daily_restore_transaction_in_session.py" in source
    assert "Copy Destination" not in sync
    assert "ClearContents" not in sync
    assert "MeaningfulRestoreRange" not in sync


def test_authoritative_restore_currently_saves_before_backend_preview():
    """Capture a persistence side effect that must receive future authorization."""
    source = build_in_session_ledger_vba(VBA_CODE)
    entry = source.split("Private Function RunAuthoritativeRestore", 1)[1].split(
        "End Function", 1
    )[0]
    assert entry.index("ThisWorkbook.Save") < entry.index(
        "exitCode = CLng(shell.Run(commandLine, 0, True))"
    )
    assert entry.index("ThisWorkbook.Save") < entry.index(
        "ApplyAuthoritativeRestorePreview previewPath"
    )


def test_authoritative_restore_validates_target_sheets_before_first_save():
    """Reject an incomplete sheet set before any persistent or backend side effect."""
    source = build_in_session_ledger_vba(VBA_CODE)
    entry = source.split("Private Function RunAuthoritativeRestore", 1)[1].split(
        "End Function", 1
    )[0]
    assert entry.count("ValidateRestoreSheetSet ThisWorkbook") == 1
    assert entry.index("ValidateRestoreSheetSet ThisWorkbook") < entry.index(
        "ThisWorkbook.Save"
    )
    assert entry.index("ValidateRestoreSheetSet ThisWorkbook") < entry.index(
        "exitCode = CLng(shell.Run(commandLine, 0, True))"
    )


def test_restore_bridge_keeps_five_sheet_preflight_and_routes_to_adapter_transaction():
    source = build_in_session_ledger_vba(VBA_CODE)
    entry = source.split("Private Function RunAuthoritativeRestore", 1)[1].split(
        "End Function", 1
    )[0]
    sync = source.split("Private Sub SyncRestoreSheetSet", 1)[1].split(
        "End Sub", 1
    )[0]
    assert entry.index("ValidateRestoreSheetSet ThisWorkbook") < entry.index(
        "ThisWorkbook.Save"
    )
    assert "ResolveInSessionRestoreBridgeScript" in sync
    assert "transactionCommitted" in sync
    assert "Err.Raise vbObjectError + 2912" not in sync
    for name in (
        "DAILY_REPLACEMENT_FACTS",
        "DAILY_CHANGE_LEDGER",
        "THERAPIST_DAILY",
        "MASTER_SCHEDULE",
        "DAILY_STATISTICS",
    ):
        assert f'"{name}"' in source


def test_restore_scripts_resolve_when_private_demo_is_outside_repository():
    transformed = build_in_session_ledger_vba(VBA_CODE)

    assert 'Environ$("DIOMIL_REPO_ROOT")' in transformed
    assert 'SpecialFolders("MyDocuments") & "\\GitHub\\EKA-REHAB-TIMETABLE"' in transformed
    assert "ResolveProjectPythonScript" in transformed
    assert "Python\\tools\\restore_daily_replacement_facts.py" in transformed
    assert "Python\\tools\\sync_daily_restore_transaction_in_session.py" in transformed
    assert 'fileSystem.GetAbsolutePathName(candidate)' in transformed


def test_modern_a_l_renderer_keeps_schema_marker_and_uses_five_sheet_bridge():
    transformed = build_in_session_modern_ledger_vba(MODERN_LEDGER_VBA_CODE)

    assert 'DailyChangeLedgerSchemaVersion = "MODERN_A_L"' in transformed
    assert "Private Function RunAuthoritativeRestore" in transformed
    assert "Private Sub SyncRestoreSheetSet" in transformed
    assert 'Call RunAuthoritativeRestore(" --replacement-id " & QuoteArg(changeId), False)' in transformed
    assert 'Call RunAuthoritativeRestore(args, False)' in transformed
    assert 'args = args & " --replacement-id " & QuoteArg(changeId)' in transformed
    assert 'args = args & " --replacement-id " & QuoteArg(Trim$(CStr(ws.Cells(row, 1).Value)))' in transformed
    assert "--change-id" not in transformed
    assert "RunDailyChangeRestore" not in transformed
    assert "ApplyDailyChangeRestorePayload" not in transformed
    assert "RestoreOneSheetFromRollback rollbackPath, LEDGER_SHEET" in transformed
    assert "RestoreDailyChangeTransaction" not in transformed
    assert "DailyInputJournalApplyEnabled()" in transformed
    assert "DailyRestoreNativeAccepted = False" in transformed
    assert "vbObjectError + 2912" in transformed
    assert "Public Sub RestoreDailyChangeLedgerFromRollback" in transformed
    assert "vbObjectError + 2841" in transformed


def test_modern_a_l_transformer_fails_closed_when_restore_markers_are_missing():
    with pytest.raises(ValueError, match="Modern A:L Restore executor markers"):
        build_in_session_modern_ledger_vba("Option Explicit")


def test_legacy_transform_also_keeps_restore_guard_closed():
    transformed = build_in_session_ledger_vba(VBA_CODE)
    assert "DailyRestoreNativeAccepted = False" in transformed
    assert "vbObjectError + 2912" in transformed
