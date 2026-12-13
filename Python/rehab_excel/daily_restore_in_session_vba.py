from __future__ import annotations


_RUN_START = "Private Function RunAuthoritativeRestore(ByVal replacementArgs As String, ByVal restoreAll As Boolean) As Boolean"
_JSON_READER_START = "Private Function JsonStringValue(ByVal jsonText As String, ByVal key As String) As String"
_LEDGER_REASON_ASSIGNMENT = "wsDaily.Cells(displayRow, 5).Value = wsLedger.Cells(ledgerRow, 9).Value"
_LOCALIZED_LEDGER_REASON_ASSIGNMENT = "wsDaily.Cells(displayRow, 5).Value = GreekLedgerReason(CStr(wsLedger.Cells(ledgerRow, 9).Value))"


_IN_SESSION_BLOCK = r'''Private Function RunAuthoritativeRestore(ByVal replacementArgs As String, ByVal restoreAll As Boolean) As Boolean
    Dim scriptPath As String
    Dim outputPath As String
    Dim responsePath As String
    Dim manifestPath As String
    Dim commandLine As String
    Dim shell As Object
    Dim exitCode As Long
    Dim responseText As String
    Dim errorText As String
    Dim previewPath As String
    Dim backendStarted As Double
    Dim backendSeconds As Double
    Dim rollbackSeconds As Double
    Dim previewOpenSeconds As Double
    Dim syncSeconds As Double
    Dim saveSeconds As Double

    On Error GoTo RestoreError

    If Not DailyRestoreNativeAccepted() Then
        Err.Raise vbObjectError + 2912, "RunAuthoritativeRestore", _
                  "Η επαναφορά παραμένει απενεργοποιημένη μέχρι την ολοκλήρωση της native αποδοχής."
    End If

    If ThisWorkbook.ReadOnly Then
        MsgBox "Το αρχείο είναι μόνο για ανάγνωση. Δεν μπορεί να γίνει επαναφορά.", vbExclamation, "Επαναφορά"
        Exit Function
    End If

    scriptPath = ResolveAuthoritativeRestoreScript()
    If Len(scriptPath) = 0 Then
        MsgBox "Δεν βρέθηκε το authoritative εργαλείο επαναφοράς.", vbCritical, "Επαναφορά"
        Exit Function
    End If

    ValidateRestoreSheetSet ThisWorkbook
    ThisWorkbook.Save

    outputPath = ThisWorkbook.Path & "\AUTHORITATIVE_LEDGER_RESTORE_PREVIEW.xlsm"
    manifestPath = outputPath & ".manifest.json"
    responsePath = Environ$("TEMP") & "\eka_daily_restore_response_" & _
                   Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".json"

    On Error Resume Next
    If Dir$(outputPath) <> "" Then Kill outputPath
    If Dir$(manifestPath) <> "" Then Kill manifestPath
    If Dir$(responsePath) <> "" Then Kill responsePath
    On Error GoTo RestoreError

    commandLine = QuoteArg("python") & " " & QuoteArg(scriptPath) & _
                  " --input " & QuoteArg(ThisWorkbook.FullName) & _
                  " --output " & QuoteArg(outputPath) & _
                  " --response " & QuoteArg(responsePath) & _
                  " --manifest " & QuoteArg(manifestPath) & _
                  " --overwrite" & replacementArgs
    If restoreAll Then commandLine = commandLine & " --all-active"

    Application.StatusBar = "Επαναφορά αλλαγής και επανυπολογισμός..."
    Set shell = CreateObject("WScript.Shell")
    backendStarted = Timer
    exitCode = CLng(shell.Run(commandLine, 0, True))
    backendSeconds = ElapsedRestoreSeconds(backendStarted)

    If Dir$(responsePath) <> "" Then responseText = ReadUtf8Text(responsePath)

    If exitCode <> 0 Or InStr(1, responseText, Chr$(34) & "ok" & Chr$(34) & ": false", vbTextCompare) > 0 Then
        errorText = JsonStringValue(responseText, "error")
        If Len(errorText) = 0 Then errorText = "Άγνωστο σφάλμα authoritative επαναφοράς."
        MsgBox "Η επαναφορά δεν ολοκληρώθηκε:" & vbCrLf & vbCrLf & errorText, vbExclamation, "Επαναφορά"
        GoTo FailedCleanup
    End If

    previewPath = JsonStringValue(responseText, "output_path")
    If Len(Trim$(previewPath)) = 0 Or Dir$(previewPath) = "" Then
        MsgBox "Το backend δεν επέστρεψε έγκυρο verified preview.", vbCritical, "Επαναφορά"
        GoTo FailedCleanup
    End If
    If Len(Trim$(JsonStringValue(responseText, "manifest_path"))) = 0 Or Dir$(manifestPath) = "" Then
        MsgBox "Το backend δεν επέστρεψε έγκυρο transaction manifest.", vbCritical, "Επαναφορά"
        GoTo FailedCleanup
    End If
    If StrComp(JsonStringValue(responseText, "manifest_path"), manifestPath, vbTextCompare) <> 0 Then
        MsgBox "Το transaction manifest path δεν συμφωνεί με το ζητούμενο output.", vbCritical, "Επαναφορά"
        GoTo FailedCleanup
    End If

    ApplyAuthoritativeRestorePreview previewPath, manifestPath, rollbackSeconds, previewOpenSeconds, syncSeconds, saveSeconds

    MsgBox "Η επαναφορά ολοκληρώθηκε επιτυχώς." & vbCrLf & vbCrLf & _
           "Διαγνωστικοί χρόνοι:" & vbCrLf & _
           "Backend: " & Format$(backendSeconds, "0.00") & " s" & vbCrLf & _
           "Rollback copy: " & Format$(rollbackSeconds, "0.00") & " s" & vbCrLf & _
           "Άνοιγμα preview: " & Format$(previewOpenSeconds, "0.00") & " s" & vbCrLf & _
           "Πενταπλός συγχρονισμός και save: " & Format$(syncSeconds, "0.00") & " s", _
           vbInformation, "Επαναφορά"

    RunAuthoritativeRestore = True

FailedCleanup:
    Application.StatusBar = False
    On Error Resume Next
    If Len(responsePath) > 0 And Dir$(responsePath) <> "" Then Kill responsePath
    If Len(manifestPath) > 0 And Dir$(manifestPath) <> "" Then Kill manifestPath
    If Len(outputPath) > 0 And Dir$(outputPath) <> "" Then Kill outputPath
    On Error GoTo 0
    Exit Function

RestoreError:
    Application.StatusBar = False
    MsgBox "Δεν ήταν δυνατή η authoritative επαναφορά: " & Err.Description, vbCritical, "Επαναφορά"
    Resume FailedCleanup
End Function

Private Sub ApplyAuthoritativeRestorePreview( _
    ByVal previewPath As String, _
    ByVal manifestPath As String, _
    ByRef rollbackSeconds As Double, _
    ByRef previewOpenSeconds As Double, _
    ByRef syncSeconds As Double, _
    ByRef saveSeconds As Double)
    Dim previewWorkbook As Workbook
    Dim rollbackPath As String
    Dim previousEvents As Boolean
    Dim previousScreenUpdating As Boolean
    Dim previousAlerts As Boolean
    Dim previousCalculation As XlCalculation
    Dim errorText As String
    Dim phaseStarted As Double
    Dim transactionStarted As Boolean
    Dim transactionRollbackVerified As Boolean
    Dim transactionCommitted As Boolean

    On Error GoTo ApplyError

    previousEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    previousAlerts = Application.DisplayAlerts
    previousCalculation = Application.Calculation

    rollbackPath = Environ$("TEMP") & "\eka_daily_restore_rollback_" & _
                   Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".xlsm"

    phaseStarted = Timer
    ThisWorkbook.SaveCopyAs rollbackPath
    rollbackSeconds = ElapsedRestoreSeconds(phaseStarted)

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    phaseStarted = Timer
    Set previewWorkbook = Application.Workbooks.Open( _
        Filename:=previewPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    HideWorkbookWindow previewWorkbook
    previewOpenSeconds = ElapsedRestoreSeconds(phaseStarted)

    ValidateRestoreSheetSet previewWorkbook
    ValidateRestoreSheetSet ThisWorkbook
    phaseStarted = Timer
    SyncRestoreSheetSet previewWorkbook, ThisWorkbook, manifestPath, _
                        transactionStarted, transactionRollbackVerified, transactionCommitted
    syncSeconds = ElapsedRestoreSeconds(phaseStarted)
    saveSeconds = 0#

    On Error Resume Next
    If Not previewWorkbook Is Nothing Then previewWorkbook.Close SaveChanges:=False
    Set previewWorkbook = Nothing
    On Error GoTo ApplyError

ApplyExit:
    Application.Calculation = previousCalculation
    Application.DisplayAlerts = previousAlerts
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
    If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> "" Then
        On Error Resume Next
        Kill rollbackPath
        On Error GoTo 0
    End If
    Exit Sub

ApplyError:
    errorText = Err.Description
    Resume RollbackAttempt

RollbackAttempt:
    On Error Resume Next
    If Not previewWorkbook Is Nothing Then previewWorkbook.Close SaveChanges:=False
    Set previewWorkbook = Nothing
    On Error GoTo RollbackFailed

    If Not transactionStarted Then
        On Error Resume Next
        If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> "" Then Kill rollbackPath
        On Error GoTo 0
        GoTo NoTransactionFailure
    End If

    If transactionCommitted Then GoTo CommitCleanupFailure
    If transactionRollbackVerified Then GoTo RollbackVerifiedFailure
    GoTo RollbackUnverified

RollbackFailed:
    errorText = errorText & " Recovery cleanup error: " & Err.Description
    GoTo RollbackUnverified

NoTransactionFailure:
    On Error Resume Next
    Application.Calculation = previousCalculation
    Application.DisplayAlerts = previousAlerts
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
    On Error GoTo 0
    Err.Raise vbObjectError + 2916, "ApplyAuthoritativeRestorePreview", _
              "Η συναλλαγή δεν ξεκίνησε και δεν έγιναν επιχειρησιακές εγγραφές. " & errorText

RollbackVerifiedFailure:
    On Error Resume Next
    Application.Calculation = previousCalculation
    Application.DisplayAlerts = previousAlerts
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
    On Error GoTo 0
    Err.Raise vbObjectError + 2913, "ApplyAuthoritativeRestorePreview", _
              "Η επαναφορά απέτυχε, αλλά το rollback των πέντε φύλλων επαληθεύτηκε. " & _
              "Το αντίγραφο ασφαλείας διατηρήθηκε: " & rollbackPath & ". " & errorText

CommitCleanupFailure:
    On Error Resume Next
    Application.Calculation = previousCalculation
    Application.DisplayAlerts = previousAlerts
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
    On Error GoTo 0
    Err.Raise vbObjectError + 2915, "ApplyAuthoritativeRestorePreview", _
              "Η πενταπλή συναλλαγή και η αποθήκευση επαληθεύτηκαν, αλλά απέτυχε ο καθαρισμός snapshot. " & _
              "Μην επαναλάβετε την ενέργεια. Διατηρήθηκε αντίγραφο: " & rollbackPath & ". " & errorText

RollbackUnverified:
    On Error Resume Next
    Application.Calculation = previousCalculation
    Application.DisplayAlerts = previousAlerts
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
    On Error GoTo 0
    Err.Raise vbObjectError + 2910, "ApplyAuthoritativeRestorePreview", _
              "Η επαναφορά απέτυχε και το rollback δεν επαληθεύτηκε. " & _
              "Μην συνεχίσετε καταχωρίσεις. Διατηρήθηκε αντίγραφο ασφαλείας: " & rollbackPath & ". " & errorText
End Sub

Private Function ElapsedRestoreSeconds(ByVal startedAt As Double) As Double
    Dim elapsed As Double
    elapsed = Timer - startedAt
    If elapsed < 0 Then elapsed = elapsed + 86400#
    ElapsedRestoreSeconds = elapsed
End Function

Private Sub HideWorkbookWindow(ByVal workbookValue As Workbook)
    On Error Resume Next
    If workbookValue.Windows.Count > 0 Then workbookValue.Windows(1).Visible = False
    On Error GoTo 0
End Sub

Private Sub ValidateRestoreSheetSet(ByVal workbookValue As Workbook)
    Dim sheetNames As Variant
    Dim sheetName As Variant
    Dim ws As Worksheet

    sheetNames = RestoreSheetNames()
    For Each sheetName In sheetNames
        Set ws = Nothing
        On Error Resume Next
        Set ws = workbookValue.Worksheets(CStr(sheetName))
        On Error GoTo 0
        If ws Is Nothing Then
            Err.Raise vbObjectError + 2911, , _
                "Λείπει απαιτούμενο φύλλο επαναφοράς: " & CStr(sheetName)
        End If
    Next sheetName
End Sub

Private Sub SyncRestoreSheetSet( _
    ByVal sourceWorkbook As Workbook, _
    ByVal targetWorkbook As Workbook, _
    ByVal manifestPath As String, _
    ByRef transactionStarted As Boolean, _
    ByRef transactionRollbackVerified As Boolean, _
    ByRef transactionCommitted As Boolean)
    Dim scriptPath As String
    Dim responsePath As String
    Dim commandLine As String
    Dim responseText As String
    Dim errorText As String
    Dim shell As Object
    Dim exitCode As Long

    transactionStarted = False
    transactionRollbackVerified = False
    transactionCommitted = False

    scriptPath = ResolveInSessionRestoreBridgeScript()
    If Len(scriptPath) = 0 Then
        Err.Raise vbObjectError + 2917, "SyncRestoreSheetSet", _
            "Δεν βρέθηκε ο in-session five-adapter Restore bridge."
    End If
    If Len(Trim$(manifestPath)) = 0 Or Dir$(manifestPath) = "" Then
        Err.Raise vbObjectError + 2918, "SyncRestoreSheetSet", _
            "Λείπει το verified Restore transaction manifest."
    End If

    responsePath = Environ$("TEMP") & "\eka_daily_restore_transaction_" & _
                   Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".json"
    commandLine = QuoteArg("python") & " " & QuoteArg(scriptPath) & _
                  " --target " & QuoteArg(targetWorkbook.FullName) & _
                  " --preview " & QuoteArg(sourceWorkbook.FullName) & _
                  " --manifest " & QuoteArg(manifestPath) & _
                  " --excel-hwnd " & CStr(targetWorkbook.Application.Hwnd) & _
                  " --response " & QuoteArg(responsePath)

    Set shell = CreateObject("WScript.Shell")
    exitCode = CLng(shell.Run(commandLine, 0, True))
    If Dir$(responsePath) <> "" Then responseText = ReadUtf8Text(responsePath)

    transactionStarted = (InStr(1, responseText, Chr$(34) & "transaction_started" & Chr$(34) & ": true", vbTextCompare) > 0)
    transactionRollbackVerified = (InStr(1, responseText, Chr$(34) & "rollback_verified" & Chr$(34) & ": true", vbTextCompare) > 0)
    transactionCommitted = (InStr(1, responseText, Chr$(34) & "commit_verified" & Chr$(34) & ": true", vbTextCompare) > 0)

    If exitCode <> 0 Or InStr(1, responseText, Chr$(34) & "ok" & Chr$(34) & ": false", vbTextCompare) > 0 Then
        errorText = JsonStringValue(responseText, "error")
        If Len(errorText) = 0 Then errorText = "Άγνωστο σφάλμα in-session Restore bridge."
        On Error Resume Next
        If Dir$(responsePath) <> "" Then Kill responsePath
        On Error GoTo 0
        Err.Raise vbObjectError + 2919, "SyncRestoreSheetSet", errorText
    End If

    If Not transactionCommitted Then
        On Error Resume Next
        If Dir$(responsePath) <> "" Then Kill responsePath
        On Error GoTo 0
        Err.Raise vbObjectError + 2920, "SyncRestoreSheetSet", _
            "Το bridge δεν επιβεβαίωσε commit και save των πέντε φύλλων."
    End If

    On Error Resume Next
    If Dir$(responsePath) <> "" Then Kill responsePath
    On Error GoTo 0
End Sub

Private Function RestoreSheetNames() As Variant
    RestoreSheetNames = Array( _
        "DAILY_REPLACEMENT_FACTS", _
        "DAILY_CHANGE_LEDGER", _
        "THERAPIST_DAILY", _
        "MASTER_SCHEDULE", _
        "DAILY_STATISTICS")
End Function

Private Function ResolveProjectPythonScript(ByVal relativeScript As String) As String
    Dim candidate As String
    Dim repoRoot As String
    Dim shell As Object
    Dim fileSystem As Object

    On Error GoTo ResolveError
    Set fileSystem = CreateObject("Scripting.FileSystemObject")

    repoRoot = Trim$(Environ$("DIOMIL_REPO_ROOT"))
    If Len(repoRoot) > 0 Then
        candidate = fileSystem.BuildPath(repoRoot, relativeScript)
        If Dir$(candidate) <> "" Then
            ResolveProjectPythonScript = fileSystem.GetAbsolutePathName(candidate)
            Exit Function
        End If
    End If

    candidate = ThisWorkbook.Path & "\" & relativeScript
    If Dir$(candidate) <> "" Then
        ResolveProjectPythonScript = fileSystem.GetAbsolutePathName(candidate)
        Exit Function
    End If

    candidate = ThisWorkbook.Path & "\..\.." & "\" & relativeScript
    If Dir$(candidate) <> "" Then
        ResolveProjectPythonScript = fileSystem.GetAbsolutePathName(candidate)
        Exit Function
    End If

    Set shell = CreateObject("WScript.Shell")
    repoRoot = shell.SpecialFolders("MyDocuments") & "\GitHub\EKA-REHAB-TIMETABLE"
    candidate = fileSystem.BuildPath(repoRoot, relativeScript)
    If Dir$(candidate) <> "" Then
        ResolveProjectPythonScript = fileSystem.GetAbsolutePathName(candidate)
        Exit Function
    End If

ResolveError:
    ResolveProjectPythonScript = ""
End Function

Private Function ResolveAuthoritativeRestoreScript() As String
    ResolveAuthoritativeRestoreScript = ResolveProjectPythonScript( _
        "Python\tools\restore_daily_replacement_facts.py")
End Function

Private Function ResolveInSessionRestoreBridgeScript() As String
    ResolveInSessionRestoreBridgeScript = ResolveProjectPythonScript( _
        "Python\tools\sync_daily_restore_transaction_in_session.py")
End Function

Private Function DailyRestoreNativeAccepted() As Boolean
    ' Fail closed until the complete five-adapter transaction passes native Excel acceptance.
    DailyRestoreNativeAccepted = False
End Function

Private Function GreekLedgerReason(ByVal rawReason As String) As String
    Dim normalized As String

    normalized = LCase$(Trim$(rawReason))
    Select Case normalized
        Case "", "temporary replacement", "daily_input therapist absence", "daily input therapist absence"
            GreekLedgerReason = "Απουσία θεραπευτή"
        Case Else
            GreekLedgerReason = rawReason
    End Select
End Function

'''



def build_in_session_ledger_vba(base_code: str) -> str:
    """Replace the obsolete close/reopen commit leg with an in-session bridge.

    The authoritative Python backend still builds and verifies a separate preview.
    Excel then imports the verified operational sheet state into the already-open
    workbook, with an in-session rollback copy. No terminal window, workbook close,
    or reopen worker is part of the primary ledger restore path.
    """

    start = base_code.find(_RUN_START)
    end = base_code.find(_JSON_READER_START)
    if start < 0 or end < 0 or end <= start:
        raise ValueError("Daily ledger VBA bridge markers were not found")
    if _LEDGER_REASON_ASSIGNMENT not in base_code:
        raise ValueError("Daily ledger reason assignment marker was not found")

    transformed = base_code[:start] + _IN_SESSION_BLOCK + base_code[end:]
    transformed = transformed.replace(
        _LEDGER_REASON_ASSIGNMENT,
        _LOCALIZED_LEDGER_REASON_ASSIGNMENT,
        1,
    )
    forbidden = (
        "Set exec = shell.Exec(commandLine)",
        "ThisWorkbook.Close SaveChanges:=True",
        "StartAuthoritativeRestoreCommit",
        "ResolveAuthoritativeCommitWorkerScript",
        "authoritative_commit_worker_cli.py",
    )
    leftovers = [marker for marker in forbidden if marker in transformed]
    if leftovers:
        raise ValueError(f"Obsolete close/reopen bridge markers remain: {leftovers!r}")
    return transformed

_MODERN_RESTORE_START = "Private Function RunDailyChangeRestore(ByVal changeArgs As String) As Boolean"
_MODERN_PAYLOAD_START = "Private Function PayloadValue(ByVal raw As String) As String"

_JSON_STRING_VALUE_BLOCK = r'''Private Function JsonStringValue(ByVal jsonText As String, ByVal key As String) As String
    Dim marker As String, startPos As Long, index As Long, ch As String, escaped As Boolean, value As String
    marker = Chr$(34) & key & Chr$(34) & ":"
    startPos = InStr(1, jsonText, marker, vbTextCompare)
    If startPos = 0 Then Exit Function
    startPos = InStr(startPos + Len(marker), jsonText, Chr$(34))
    If startPos = 0 Then Exit Function
    For index = startPos + 1 To Len(jsonText)
        ch = Mid$(jsonText, index, 1)
        If escaped Then
            Select Case ch
                Case "n": value = value & vbLf
                Case "r": value = value & vbCr
                Case "t": value = value & vbTab
                Case Else: value = value & ch
            End Select
            escaped = False
        ElseIf ch = "\" Then
            escaped = True
        ElseIf ch = Chr$(34) Then
            Exit For
        Else
            value = value & ch
        End If
    Next index
    JsonStringValue = value
End Function
'''


def build_in_session_modern_ledger_vba(base_code: str) -> str:
    """Install the five-sheet in-session Restore bridge into the modern A:L module.

    Keep the modern ledger renderer and its public button names. Replace only the
    old payload/copy-back Restore executor; selected ChangeIDs are routed to the
    authoritative ReplacementId backend and the unsafe sheet-copy recovery helper
    is replaced by a fail-closed stub.
    """

    start = base_code.find(_MODERN_RESTORE_START)
    end = base_code.find(_MODERN_PAYLOAD_START)
    if start < 0 or end < 0 or end <= start:
        raise ValueError("Modern A:L Restore executor markers were not found")

    single_call = 'RunDailyChangeRestore " --change-id " & QuoteArg(changeId)'
    selected_call = "RunDailyChangeRestore args"
    selected_id_call = 'args = args & " --change-id " & QuoteArg(changeId)'
    all_call = 'args = args & " --change-id " & QuoteArg(Trim$(CStr(ws.Cells(row, 1).Value)))'
    if base_code.count(single_call) != 1:
        raise ValueError("Modern single-row Restore button marker was not found exactly once")
    if base_code.count(selected_call) != 2:
        raise ValueError("Modern selected/all Restore button markers were not found exactly twice")
    if base_code.count(selected_id_call) != 1:
        raise ValueError("Modern selected Restore ChangeID argument marker was not found exactly once")
    if base_code.count(all_call) != 1:
        raise ValueError("Modern RestoreAll ChangeID argument marker was not found exactly once")

    rollback_start = base_code.find(
        "Public Sub RestoreDailyChangeLedgerFromRollback(ByVal rollbackPath As String)"
    )
    rollback_helper_start = base_code.find(
        "Private Sub RestoreOneSheetFromRollback(ByVal rollbackPath As String, ByVal sheetName As String)"
    )
    if rollback_start < 0 or rollback_helper_start < 0:
        raise ValueError("Modern DAILY_INPUT ledger rollback helper markers were not found")
    rollback_end = base_code.find("End Sub", rollback_start)
    rollback_helper_end = base_code.find("End Sub", rollback_helper_start)
    if rollback_end < 0 or rollback_helper_end < 0:
        raise ValueError("Modern DAILY_INPUT ledger rollback helper endings were not found")
    ledger_rollback_helpers = (
        base_code[rollback_start:rollback_end + len("End Sub")]
        + "\n\n"
        + base_code[rollback_helper_start:rollback_helper_end + len("End Sub")]
    )

    transformed = (
        base_code[:start]
        + _IN_SESSION_BLOCK
        + "\n"
        + _JSON_STRING_VALUE_BLOCK
        + "\n"
        + ledger_rollback_helpers
        + "\n"
        + base_code[end:]
    )
    transformed = transformed.replace(
        single_call,
        'Call RunAuthoritativeRestore(" --replacement-id " & QuoteArg(changeId), False)',
        1,
    )
    transformed = transformed.replace(
        selected_id_call,
        selected_id_call.replace("--change-id", "--replacement-id"),
        1,
    )
    transformed = transformed.replace(
        all_call,
        all_call.replace("--change-id", "--replacement-id"),
        1,
    )
    transformed = transformed.replace(
        selected_call,
        "Call RunAuthoritativeRestore(args, False)",
    )

    forbidden = (
        "RunDailyChangeRestore",
        "ApplyDailyChangeRestorePayload",
        "RestoreDailyChangeTransaction",
        "--change-id",
    )
    leftovers = [marker for marker in forbidden if marker in transformed]
    if leftovers:
        raise ValueError(f"Obsolete modern Restore executor markers remain: {leftovers!r}")
    if 'DailyChangeLedgerSchemaVersion = "MODERN_A_L"' not in transformed:
        raise ValueError("Modern A:L schema marker was not preserved")
    if "DailyInputJournalApplyEnabled()" not in transformed:
        raise ValueError("Daily Input journal write gate was unexpectedly removed")
    if "DailyRestoreNativeAccepted = False" not in transformed:
        raise ValueError("Restore native acceptance gate was unexpectedly enabled")
    if "vbObjectError + 2912" not in transformed:
        raise ValueError("Fail-closed Restore guard vbObjectError + 2912 was removed")
    if "RestoreOneSheetFromRollback rollbackPath, LEDGER_SHEET" not in transformed:
        raise ValueError("DAILY_INPUT ledger rollback helper was not preserved")
    return transformed
