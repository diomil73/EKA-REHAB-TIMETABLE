from __future__ import annotations


MODULE_NAME = "modDailyChangeLedger"
LEDGER_SHEET = "DAILY_CHANGE_LEDGER"
HEADERS = (
    "ChangeID",
    "Date",
    "ChangeType",
    "SubjectID",
    "Subject",
    "FromText",
    "ToText",
    "Reason",
    "SourceRow",
    "Status",
    "RestoredAt",
    "DisplayRow",
)


VBA_CODE = r'''Option Explicit

Private Const LEDGER_SHEET As String = "DAILY_CHANGE_LEDGER"
Private Const DAILY_SHEET As String = "THERAPIST_DAILY"
Private Const INPUT_SHEET As String = "DAILY_INPUT"
Private Const SHAPE_PREFIX As String = "ekaLedger_"
Private Const STATUS_ACTIVE As String = "ACTIVE"
Private Const STATUS_RESTORED As String = "RESTORED"

Public Function DailyChangeLedgerSchemaVersion() As String
    DailyChangeLedgerSchemaVersion = "MODERN_A_L"
End Function

Public Sub ValidateDailyChangePayload(ByVal parts As Variant)
    If UBound(parts) <> 9 Then Err.Raise vbObjectError + 2801, , "Invalid CHANGE payload"
    If PayloadValue(parts(0)) <> "CHANGE" Then Err.Raise vbObjectError + 2802, , "Invalid CHANGE row kind"
    If Len(PayloadValue(parts(1))) = 0 Then Err.Raise vbObjectError + 2803, , "Missing change id"
    If Not IsNumeric(PayloadValue(parts(9))) Then Err.Raise vbObjectError + 2804, , "Invalid source row"
End Sub

Public Sub PersistDailyChangePayload(ByVal parts As Variant)
    Dim ws As Worksheet, lastRow As Long, row As Long, changeId As String
    ' Public ledger writer is not an alternative entry point while Apply is locked.
    If Not DailyInputJournalApplyEnabled() Then Err.Raise vbObjectError + 2806, , "Journal transaction unavailable"
    ValidateDailyChangePayload parts
    Set ws = ThisWorkbook.Worksheets(LEDGER_SHEET)
    changeId = PayloadValue(parts(1))
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For row = 2 To lastRow
        If Trim$(CStr(ws.Cells(row, 1).Value)) = changeId Then
            If UCase$(Trim$(CStr(ws.Cells(row, 10).Value))) = STATUS_ACTIVE Then Exit Sub
            Err.Raise vbObjectError + 2805, , "Daily change id already exists with non-active state"
        End If
    Next row
    row = IIf(lastRow < 2, 2, lastRow + 1)
    ws.Cells(row, 1).Value2 = changeId
    ws.Cells(row, 2).Value2 = PayloadValue(parts(2))
    ws.Cells(row, 3).Value2 = PayloadValue(parts(3))
    ws.Cells(row, 4).Value2 = PayloadValue(parts(4))
    ws.Cells(row, 5).Value2 = PayloadValue(parts(5))
    ws.Cells(row, 6).Value2 = PayloadValue(parts(6))
    ws.Cells(row, 7).Value2 = PayloadValue(parts(7))
    ws.Cells(row, 8).Value2 = PayloadValue(parts(8))
    ws.Cells(row, 9).Value2 = CLng(PayloadValue(parts(9)))
    ws.Cells(row, 10).Value2 = STATUS_ACTIVE
    ws.Visible = xlSheetVeryHidden
End Sub

Private Function DailyLedgerActionMatches(ByVal shp As Shape, ByVal expectedAction As String) As Boolean
    Dim actionText As String, qualifier As String, separator As Long
    actionText = Trim$(CStr(shp.OnAction))
    separator = InStrRev(actionText, "!")
    If separator > 0 Then
        qualifier = Trim$(Left$(actionText, separator - 1))
        ' Excel persists a macro assigned in the current workbook as [0]!Macro.
        ' Also accept an explicit current-workbook qualifier, never another workbook.
        If qualifier <> "[0]" Then
            If Left$(qualifier, 1) = "'" And Right$(qualifier, 1) = "'" Then
                qualifier = Mid$(qualifier, 2, Len(qualifier) - 2)
            End If
            If Left$(qualifier, 1) = "[" And Right$(qualifier, 1) = "]" Then
                qualifier = Mid$(qualifier, 2, Len(qualifier) - 2)
            End If
            If StrComp(qualifier, ThisWorkbook.Name, vbTextCompare) <> 0 Then Exit Function
        End If
        actionText = Mid$(actionText, separator + 1)
    End If
    DailyLedgerActionMatches = (StrComp(actionText, expectedAction, vbTextCompare) = 0)
End Function

Private Function IsOwnedDailyChangeLedgerShape(ByVal shp As Shape) As Boolean
    Dim shapeName As String, suffix As String
    shapeName = CStr(shp.Name)
    If Left$(shapeName, Len(SHAPE_PREFIX)) <> SHAPE_PREFIX Then Exit Function
    suffix = Mid$(shapeName, Len(SHAPE_PREFIX) + 1)

    ' VBA And is not short-circuiting: test Shape.Type before reading FormControlType.
    If suffix = "RestoreSelected" Then
        If shp.Type <> 8 Then Exit Function
        If shp.FormControlType <> 0 Then Exit Function
        If DailyLedgerActionMatches(shp, "RestoreSelectedDailyChanges") Then
            IsOwnedDailyChangeLedgerShape = True
        End If
        Exit Function
    End If

    If suffix = "RestoreAll" Then
        If shp.Type <> 8 Then Exit Function
        If shp.FormControlType <> 0 Then Exit Function
        If DailyLedgerActionMatches(shp, "RestoreAllDailyChanges") Then
            IsOwnedDailyChangeLedgerShape = True
        End If
        Exit Function
    End If

    If Left$(suffix, 8) = "Restore_" Then
        If shp.Type <> 8 Then Exit Function
        If shp.FormControlType <> 0 Then Exit Function
        If DailyLedgerActionMatches(shp, "RestoreDailyChangeRow") Then
            If IsNumeric(Mid$(suffix, 9)) Then IsOwnedDailyChangeLedgerShape = True
        Else
            Exit Function
        End If
        Exit Function
    End If

    If Left$(suffix, 7) = "Select_" Then
        If shp.Type <> 8 Then Exit Function
        If shp.FormControlType <> 1 Then Exit Function
        If IsNumeric(Mid$(suffix, 8)) Then IsOwnedDailyChangeLedgerShape = True
    End If
End Function

Public Sub RefreshDailyChangeLedgerView()
    Dim wsDaily As Worksheet, wsLedger As Worksheet
    Dim startRow As Long, lastLedgerRow As Long, ledgerRow As Long, displayRow As Long
    Dim previousStartRow As Long, previousEndRow As Long, previousDisplayRow As Long
    Dim lastDataCell As Range
    Dim shp As Shape, cb As Shape, btn As Shape
    Dim shapeIndex As Long
    Dim statusText As String, changeType As String

    On Error GoTo RenderError
    Set wsDaily = ThisWorkbook.Worksheets(DAILY_SHEET)
    Set wsLedger = ThisWorkbook.Worksheets(LEDGER_SHEET)

    lastLedgerRow = wsLedger.Cells(wsLedger.Rows.Count, 1).End(xlUp).Row
    ' An empty ledger is not sufficient authority to delete the existing view.
    ' Preserve the current panel and controls until ownership can be established.
    If lastLedgerRow < 2 Then Exit Sub

    For shapeIndex = wsDaily.Shapes.Count To 1 Step -1
        Set shp = wsDaily.Shapes(shapeIndex)
        If IsOwnedDailyChangeLedgerShape(shp) Then shp.Delete
    Next shapeIndex

    For ledgerRow = 2 To lastLedgerRow
        If IsNumeric(wsLedger.Cells(ledgerRow, 12).Value) Then
            previousDisplayRow = CLng(Val(CStr(wsLedger.Cells(ledgerRow, 12).Value)))
            If previousDisplayRow > 0 Then
                If previousStartRow = 0 Or previousDisplayRow < previousStartRow Then previousStartRow = previousDisplayRow
                If previousDisplayRow > previousEndRow Then previousEndRow = previousDisplayRow
            End If
        End If
    Next ledgerRow
    If previousStartRow > 0 Then
        previousStartRow = previousStartRow - 2
        If previousStartRow < 1 Then previousStartRow = 1
        previousEndRow = previousEndRow + 2
        If CStr(wsDaily.Cells(previousStartRow, 1).Value) = "Αλλαγές ημέρας" Then
            wsDaily.Range("A" & previousStartRow & ":G" & previousEndRow).ClearContents
            wsDaily.Range("A" & previousStartRow & ":G" & previousEndRow).Font.Italic = False
            wsDaily.Range("A" & previousStartRow & ":G" & previousEndRow).Font.Bold = False
            wsDaily.Range("A" & previousStartRow & ":G" & previousEndRow).Font.ColorIndex = xlAutomatic
            wsDaily.Range("A" & previousStartRow & ":G" & previousEndRow).Interior.Pattern = xlNone
        End If
    End If

    Set lastDataCell = wsDaily.Cells.Find(What:="*", After:=wsDaily.Cells(1, 1), _
                                         LookIn:=xlFormulas, LookAt:=xlPart, _
                                         SearchOrder:=xlByRows, SearchDirection:=xlPrevious, _
                                         MatchCase:=False)
    If lastDataCell Is Nothing Then
        startRow = 21
    Else
        startRow = lastDataCell.Row + 3
        If startRow < 21 Then startRow = 21
    End If

    wsDaily.Cells(startRow, 1).Value = "Αλλαγές ημέρας"
    With wsDaily.Range("A" & startRow & ":G" & startRow)
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
    End With
    wsDaily.Cells(startRow + 1, 1).Value = ChrW$(&H2713)
    wsDaily.Cells(startRow + 1, 2).Value = "Ασθενής / Θεραπευτής"
    wsDaily.Cells(startRow + 1, 3).Value = "Από"
    wsDaily.Cells(startRow + 1, 4).Value = "Προς"
    wsDaily.Cells(startRow + 1, 5).Value = "Αιτία"
    wsDaily.Cells(startRow + 1, 6).Value = "Κατάσταση"
    wsDaily.Cells(startRow + 1, 7).Value = "Ενέργεια"
    wsDaily.Range("A" & startRow + 1 & ":G" & startRow + 1).Font.Bold = True

    displayRow = startRow + 2
    For ledgerRow = 2 To lastLedgerRow
        If Len(Trim$(CStr(wsLedger.Cells(ledgerRow, 1).Value))) = 0 Then GoTo NextLedger
        statusText = UCase$(Trim$(CStr(wsLedger.Cells(ledgerRow, 10).Value)))
        changeType = LCase$(Trim$(CStr(wsLedger.Cells(ledgerRow, 3).Value)))
        wsDaily.Cells(displayRow, 2).Value = wsLedger.Cells(ledgerRow, 5).Value
        wsDaily.Cells(displayRow, 3).Value = wsLedger.Cells(ledgerRow, 6).Value
        wsDaily.Cells(displayRow, 4).Value = wsLedger.Cells(ledgerRow, 7).Value
        wsDaily.Cells(displayRow, 5).Value = GreekLedgerReason(CStr(wsLedger.Cells(ledgerRow, 8).Value))
        If statusText = STATUS_RESTORED Then
            wsDaily.Cells(displayRow, 6).Value = "Επαναφέρθηκε"
            wsDaily.Range("B" & displayRow & ":G" & displayRow).Font.Color = RGB(128, 128, 128)
            wsDaily.Range("B" & displayRow & ":G" & displayRow).Font.Italic = True
        Else
            wsDaily.Cells(displayRow, 6).Value = "Ενεργή αλλαγή"
            ' Reused panel rows must not inherit the previous RESTORED row's muted style.
            wsDaily.Range("B" & displayRow & ":G" & displayRow).Font.ColorIndex = xlAutomatic
            wsDaily.Range("B" & displayRow & ":G" & displayRow).Font.Italic = False
            If changeType = "patient_absence" Or changeType = "session_cancellation" Or changeType = "replacement" Then
                Set cb = wsDaily.Shapes.AddFormControl(1, wsDaily.Cells(displayRow, 1).Left + 4, wsDaily.Cells(displayRow, 1).Top + 2, 16, 16)
                cb.Name = SHAPE_PREFIX & "Select_" & CStr(ledgerRow)
                cb.TextFrame.Characters.Text = ""
                Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow, 7).Left + 2, wsDaily.Cells(displayRow, 7).Top + 1, wsDaily.Cells(displayRow, 7).Width - 4, wsDaily.Cells(displayRow, 7).Height - 2)
                btn.Name = SHAPE_PREFIX & "Restore_" & CStr(ledgerRow)
                btn.TextFrame.Characters.Text = "Επαναφορά"
                btn.OnAction = "RestoreDailyChangeRow"
            Else
                wsDaily.Cells(displayRow, 7).Value = "Επαναφορά σύντομα"
            End If
        End If
        wsLedger.Cells(ledgerRow, 12).Value2 = displayRow
        displayRow = displayRow + 1
NextLedger:
    Next ledgerRow

    Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow + 1, 2).Left, wsDaily.Cells(displayRow + 1, 2).Top, 170, 26)
    btn.Name = SHAPE_PREFIX & "RestoreSelected"
    btn.TextFrame.Characters.Text = "Επαναφορά επιλεγμένων"
    btn.OnAction = "RestoreSelectedDailyChanges"

    Set btn = wsDaily.Shapes.AddFormControl(0, wsDaily.Cells(displayRow + 1, 5).Left, wsDaily.Cells(displayRow + 1, 5).Top, 145, 26)
    btn.Name = SHAPE_PREFIX & "RestoreAll"
    btn.TextFrame.Characters.Text = "Επαναφορά όλων"
    btn.OnAction = "RestoreAllDailyChanges"

    wsDaily.Columns("A").ColumnWidth = 8
    wsDaily.Columns("B").ColumnWidth = 28
    wsDaily.Columns("C:D").ColumnWidth = 24
    wsDaily.Columns("E").ColumnWidth = 30
    wsDaily.Columns("F").ColumnWidth = 18
    wsDaily.Columns("G").ColumnWidth = 21
    Exit Sub
RenderError:
    MsgBox "Δεν ήταν δυνατή η εμφάνιση της λίστας αλλαγών: " & Err.Description, vbExclamation, "Αλλαγές ημέρας"
End Sub

Public Sub RestoreDailyChangeRow()
    Dim callerName As String, ledgerRow As Long, changeId As String
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(LEDGER_SHEET)
    callerName = CStr(Application.Caller)
    ledgerRow = CLng(Mid$(callerName, InStrRev(callerName, "_") + 1))
    If UCase$(Trim$(CStr(ws.Cells(ledgerRow, 10).Value))) <> STATUS_ACTIVE Then Exit Sub
    changeId = Trim$(CStr(ws.Cells(ledgerRow, 1).Value))
    If Len(changeId) = 0 Then Exit Sub
    RunDailyChangeRestore " --change-id " & QuoteArg(changeId)
End Sub

Public Sub RestoreSelectedDailyChanges()
    Dim wsDaily As Worksheet, wsLedger As Worksheet, shp As Shape
    Dim ledgerRow As Long, changeId As String, args As String, selectedCount As Long
    Set wsDaily = ThisWorkbook.Worksheets(DAILY_SHEET)
    Set wsLedger = ThisWorkbook.Worksheets(LEDGER_SHEET)
    For Each shp In wsDaily.Shapes
        If Left$(shp.Name, Len(SHAPE_PREFIX & "Select_")) = SHAPE_PREFIX & "Select_" Then
            If shp.ControlFormat.Value = 1 Then
                ledgerRow = CLng(Mid$(shp.Name, Len(SHAPE_PREFIX & "Select_") + 1))
                If UCase$(Trim$(CStr(wsLedger.Cells(ledgerRow, 10).Value))) = STATUS_ACTIVE Then
                    changeId = Trim$(CStr(wsLedger.Cells(ledgerRow, 1).Value))
                    If Len(changeId) > 0 Then args = args & " --change-id " & QuoteArg(changeId): selectedCount = selectedCount + 1
                End If
            End If
        End If
    Next shp
    If selectedCount = 0 Then
        MsgBox "Δεν επιλέχθηκε ενεργή αλλαγή για επαναφορά.", vbInformation, "Επαναφορά επιλεγμένων"
        Exit Sub
    End If
    RunDailyChangeRestore args
End Sub

Public Sub RestoreAllDailyChanges()
    Dim ws As Worksheet, lastRow As Long, row As Long, changeType As String, args As String, count As Long
    If MsgBox("Να επαναφερθούν όλες οι διαθέσιμες ενεργές αλλαγές της ημέρας;", vbYesNo + vbQuestion, "Επαναφορά όλων") <> vbYes Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(LEDGER_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For row = 2 To lastRow
        changeType = LCase$(Trim$(CStr(ws.Cells(row, 3).Value)))
        If UCase$(Trim$(CStr(ws.Cells(row, 10).Value))) = STATUS_ACTIVE And _
           (changeType = "patient_absence" Or changeType = "session_cancellation" Or changeType = "replacement") Then
            args = args & " --change-id " & QuoteArg(Trim$(CStr(ws.Cells(row, 1).Value)))
            count = count + 1
        End If
    Next row
    If count = 0 Then
        MsgBox "Δεν υπάρχουν διαθέσιμες ενεργές αλλαγές για επαναφορά.", vbInformation, "Επαναφορά όλων"
        Exit Sub
    End If
    RunDailyChangeRestore args
End Sub

Private Function RunDailyChangeRestore(ByVal changeArgs As String) As Boolean
    Dim scriptPath As String, payloadPath As String, responsePath As String, commandLine As String
    Dim responseText As String, exitCode As Long
    On Error GoTo Failed
    ' No Restore button/COM caller may bypass the disabled journal transaction.
    ' Check BEFORE the first Save, payload preparation, or workbook mutation.
    If Not DailyInputJournalApplyEnabled() Then
        MsgBox "Η επαναφορά παραμένει κλειδωμένη μέχρι να ολοκληρωθεί και να επαληθευτεί ο μηχανισμός συναλλαγών." & vbCrLf & _
               "Δεν έγιναν αλλαγές σε ασθενείς ή θεραπείες.", _
               vbExclamation, "Επαναφορά"
        Exit Function
    End If
    If ThisWorkbook.ReadOnly Then Err.Raise vbObjectError + 2820, , "Το αρχείο είναι μόνο για ανάγνωση."
    scriptPath = ResolveDailyChangeRestoreScript()
    If Len(scriptPath) = 0 Then Err.Raise vbObjectError + 2821, , "Δεν βρέθηκε το εργαλείο επαναφοράς."
    ThisWorkbook.Save
    payloadPath = Environ$("TEMP") & "\eka_daily_restore_payload_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".tsv"
    responsePath = Environ$("TEMP") & "\eka_daily_restore_response_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".json"
    commandLine = QuoteArg("python") & " " & QuoteArg(scriptPath) & " --input " & QuoteArg(ThisWorkbook.FullName) & " --payload " & QuoteArg(payloadPath) & " --response " & QuoteArg(responsePath) & changeArgs
    Application.StatusBar = "Προετοιμασία επαναφοράς..."
    exitCode = CreateObject("WScript.Shell").Run(commandLine, 0, True)
    Application.StatusBar = False
    If Dir$(responsePath) <> "" Then responseText = ReadUtf8Text(responsePath)
    If exitCode <> 0 Or InStr(1, responseText, Chr$(34) & "ok" & Chr$(34) & ": false", vbTextCompare) > 0 Or Dir$(payloadPath) = "" Then
        Err.Raise vbObjectError + 2822, , "Η προετοιμασία επαναφοράς απέτυχε."
    End If
    If Not ApplyDailyChangeRestorePayload(payloadPath) Then GoTo CleanUp
    RefreshDailyChangeLedgerView
    MsgBox "Η επαναφορά ολοκληρώθηκε επιτυχώς.", vbInformation, "Επαναφορά"
    RunDailyChangeRestore = True
CleanUp:
    Application.StatusBar = False
    On Error Resume Next
    If Len(payloadPath) > 0 And Dir$(payloadPath) <> "" Then Kill payloadPath
    If Len(responsePath) > 0 And Dir$(responsePath) <> "" Then Kill responsePath
    On Error GoTo 0
    Exit Function
Failed:
    Application.StatusBar = False
    WriteRestoreDiagnostic Err.Number, Err.Description, "restore action"
    MsgBox "Η επαναφορά απέτυχε: " & Err.Description, vbCritical, "Επαναφορά"
    Resume CleanUp
End Function

Private Function ApplyDailyChangeRestorePayload(ByVal payloadPath As String) As Boolean
    Dim text As String, lines As Variant, parts As Variant, i As Long, patchLines As String
    Dim rollbackPath As String, patchPath As String
    Dim changeId As String
    Dim previousEvents As Boolean, previousScreenUpdating As Boolean
    Dim failureNumber As Long, failureMessage As String
    On Error GoTo Failed
    ' Guard the private payload executor separately from the Restore UI.
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    previousEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    text = ReadUtf8Text(payloadPath)
    lines = Split(Replace(text, vbCrLf, vbLf), vbLf)

    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo PreflightNext
        parts = Split(CStr(lines(i)), vbTab)
        Select Case CStr(parts(0))
            Case "SOURCE_CLEAR"
                If UBound(parts) <> 4 Then Err.Raise vbObjectError + 2830, , "Invalid SOURCE_CLEAR payload"
                If PayloadValue(parts(1)) <> INPUT_SHEET Or PayloadValue(parts(3)) <> "A" Or PayloadValue(parts(4)) <> "E" Then Err.Raise vbObjectError + 2831, , "Invalid DAILY_INPUT restore scope"
                If Not IsNumeric(PayloadValue(parts(2))) Then Err.Raise vbObjectError + 2832, , "Invalid DAILY_INPUT source row"
            Case "RESTORE_CHANGE"
                If UBound(parts) <> 1 Or Not ActiveLedgerChangeExists(PayloadValue(parts(1))) Then Err.Raise vbObjectError + 2833, , "Inactive or unknown ledger restore id"
            Case "PATCH"
                If UBound(parts) <> 12 Then Err.Raise vbObjectError + 2834, , "Invalid PATCH restore payload"
            Case Else
                Err.Raise vbObjectError + 2835, , "Unknown restore payload row"
        End Select
PreflightNext:
    Next i

    previousEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    rollbackPath = Environ$("TEMP") & "\eka_daily_restore_rollback_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".xlsm"
    ThisWorkbook.SaveCopyAs rollbackPath

    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo SourceNext
        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) = "SOURCE_CLEAR" Then
            With ThisWorkbook.Worksheets(INPUT_SHEET)
                .Range(PayloadValue(parts(3)) & CLng(PayloadValue(parts(2))) & ":" & PayloadValue(parts(4)) & CLng(PayloadValue(parts(2)))).ClearContents
            End With
        End If
SourceNext:
    Next i

    patchPath = Environ$("TEMP") & "\eka_daily_restore_patches_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Timer * 100) & ".tsv"
    For i = LBound(lines) To UBound(lines)
        If Left$(CStr(lines(i)), 6) = "PATCH" & vbTab Then patchLines = patchLines & CStr(lines(i)) & vbCrLf
    Next i
    WriteUtf8Text patchPath, patchLines
    If Len(patchLines) > 0 Then
        If Not ApplyValidatedDailyInputPayload(patchPath) Then Err.Raise vbObjectError + 2836, , "Restore patch apply failed"
    End If

    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo MarkNext
        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) = "RESTORE_CHANGE" Then
            changeId = PayloadValue(parts(1))
            MarkLedgerChangeRestored changeId
        End If
MarkNext:
    Next i
    ThisWorkbook.Save
    ApplyDailyChangeRestorePayload = True
    GoTo CleanUp

Failed:
    failureNumber = Err.Number
    failureMessage = Err.Description
    ' Leave the active VBA error handler before trying rollback.
    Resume RollbackAttempt

RollbackAttempt:
    On Error Resume Next
    WriteRestoreDiagnostic failureNumber, failureMessage, "apply restore payload"
    On Error GoTo RollbackFailed
    If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> "" Then
        RestoreDailyChangeTransaction rollbackPath
        ThisWorkbook.Save
    End If
    GoTo RollbackUnverified

RollbackFailed:
    ' Never swallow a failed restore or assume Save proves full recovery.
    Resume RollbackUnverified

RollbackUnverified:
    MsgBox "Η επαναφορά απέτυχε." & vbCrLf & _
           "Δεν έχει επαληθευτεί η επαναφορά της προηγούμενης κατάστασης." & vbCrLf & _
           "Μην συνεχίσετε καταχωρίσεις. Επικοινωνήστε με τον διαχειριστή.", _
           vbCritical, "Επαναφορά"
    GoTo CleanUp

CleanUp:
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
    On Error Resume Next
    If Len(patchPath) > 0 And Dir$(patchPath) <> "" Then Kill patchPath
    ' The rollback copy is evidence, not garbage, after any failed restore.
    If ApplyDailyChangeRestorePayload Then
        If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> "" Then Kill rollbackPath
    End If
    On Error GoTo 0
End Function

Private Function ActiveLedgerChangeExists(ByVal changeId As String) As Boolean
    Dim ws As Worksheet, lastRow As Long, row As Long
    Set ws = ThisWorkbook.Worksheets(LEDGER_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For row = 2 To lastRow
        If Trim$(CStr(ws.Cells(row, 1).Value)) = changeId And UCase$(Trim$(CStr(ws.Cells(row, 10).Value))) = STATUS_ACTIVE Then ActiveLedgerChangeExists = True: Exit Function
    Next row
End Function

Private Sub MarkLedgerChangeRestored(ByVal changeId As String)
    Dim ws As Worksheet, lastRow As Long, row As Long
    Set ws = ThisWorkbook.Worksheets(LEDGER_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For row = 2 To lastRow
        If Trim$(CStr(ws.Cells(row, 1).Value)) = changeId And UCase$(Trim$(CStr(ws.Cells(row, 10).Value))) = STATUS_ACTIVE Then
            ws.Cells(row, 10).Value2 = STATUS_RESTORED
            ws.Cells(row, 11).Value = Now
            Exit Sub
        End If
    Next row
    Err.Raise vbObjectError + 2840, , "Ledger change not found during restore"
End Sub

Public Sub RestoreDailyChangeLedgerFromRollback(ByVal rollbackPath As String)
    ' Externally callable recovery helper must not mutate sheets while locked.
    If Not DailyInputJournalApplyEnabled() Then Err.Raise vbObjectError + 2841, , "Journal transaction unavailable"
    RestoreOneSheetFromRollback rollbackPath, LEDGER_SHEET
End Sub

Private Sub RestoreDailyChangeTransaction(ByVal rollbackPath As String)
    RestoreOneSheetFromRollback rollbackPath, INPUT_SHEET
    RestoreOneSheetFromRollback rollbackPath, LEDGER_SHEET
    RestoreOneSheetFromRollback rollbackPath, "THERAPIST_DAILY"
    RestoreOneSheetFromRollback rollbackPath, "MASTER_SCHEDULE"
End Sub

Private Sub RestoreOneSheetFromRollback(ByVal rollbackPath As String, ByVal sheetName As String)
    Dim rollbackBook As Workbook, sourceSheet As Worksheet, targetSheet As Worksheet
    Dim previousAlerts As Boolean
    previousAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Set rollbackBook = Application.Workbooks.Open(Filename:=rollbackPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Set sourceSheet = rollbackBook.Worksheets(sheetName)
    Set targetSheet = ThisWorkbook.Worksheets(sheetName)
    targetSheet.Cells.Clear
    sourceSheet.UsedRange.Copy Destination:=targetSheet.Range(sourceSheet.UsedRange.Address)
    Application.CutCopyMode = False
    rollbackBook.Close SaveChanges:=False
    Application.DisplayAlerts = previousAlerts
End Sub

Private Function GreekLedgerReason(ByVal reasonText As String) As String
    Select Case LCase$(Trim$(reasonText))
        Case "", "temporary replacement", "daily_input therapist absence", "daily input therapist absence"
            GreekLedgerReason = "Απουσία θεραπευτή"
        Case Else
            GreekLedgerReason = reasonText
    End Select
End Function

Private Function ResolveDailyChangeRestoreScript() As String
    Dim candidate As String
    candidate = ThisWorkbook.Path & "\Python\tools\prepare_daily_change_restore_in_place.py"
    If Dir$(candidate) <> "" Then ResolveDailyChangeRestoreScript = candidate: Exit Function
    candidate = ThisWorkbook.Path & "\..\..\Python\tools\prepare_daily_change_restore_in_place.py"
    If Dir$(candidate) <> "" Then ResolveDailyChangeRestoreScript = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(candidate)
End Function

Private Sub WriteRestoreDiagnostic(ByVal errorNumber As Long, ByVal errorText As String, ByVal phase As String)
    Dim filePath As String, handle As Integer
    filePath = Environ$("TEMP") & "\eka_daily_restore_last_error.log"
    handle = FreeFile
    Open filePath For Output As #handle
    Print #handle, "timestamp=" & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Print #handle, "phase=" & phase
    Print #handle, "error_number=" & CStr(errorNumber)
    Print #handle, "error=" & errorText
    Close #handle
End Sub

Private Function PayloadValue(ByVal raw As String) As String
    Dim i As Long, ch As String, result As String, escaped As Boolean
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If escaped Then
            Select Case ch
                Case "t": result = result & vbTab
                Case "r": result = result & vbCr
                Case "n": result = result & vbLf
                Case "\": result = result & "\"
                Case Else: result = result & ch
            End Select
            escaped = False
        ElseIf ch = "\" Then
            escaped = True
        Else
            result = result & ch
        End If
    Next i
    If escaped Then result = result & "\"
    PayloadValue = result
End Function

Private Function ReadUtf8Text(ByVal filePath As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadUtf8Text = stream.ReadText
    stream.Close
End Function

Private Sub WriteUtf8Text(ByVal filePath As String, ByVal text As String)
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.SaveToFile filePath, 2
    stream.Close
End Sub

Private Function QuoteArg(ByVal value As String) As String
    QuoteArg = Chr$(34) & Replace(value, Chr$(34), Chr$(34) & Chr$(34)) & Chr$(34)
End Function
'''


def _remove_component_if_present(vbproject, name: str) -> None:
    try:
        component = vbproject.VBComponents(name)
    except Exception:
        return
    vbproject.VBComponents.Remove(component)


def _replace_all(component, code: str) -> None:
    module = component.CodeModule
    count = int(module.CountOfLines)
    if count:
        module.DeleteLines(1, count)
    module.AddFromString(code)


def patch_daily_input_for_ledger(code: str) -> str:
    normalized = code.replace("\r\n", "\n").replace("\r", "\n")
    old_preflight = '''        parts = Split(CStr(lines(i)), vbTab)
        If UBound(parts) <> 12 Or CStr(parts(0)) <> "PATCH" Then Err.Raise vbObjectError + 2301, , "Invalid DAILY_INPUT payload"
        currentPatchIndex = patchCount + 1
        currentSheet = PayloadValue(parts(1))
        currentCell = PayloadValue(parts(2))
        ValidatePatchTarget parts
        patchCount = patchCount + 1'''
    new_preflight = '''        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) = "CHANGE" Then
            ValidateDailyChangePayload parts
        ElseIf CStr(parts(0)) = "PATCH" Then
            If UBound(parts) <> 12 Then Err.Raise vbObjectError + 2301, , "Invalid DAILY_INPUT patch payload"
            currentPatchIndex = patchCount + 1
            currentSheet = PayloadValue(parts(1))
            currentCell = PayloadValue(parts(2))
            ValidatePatchTarget parts
            patchCount = patchCount + 1
        Else
            Err.Raise vbObjectError + 2301, , "Invalid DAILY_INPUT payload"
        End If'''
    if old_preflight not in normalized:
        raise RuntimeError("DAILY_INPUT ledger preflight marker not found")
    normalized = normalized.replace(old_preflight, new_preflight, 1)

    old_apply = '''        parts = Split(CStr(lines(i)), vbTab)
        currentPatchIndex = currentPatchIndex + 1
        currentSheet = PayloadValue(parts(1))
        currentCell = PayloadValue(parts(2))
        currentPhase = "apply patch"
        ApplyPatch parts
        currentPhase = "verify patch"
        If Not VerifyPatch(parts) Then Err.Raise vbObjectError + 2303, , "DAILY_INPUT read-back mismatch"'''
    new_apply = '''        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) = "CHANGE" Then
            currentPhase = "record daily change"
            PersistDailyChangePayload parts
        Else
            currentPatchIndex = currentPatchIndex + 1
            currentSheet = PayloadValue(parts(1))
            currentCell = PayloadValue(parts(2))
            currentPhase = "apply patch"
            ApplyPatch parts
            currentPhase = "verify patch"
            If Not VerifyPatch(parts) Then Err.Raise vbObjectError + 2303, , "DAILY_INPUT read-back mismatch"
        End If'''
    if old_apply not in normalized:
        raise RuntimeError("DAILY_INPUT ledger apply marker not found")
    normalized = normalized.replace(old_apply, new_apply, 1)

    rollback_marker = '''        parts = Split(CStr(lines(i)), vbTab)
        sheetName = PayloadValue(parts(1))'''
    rollback_replacement = '''        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) <> "PATCH" Then GoTo RestoreNext
        sheetName = PayloadValue(parts(1))'''
    if rollback_marker not in normalized:
        raise RuntimeError("DAILY_INPUT rollback marker not found")
    normalized = normalized.replace(rollback_marker, rollback_replacement, 1)

    error_marker = '''    If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> "" Then
        RestorePatchesFromRollback rollbackPath, lines
        ThisWorkbook.Save
    End If'''
    error_replacement = '''    If Len(rollbackPath) > 0 And Dir$(rollbackPath) <> "" Then
        RestorePatchesFromRollback rollbackPath, lines
        RestoreDailyChangeLedgerFromRollback rollbackPath
        ThisWorkbook.Save
    End If'''
    if error_marker not in normalized:
        raise RuntimeError("DAILY_INPUT ledger rollback integration marker not found")
    normalized = normalized.replace(error_marker, error_replacement, 1)

    normalized_refresh_marker = '''    ApplyMasterView
    NormalizeMasterPatientStatusPresentation master
    RefreshOperationalViews = True'''
    normalized_refresh_replacement = '''    ApplyMasterView
    NormalizeMasterPatientStatusPresentation master
    RefreshDailyChangeLedgerView
    RefreshOperationalViews = True'''
    base_refresh_marker = '''    ApplyMasterView
    RefreshOperationalViews = True'''
    base_refresh_replacement = '''    ApplyMasterView
    RefreshDailyChangeLedgerView
    RefreshOperationalViews = True'''
    if normalized_refresh_marker in normalized:
        return normalized.replace(normalized_refresh_marker, normalized_refresh_replacement, 1)
    if base_refresh_marker in normalized:
        return normalized.replace(base_refresh_marker, base_refresh_replacement, 1)
    raise RuntimeError("DAILY_INPUT ledger refresh marker not found")


class DailyChangeLedgerProvisionError(RuntimeError):
    """Unsafe native ledger provisioning; the existing history is left intact."""


def ensure_daily_change_ledger_sheet(workbook) -> None:
    """Provision a missing ledger without EVER clearing an existing ledger.

    This is an installer-side structural guard, not historical data migration.
    An existing sheet with noncanonical headers or visibility is rejected
    before any mutation. Reinstalling VBA must preserve all recorded facts,
    restored statuses, ledger display rows, and formatting byte-for-byte.
    A disconnected COM worksheet lookup must not masquerade as a missing sheet.
    """
    try:
        count = int(workbook.Worksheets.Count)
        if count < 1:
            raise DailyChangeLedgerProvisionError("Workbook has no worksheets")
        existing = None
        for index in range(1, count + 1):
            candidate = workbook.Worksheets(index)
            if str(candidate.Name) == LEDGER_SHEET:
                existing = candidate
                break
        if existing is not None:
            if int(existing.Visible) != 2:  # xlSheetVeryHidden
                raise DailyChangeLedgerProvisionError("Existing ledger is not veryHidden")
            for col, expected_header in enumerate(HEADERS, start=1):
                cell = existing.Cells(1, col)
                if bool(cell.HasFormula) or cell.Value2 != expected_header:
                    raise DailyChangeLedgerProvisionError(
                        "Existing ledger header schema is incompatible"
                    )
            # Deliberately no .Clear, .Value2 write, .Visible assignment or Save.
            return

        if bool(workbook.ReadOnly):
            raise DailyChangeLedgerProvisionError("Cannot provision a read-only workbook")
        ws = workbook.Worksheets.Add(After=workbook.Worksheets(count))
        ws.Name = LEDGER_SHEET
        for col, header in enumerate(HEADERS, start=1):
            ws.Cells(1, col).Value2 = header
        ws.Visible = 2  # xlSheetVeryHidden
        if (str(ws.Name) != LEDGER_SHEET or int(ws.Visible) != 2
                or any(ws.Cells(1, col).Value2 != header
                       for col, header in enumerate(HEADERS, start=1))):
            raise DailyChangeLedgerProvisionError("New ledger schema readback failed")
        # The owning installer manages workbook Save/rollback, never this helper.
    except DailyChangeLedgerProvisionError:
        raise
    except Exception:
        raise DailyChangeLedgerProvisionError(
            "Native ledger provisioning failed; do not save this workbook"
        ) from None


def install_daily_change_ledger(vbproject, workbook) -> None:
    # Resolve and validate the exact VBA patch BEFORE changing a worksheet
    # or replacing a module. Missing/changed markers are a safety stop.
    from rehab_excel.daily_restore_in_session_vba import (
        build_in_session_modern_ledger_vba,
    )

    daily = vbproject.VBComponents("modDailyInputAction")
    current = str(daily.CodeModule.Lines(1, int(daily.CodeModule.CountOfLines)))
    patched_daily = patch_daily_input_for_ledger(current)
    effective_vba = build_in_session_modern_ledger_vba(VBA_CODE)
    ensure_daily_change_ledger_sheet(workbook)
    _remove_component_if_present(vbproject, MODULE_NAME)
    module = vbproject.VBComponents.Add(1)
    module.Name = MODULE_NAME
    module.CodeModule.AddFromString(effective_vba)
    _replace_all(daily, patched_daily)