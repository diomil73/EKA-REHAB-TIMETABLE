"""Nonpersisting initial H10 CHANGE + PATCH stage for the modern A:L ledger.

Integrated only into the detached, locked routing candidate. No Save, no
authorization, no operational success. The parent must verify saved input,
ledger and projections independently and recover the entire operation on error.
"""
OWNED_INITIAL_STAGE_VBA = r'''Private Function OwnedLedgerDateKey(ByVal raw As Variant) As String
    Dim text As String, parsed As Date
    If IsError(raw) Or IsNull(raw) Or IsEmpty(raw) Then Exit Function
    If VarType(raw) = vbString Then
        text = Trim$(CStr(raw))
        If text Like "##/##/####" Then text = Right$(text, 4) & "-" & Mid$(text, 4, 2) & "-" & Left$(text, 2)
        If Len(text) <> 10 Or Mid$(text, 5, 1) <> "-" Or Mid$(text, 8, 1) <> "-" Then Exit Function
        If Not (Left$(text, 4) Like "####" And Mid$(text, 6, 2) Like "##" And Right$(text, 2) Like "##") Then Exit Function
        parsed = DateSerial(CInt(Left$(text, 4)), CInt(Mid$(text, 6, 2)), CInt(Right$(text, 2)))
        If Format$(parsed, "yyyy-mm-dd") <> text Then Exit Function
    ElseIf IsDate(raw) Then
        parsed = CDate(raw)
    ElseIf IsNumeric(raw) Then
        parsed = CDate(CDbl(raw))
    Else
        Exit Function
    End If
    OwnedLedgerDateKey = Format$(parsed, "yyyy-mm-dd")
End Function

Private Function StageDailyInputAndLedgerOwned(ByVal payloadPath As String) As Boolean
    Dim rawText As String, lines As Variant, parts As Variant, headers As Variant
    Dim ws As Worksheet, seenChanges As Object, existing As Object, seenPatches As Object
    Dim serviceDate As String, recordId As String, kind As String, targetKey As String
    Dim i As Long, col As Long, row As Long, lastRow As Long, patchCount As Long
    Dim previousEvents As Boolean, previousScreen As Boolean, unlocked As Boolean
    Dim sourceRow As String, target As Range

    If Not H10OwnedStageIsActive() Then Exit Function
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If ThisWorkbook.ReadOnly Then Exit Function
    previousEvents = Application.EnableEvents
    previousScreen = Application.ScreenUpdating
    On Error GoTo Failed

    Set ws = ThisWorkbook.Worksheets("DAILY_CHANGE_LEDGER")
    If ws.Visible <> xlSheetVeryHidden Or Not ws.ProtectContents Then GoTo Failed
    headers = Split("ChangeID|Date|ChangeType|SubjectID|Subject|FromText|ToText|Reason|SourceRow|Status|RestoredAt|DisplayRow", "|")
    For col = 1 To 12
        If ws.Cells(1, col).HasFormula Or CStr(ws.Cells(1, col).Value2) <> headers(col - 1) Then GoTo Failed
    Next col
    If Len(CStr(ws.Cells(1, 13).Value2)) <> 0 Then GoTo Failed
    serviceDate = OwnedLedgerDateKey(ThisWorkbook.Worksheets("DAILY_INPUT").Range("B2").Value)
    If Len(serviceDate) = 0 Then GoTo Failed

    Set seenChanges = CreateObject("Scripting.Dictionary")
    Set existing = CreateObject("Scripting.Dictionary")
    Set seenPatches = CreateObject("Scripting.Dictionary")
    seenChanges.CompareMode = vbBinaryCompare
    existing.CompareMode = vbBinaryCompare
    seenPatches.CompareMode = vbTextCompare
    lastRow = 1
    For col = 1 To 12
        row = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
        If row > lastRow Then lastRow = row
    Next col
    For row = 2 To lastRow
        recordId = CStr(ws.Cells(row, 1).Value2)
        If Len(Trim$(recordId)) = 0 Or existing.Exists(recordId) Then GoTo Failed
        For col = 1 To 11
            If ws.Cells(row, col).HasFormula Or IsError(ws.Cells(row, col).Value2) Then GoTo Failed
        Next col
        If Len(OwnedLedgerDateKey(ws.Cells(row, 2).Value)) = 0 Then GoTo Failed
        If CStr(ws.Cells(row, 10).Value2) <> "ACTIVE" And CStr(ws.Cells(row, 10).Value2) <> "RESTORED" Then GoTo Failed
        existing.Add recordId, row
    Next row

    rawText = ReadUtf8Text(payloadPath)
    lines = Split(Replace(rawText, vbCr, ""), vbLf)
    ' Validate the entire mixed payload and existing relevant history before writing.
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo PreflightNext
        parts = Split(CStr(lines(i)), vbTab)
        Select Case CStr(parts(0))
            Case "CHANGE"
                If UBound(parts) <> 9 Then GoTo Failed
                ValidateDailyChangePayload parts
                recordId = PayloadValue(parts(1))
                If Len(Trim$(recordId)) = 0 Or seenChanges.Exists(recordId) Then GoTo Failed
                If PayloadValue(parts(2)) <> serviceDate Then GoTo Failed
                kind = PayloadValue(parts(3))
                If kind <> "patient_absence" And kind <> "session_cancellation" And kind <> "therapist_absence" Then GoTo Failed
                For col = 4 To 8
                    If Len(Trim$(PayloadValue(parts(col)))) = 0 Then GoTo Failed
                Next col
                sourceRow = PayloadValue(parts(9))
                If Len(sourceRow) = 0 Or sourceRow Like "*[!0-9]*" Then GoTo Failed
                If CLng(sourceRow) < 7 Or CLng(sourceRow) > ThisWorkbook.Worksheets("DAILY_INPUT").Rows.Count Then GoTo Failed
                If existing.Exists(recordId) Then
                    row = CLng(existing(recordId))
                    If CStr(ws.Cells(row, 10).Value2) <> "ACTIVE" Then GoTo Failed
                    If OwnedLedgerDateKey(ws.Cells(row, 2).Value) <> serviceDate Then GoTo Failed
                    For col = 3 To 9
                        If CStr(ws.Cells(row, col).Value2) <> PayloadValue(parts(col)) Then GoTo Failed
                    Next col
                End If
                seenChanges.Add recordId, True
            Case "PATCH"
                If UBound(parts) <> 12 Then GoTo Failed
                ValidatePatchTarget parts
                Set target = ThisWorkbook.Worksheets(PayloadValue(parts(1))).Range(PayloadValue(parts(2)))
                If target.CountLarge <> 1 Then GoTo Failed
                If target.Worksheet.Name = "DAILY_CHANGE_LEDGER" Or target.Worksheet.Name = "DAILY_INPUT_JOURNAL" Then GoTo Failed
                kind = LCase$(PayloadValue(parts(3)))
                If kind <> "value" And kind <> "clear" And kind <> "presentation" Then GoTo Failed
                targetKey = target.Worksheet.Name & "!" & target.Address
                If seenPatches.Exists(targetKey) Then GoTo Failed
                seenPatches.Add targetKey, True
                patchCount = patchCount + 1
            Case Else
                GoTo Failed
        End Select
PreflightNext:
    Next i
    If seenChanges.Count = 0 Or patchCount = 0 Then GoTo Failed
    For row = 2 To lastRow
        If OwnedLedgerDateKey(ws.Cells(row, 2).Value) = serviceDate And CStr(ws.Cells(row, 10).Value2) = "ACTIVE" Then
            If Not seenChanges.Exists(CStr(ws.Cells(row, 1).Value2)) Then GoTo Failed
        End If
    Next row

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ws.Unprotect
    unlocked = Not ws.ProtectContents
    If Not unlocked Then GoTo Failed
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo LedgerNext
        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) = "CHANGE" Then
            recordId = PayloadValue(parts(1))
            If Not existing.Exists(recordId) Then
                lastRow = lastRow + 1
                ws.Range(ws.Cells(lastRow, 1), ws.Cells(lastRow, 8)).NumberFormat = "@"
                For col = 1 To 8
                    ws.Cells(lastRow, col).Value2 = PayloadValue(parts(col))
                    If ws.Cells(lastRow, col).HasFormula Then GoTo Failed
                    If CStr(ws.Cells(lastRow, col).Value2) <> PayloadValue(parts(col)) Then GoTo Failed
                Next col
                ws.Cells(lastRow, 9).Value2 = CLng(PayloadValue(parts(9)))
                ws.Cells(lastRow, 10).Value2 = "ACTIVE"
                If CStr(ws.Cells(lastRow, 9).Value2) <> PayloadValue(parts(9)) Or CStr(ws.Cells(lastRow, 10).Value2) <> "ACTIVE" Then GoTo Failed
            End If
        End If
LedgerNext:
    Next i
    ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    If Not ws.ProtectContents Then GoTo Failed
    unlocked = False
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo PatchNext
        parts = Split(CStr(lines(i)), vbTab)
        If CStr(parts(0)) = "PATCH" Then
            ApplyPatch parts
            If Not VerifyPatch(parts) Then GoTo Failed
        End If
PatchNext:
    Next i
    StageDailyInputAndLedgerOwned = True
    GoTo Finish

Failed:
    StageDailyInputAndLedgerOwned = False
Finish:
    On Error Resume Next
    If unlocked Then ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    Application.EnableEvents = previousEvents
    Application.ScreenUpdating = previousScreen
    On Error GoTo 0
End Function
'''
