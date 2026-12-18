"""Detached in-memory replacement facts/suspensions staging VBA candidate.

Not installed in H10. This candidate stages facts and suspensions, and
returns a projection patch payload path to the *outer* owner. The outer owner
must invoke and verify its own in-memory patch stage and independently recover
the whole workbook on failure. It is not a standalone executable operation.
"""

OWNED_REPLACEMENT_STAGE_PROCEDURE = "StageReplacementPayloadOwned"

OWNED_REPLACEMENT_STAGE_VBA = r'''Private Function StageReplacementPayloadOwned( _
    ByVal payloadPath As String, _
    ByVal applyFinalPatches As Boolean, _
    ByRef patchPath As String) As Boolean

    Dim rawText As String, lines As Variant, parts As Variant
    Dim replacementLines As Collection, suspensionLines As Collection, patchLines As Collection
    Dim suspensionRows As Collection
    Dim factCreated As Boolean, factStartRow As Long, factRows As Long
    Dim previousEvents As Boolean, previousScreenUpdating As Boolean
    Dim i As Long

    ' Parent-owned durable transaction only. Caller handles all recovery.
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If ThisWorkbook.ReadOnly Then Exit Function

    previousEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    On Error GoTo StageError

    rawText = ReadUtf8Text(payloadPath)
    lines = Split(Replace(rawText, vbCr, ""), vbLf)
    Set replacementLines = New Collection
    Set suspensionLines = New Collection
    Set patchLines = New Collection
    Set suspensionRows = New Collection
    patchPath = ""

    ' Reject unknown or malformed records before writing any replacement fact.
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo PreflightNext
        parts = Split(CStr(lines(i)), vbTab)
        Select Case CStr(parts(0))
            Case "REPLACEMENT"
                If UBound(parts) <> 10 Then _
                    Err.Raise vbObjectError + 2501, , "Invalid replacement payload"
                replacementLines.Add CStr(lines(i))
            Case "SUSPENSION"
                If UBound(parts) <> 6 Then _
                    Err.Raise vbObjectError + 2502, , "Invalid suspension payload"
                suspensionLines.Add CStr(lines(i))
            Case "PATCH"
                If UBound(parts) <> 12 Then _
                    Err.Raise vbObjectError + 2503, , "Invalid patch payload"
                patchLines.Add CStr(lines(i))
            Case Else
                Err.Raise vbObjectError + 2504, , "Unsupported replacement row"
        End Select
PreflightNext:
    Next i

    If replacementLines.Count + suspensionLines.Count + patchLines.Count = 0 Then _
        Err.Raise vbObjectError + 2505, , "Empty replacement payload"
    If applyFinalPatches And patchLines.Count = 0 Then _
        Err.Raise vbObjectError + 2512, , "Resolved payload has no projection patches"

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    If replacementLines.Count > 0 Then
        If Not PersistReplacementFacts(replacementLines, factCreated, factStartRow, factRows) Then _
            Err.Raise vbObjectError + 2510, , "Replacement fact stage failed"
    End If
    If suspensionLines.Count > 0 Then
        If Not PersistSuspensions(suspensionLines, suspensionRows) Then _
            Err.Raise vbObjectError + 2511, , "Replacement suspension stage failed"
    End If
    If applyFinalPatches Then patchPath = WritePatchPayload(patchLines)

    StageReplacementPayloadOwned = True
    GoTo StageExit

StageError:
    ' No nested rollback, no Save, no unsupported success declaration.
    ' The parent must durably append FAILED then verify whole-workbook recovery.
    StageReplacementPayloadOwned = False
    Resume StageExit

StageExit:
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
End Function
'''
