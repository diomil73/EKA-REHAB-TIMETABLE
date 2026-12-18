"""Detached candidate VBA stage: patch mutation only, no durable ownership.

This code is NOT installed in H10 and cannot enable Apply. The eventual parent
single-operation VBA coordinator must own durable PREPARED checkpoint, Save,
business evidence, failed journal and recovery. The legacy public patch writer
remains unchanged and locked; do not hot-swap this candidate into production.
"""

OWNED_PATCH_STAGE_PROCEDURE = "StageDailyInputPayloadOwned"

OWNED_PATCH_STAGE_VBA = r'''Private Function StageDailyInputPayloadOwned(ByVal payloadPath As String) As Boolean
    ' Caller owns entire durable operation, including independent recovery.
    ' A successful in-memory stage is NOT a durable commit or clinical success.
    Dim rawText As String, lines As Variant, parts As Variant
    Dim i As Long, patchCount As Long
    Dim previousEvents As Boolean, previousScreenUpdating As Boolean

    ' Defense in depth: no direct invocation may bypass a disabled parent gate.
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If ThisWorkbook.ReadOnly Then Exit Function

    On Error GoTo StageError
    previousEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating

    rawText = ReadUtf8Text(payloadPath)
    lines = Split(Replace(rawText, vbCr, ""), vbLf)
    patchCount = 0

    ' Preflight ALL patches before mutating ANY cell.
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo PreflightNext
        parts = Split(CStr(lines(i)), vbTab)
        If UBound(parts) <> 12 Or CStr(parts(0)) <> "PATCH" Then _
            Err.Raise vbObjectError + 2301, , "Invalid DAILY_INPUT payload"
        ValidatePatchTarget parts
        patchCount = patchCount + 1
PreflightNext:
    Next i
    If patchCount = 0 Then Err.Raise vbObjectError + 2302, , "Empty DAILY_INPUT payload"

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(CStr(lines(i)))) = 0 Then GoTo ApplyNext
        parts = Split(CStr(lines(i)), vbTab)
        ApplyPatch parts
        If Not VerifyPatch(parts) Then _
            Err.Raise vbObjectError + 2303, , "DAILY_INPUT in-memory readback mismatch"
ApplyNext:
    Next i

    StageDailyInputPayloadOwned = True
    GoTo StageExit

StageError:
    ' No nested rollback, no nested Save, no unsupported ROLLED_BACK marker.
    ' The parent must durably record FAILED and independently recover the
    ' complete operation, including all related sheets and replacement facts.
    StageDailyInputPayloadOwned = False
    Resume StageExit

StageExit:
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEvents
End Function
'''
