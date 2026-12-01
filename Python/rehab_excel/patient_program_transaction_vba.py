"""Native VBA grouped patient-program transaction source.

This module is deliberately separate from the legacy one-row form save. It is
not wired to the Save button until disposable native Excel verification passes.
"""
from __future__ import annotations

PATIENT_PROGRAM_TRANSACTION_MODULE_NAME = "PatientProgramTransaction"

PATIENT_PROGRAM_TRANSACTION_MODULE_CODE = r'''Option Explicit

Private Function TxIsValidTimeValue(ByVal rawValue As Variant) As Boolean
    If IsError(rawValue) Or IsNull(rawValue) Or IsEmpty(rawValue) Then Exit Function
    If IsNumeric(rawValue) Then
        TxIsValidTimeValue = (CDbl(rawValue) >= 0# And CDbl(rawValue) < 1#)
    ElseIf IsDate(rawValue) Then
        TxIsValidTimeValue = True
    End If
End Function

Private Function TxCoerceTimeValue(ByVal rawValue As Variant) As Date
    If IsNumeric(rawValue) Then
        If CDbl(rawValue) < 0# Or CDbl(rawValue) >= 1# Then _
            Err.Raise vbObjectError + 3028, "TxCoerceTimeValue", "Numeric Excel time serial is outside [0,1)"
        TxCoerceTimeValue = CDate(CDbl(rawValue))
    ElseIf IsDate(rawValue) Then
        TxCoerceTimeValue = TimeValue(rawValue)
    Else
        Err.Raise vbObjectError + 3029, "TxCoerceTimeValue", "Value is not a valid time"
    End If
End Function

Private Function TxHeaderColumn(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim lastCol As Long
    Dim colIndex As Long
    Dim found As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For colIndex = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, colIndex).Value)), headerName, vbTextCompare) = 0 Then
            If found > 0 Then Err.Raise vbObjectError + 2960, "TxHeaderColumn", _
                "Duplicate worksheet header: " & headerName
            found = colIndex
        End If
    Next colIndex
    TxHeaderColumn = found
End Function

Private Function TxPatientRow(ByVal ws As Worksheet, ByVal patientId As String) As Long
    Dim idCol As Long
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim found As Long
    idCol = TxHeaderColumn(ws, "PatientID")
    If idCol = 0 Then idCol = 1
    lastRow = ws.Cells(ws.Rows.Count, idCol).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, idCol).Value)), patientId, vbTextCompare) = 0 Then
            If found > 0 Then Err.Raise vbObjectError + 2961, "TxPatientRow", _
                "Duplicate PatientID row in " & ws.Name
            found = rowIndex
        End If
    Next rowIndex
    TxPatientRow = found
End Function

Private Function TxKnownTreatment(ByVal treatment As String) As Boolean
    Select Case Trim$(treatment)
        Case "ΦΘ", "Ρομποτικό", "Ανακλινόμενο", "Πισίνα", "Εργο", "Λογο", "ΕΦΑ", "Ψυχ"
            TxKnownTreatment = True
    End Select
End Function

Private Function TxMasterColumn(ByVal treatment As String) As Long
    Select Case treatment
        Case "ΦΘ": TxMasterColumn = 4
        Case "Ρομποτικό": TxMasterColumn = 5
        Case "Πισίνα": TxMasterColumn = 6
        Case "Ανακλινόμενο": TxMasterColumn = 7
        Case "Εργο": TxMasterColumn = 8
        Case "Λογο": TxMasterColumn = 9
        Case "ΕΦΑ": TxMasterColumn = 10
        Case "Ψυχ": TxMasterColumn = 11
    End Select
End Function

Private Function TxProviderHeader(ByVal treatment As String) As String
    Select Case treatment
        Case "ΦΘ", "Ρομποτικό", "Εργο", "Λογο"
            TxProviderHeader = treatment & "_Θεραπευτής"
        Case "Ψυχ"
            TxProviderHeader = "Ψυχ_Ψυχολόγος"
    End Select
End Function

Private Function TxRequiredProvider(ByVal treatment As String) As Boolean
    TxRequiredProvider = (treatment = "ΦΘ" Or treatment = "Ρομποτικό")
End Function

Private Function TxWeekday(ByVal valueText As String) As String
    Select Case UCase$(Trim$(valueText))
        Case "ΔΕ": TxWeekday = "Δε"
        Case "ΤΡ": TxWeekday = "Τρ"
        Case "ΤΕ": TxWeekday = "Τε"
        Case "ΠΕ": TxWeekday = "Πε"
        Case "ΠΑ": TxWeekday = "Πα"
        Case Else
            Err.Raise vbObjectError + 2962, "TxWeekday", "Invalid weekday in grouped response"
    End Select
End Function

Private Function TxLegacyWeekday(ByVal valueText As String) As String
    Dim token As String
    token = UCase$(Replace(Replace(Trim$(valueText), ".", ""), " ", ""))
    token = Replace(token, "Ά", "Α")
    token = Replace(token, "Έ", "Ε")
    token = Replace(token, "Ή", "Η")
    token = Replace(token, "Ί", "Ι")
    token = Replace(token, "Ό", "Ο")
    token = Replace(token, "Ύ", "Υ")
    token = Replace(token, "Ώ", "Ω")
    token = Replace(token, "Ϊ", "Ι")
    token = Replace(token, "Ϋ", "Υ")
    Select Case token
        Case "Δ", "ΔΕ", "ΔΕΥ", "ΔΕΥΤΕΡΑ": TxLegacyWeekday = "ΔΕ"
        Case "ΤΡ", "ΤΡΙ", "ΤΡΙΤΗ": TxLegacyWeekday = "ΤΡ"
        Case "ΤΕ", "ΤΕΤ", "ΤΕΤΑΡΤΗ": TxLegacyWeekday = "ΤΕ"
        Case "ΠΕ", "ΠΕΜ", "ΠΕΜΠΤΗ": TxLegacyWeekday = "ΠΕ"
        Case "Π", "ΠΑ", "ΠΑΡ", "ΠΑΡΑΣΚΕΥΗ": TxLegacyWeekday = "ΠΑ"
        Case Else
            Err.Raise vbObjectError + 3024, "TxLegacyWeekday", _
                "Invalid legacy PATIENT_PLANNER weekday token"
    End Select
End Function

Private Function TxIsDailyPattern(ByVal valueText As String) As Boolean
    Dim token As String
    token = UCase$(Replace(Trim$(valueText), " ", ""))
    token = Replace(token, "Ά", "Α")
    token = Replace(token, "Έ", "Ε")
    token = Replace(token, "Ή", "Η")
    token = Replace(token, "Ί", "Ι")
    token = Replace(token, "Ό", "Ο")
    token = Replace(token, "Ύ", "Υ")
    token = Replace(token, "Ώ", "Ω")
    TxIsDailyPattern = (token = "ΚΑΘ/ΝΑ" Or token = "ΚΑΘΗΜΕΡΙΝΑ" Or token = "ΚΑΘΗΜΕΡΙΝΟ")
End Function

Private Function TxNormalizeLines(ByVal valueText As String) As String
    TxNormalizeLines = Replace(Replace(valueText, vbCrLf, vbLf), vbCr, vbLf)
End Function

Private Function TxNormalizeCellText(ByVal valueText As String) As String
    TxNormalizeCellText = TxNormalizeLines(valueText)
End Function

Private Function TxDurationMinutes(ByVal treatment As String) As Long
    If treatment = "Ανακλινόμενο" Then
        TxDurationMinutes = 30
    Else
        TxDurationMinutes = 45
    End If
End Function

Private Sub TxValidateSlotIntervals(ByVal slots As Collection)
    Dim leftIndex As Long
    Dim rightIndex As Long
    Dim leftItem As Variant
    Dim rightItem As Variant
    Dim leftStart As Long
    Dim rightStart As Long
    Dim leftEnd As Long
    Dim rightEnd As Long
    For leftIndex = 1 To slots.Count
        leftItem = slots(leftIndex)
        leftStart = Hour(CDate(leftItem(3))) * 60 + Minute(CDate(leftItem(3)))
        leftEnd = leftStart + TxDurationMinutes(CStr(leftItem(1)))
        For rightIndex = leftIndex + 1 To slots.Count
            rightItem = slots(rightIndex)
            If StrComp(CStr(leftItem(0)), CStr(rightItem(0)), vbTextCompare) = 0 And _
               StrComp(CStr(leftItem(2)), CStr(rightItem(2)), vbTextCompare) = 0 Then
                rightStart = Hour(CDate(rightItem(3))) * 60 + Minute(CDate(rightItem(3)))
                rightEnd = rightStart + TxDurationMinutes(CStr(rightItem(1)))
                If leftStart < rightEnd And rightStart < leftEnd Then _
                    Err.Raise vbObjectError + 3006, "TxValidateSlotIntervals", _
                        "Grouped patient programme contains overlapping treatment intervals"
            End If
        Next rightIndex
    Next leftIndex
End Sub

Private Sub TxParseResponse(ByVal patientId As String, ByVal response As String, _
                            ByVal slots As Collection, ByVal treatments As Object, _
                            ByVal clearTreatments As Object, ByVal clearSourceCells As Object)
    Dim lines() As String
    Dim fields() As String
    Dim i As Long
    Dim sawOk As Boolean
    Dim treatment As String
    Dim clockValue As Date
    Dim slotKey As String
    Dim patientSlotKey As String
    Dim seen As Object
    Dim patientSlots As Object
    Set seen = CreateObject("Scripting.Dictionary")
    Set patientSlots = CreateObject("Scripting.Dictionary")
    lines = Split(TxNormalizeLines(response), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) = 0 Then GoTo NextLine
        fields = Split(lines(i), vbTab)
        Select Case fields(0)
            Case "OK"
                If sawOk Or UBound(fields) <> 1 Then _
                    Err.Raise vbObjectError + 2963, "TxParseResponse", "Malformed grouped response header"
                If StrComp(Trim$(fields(1)), patientId, vbTextCompare) <> 0 Then _
                    Err.Raise vbObjectError + 2964, "TxParseResponse", "Grouped response PatientID mismatch"
                sawOk = True
            Case "ERROR"
                If UBound(fields) < 1 Then _
                    Err.Raise vbObjectError + 2965, "TxParseResponse", "Malformed bridge error response"
                Err.Raise vbObjectError + 2966, "TxParseResponse", fields(1)
            Case "SLOT"
                If Not sawOk Or UBound(fields) <> 6 Then _
                    Err.Raise vbObjectError + 2967, "TxParseResponse", "Malformed SLOT record"
                If StrComp(Trim$(fields(1)), patientId, vbTextCompare) <> 0 Then _
                    Err.Raise vbObjectError + 2968, "TxParseResponse", "SLOT PatientID mismatch"
                treatment = Trim$(fields(2))
                If Not TxKnownTreatment(treatment) Then _
                    Err.Raise vbObjectError + 2969, "TxParseResponse", "Unsupported treatment in SLOT record"
                Call TxWeekday(fields(3))
                If Not IsDate(fields(4)) Then _
                    Err.Raise vbObjectError + 2970, "TxParseResponse", "Invalid SLOT start time"
                clockValue = TimeValue(fields(4))
                If Format$(clockValue, "hh:mm") <> fields(4) Then _
                    Err.Raise vbObjectError + 2971, "TxParseResponse", "Non-canonical SLOT start time"
                If TxRequiredProvider(treatment) And Len(Trim$(fields(5))) = 0 Then _
                    Err.Raise vbObjectError + 2972, "TxParseResponse", "Required therapist missing from SLOT"
                If Len(Trim$(fields(6))) = 0 Then _
                    Err.Raise vbObjectError + 2973, "TxParseResponse", "SLOT SourceCell is blank"
                If clearTreatments.Exists(treatment) Then _
                    Err.Raise vbObjectError + 3017, "TxParseResponse", _
                        "Treatment cannot contain both SLOT and CLEAR records"
                slotKey = treatment & "|" & UCase$(Trim$(fields(3))) & "|" & UCase$(Trim$(fields(6)))
                If treatment = "ΕΦΑ" Then slotKey = slotKey & "|" & fields(4)
                If seen.Exists(slotKey) Then _
                    Err.Raise vbObjectError + 2974, "TxParseResponse", "Duplicate grouped SLOT source weekday"
                seen.Add slotKey, True
                patientSlotKey = patientId & "|" & UCase$(Trim$(fields(3))) & "|" & fields(4)
                If patientSlots.Exists(patientSlotKey) Then _
                    Err.Raise vbObjectError + 3005, "TxParseResponse", "Grouped patient slot collision"
                patientSlots.Add patientSlotKey, True
                slots.Add Array(patientId, treatment, UCase$(Trim$(fields(3))), _
                                clockValue, Trim$(fields(5)), UCase$(Trim$(fields(6))))
                If Not treatments.Exists(treatment) Then treatments.Add treatment, True
            Case "CLEAR"
                If Not sawOk Or UBound(fields) <> 3 Then _
                    Err.Raise vbObjectError + 3009, "TxParseResponse", "Malformed CLEAR record"
                If StrComp(Trim$(fields(1)), patientId, vbTextCompare) <> 0 Then _
                    Err.Raise vbObjectError + 3010, "TxParseResponse", "CLEAR PatientID mismatch"
                treatment = Trim$(fields(2))
                If Not TxKnownTreatment(treatment) Then _
                    Err.Raise vbObjectError + 3011, "TxParseResponse", "Unsupported treatment in CLEAR record"
                If Len(Trim$(fields(3))) = 0 Then _
                    Err.Raise vbObjectError + 3012, "TxParseResponse", "CLEAR SourceCell is blank"
                If treatments.Exists(treatment) Or clearTreatments.Exists(treatment) Then _
                    Err.Raise vbObjectError + 3013, "TxParseResponse", "Treatment cannot contain both SLOT and CLEAR records"
                treatments.Add treatment, True
                clearTreatments.Add treatment, True
                clearSourceCells.Add treatment, UCase$(Trim$(fields(3)))
            Case Else
                Err.Raise vbObjectError + 2975, "TxParseResponse", "Unexpected grouped bridge response record"
        End Select
NextLine:
    Next i
    If Not sawOk Then _
        Err.Raise vbObjectError + 2976, "TxParseResponse", "Grouped response is missing OK header"
    If slots.Count = 0 Then _
        Err.Raise vbObjectError + 3015, "TxParseResponse", _
            "CLEAR-only grouped programme is blocked until all-program-empty policy is approved"
    TxValidateSlotIntervals slots
End Sub

Private Function TxLastWeeklyRow(ByVal weekly As Worksheet) As Long
    Dim colIndex As Long
    Dim candidate As Long
    TxLastWeeklyRow = 1
    For colIndex = 1 To 6
        candidate = weekly.Cells(weekly.Rows.Count, colIndex).End(xlUp).Row
        If candidate > TxLastWeeklyRow Then TxLastWeeklyRow = candidate
    Next colIndex
End Function

Private Sub TxValidateExistingWeeklyRows(ByVal weekly As Worksheet, ByVal planner As Worksheet, _
                                         ByVal patients As Worksheet, ByVal lastRow As Long)
    Dim rowIndex As Long
    Dim patientId As String
    Dim treatment As String
    Dim weekdayText As String
    Dim clockText As String
    Dim therapist As String
    Dim sourceCell As String
    Dim plannerRow As Long
    Dim patientsRow As Long
    Dim timeCol As Long
    Dim expectedSource As String
    Dim collisionKey As String
    Dim sourceKey As String
    Dim seen As Object
    Dim seenSources As Object
    Dim existingSlots As Collection
    Set seen = CreateObject("Scripting.Dictionary")
    Set seenSources = CreateObject("Scripting.Dictionary")
    Set existingSlots = New Collection
    For rowIndex = 2 To lastRow
        If Application.CountA(weekly.Range(weekly.Cells(rowIndex, 1), weekly.Cells(rowIndex, 6))) > 0 Then
            patientId = Trim$(CStr(weekly.Cells(rowIndex, 1).Value))
            treatment = Trim$(CStr(weekly.Cells(rowIndex, 2).Value))
            weekdayText = UCase$(Trim$(CStr(weekly.Cells(rowIndex, 3).Value)))
            therapist = Trim$(CStr(weekly.Cells(rowIndex, 5).Value))
            sourceCell = UCase$(Trim$(CStr(weekly.Cells(rowIndex, 6).Value)))
            If Len(patientId) = 0 Or Len(treatment) = 0 Or Len(weekdayText) = 0 Or _
               Len(sourceCell) = 0 Or Not TxKnownTreatment(treatment) Then _
                Err.Raise vbObjectError + 2997, "TxValidateExistingWeeklyRows", "Malformed existing weekly source row"
            Call TxWeekday(weekdayText)
            If Not TxIsValidTimeValue(weekly.Cells(rowIndex, 4).Value) Then _
                Err.Raise vbObjectError + 2998, "TxValidateExistingWeeklyRows", "Invalid existing weekly time"
            clockText = Format$(TxCoerceTimeValue(weekly.Cells(rowIndex, 4).Value), "hh:mm")
            If TxRequiredProvider(treatment) And Len(therapist) = 0 Then _
                Err.Raise vbObjectError + 2999, "TxValidateExistingWeeklyRows", "Existing weekly row has no required therapist"
            patientsRow = TxPatientRow(patients, patientId)
            plannerRow = TxPatientRow(planner, patientId)
            If patientsRow = 0 Or plannerRow = 0 Then _
                Err.Raise vbObjectError + 3000, "TxValidateExistingWeeklyRows", "Existing weekly row has no registered planner patient"
            timeCol = TxHeaderColumn(planner, treatment & "_Ώρα")
            If timeCol = 0 Then _
                Err.Raise vbObjectError + 3001, "TxValidateExistingWeeklyRows", "Existing weekly row has no planner source header"
            expectedSource = UCase$(planner.Cells(plannerRow, timeCol).Address(False, False))
            If sourceCell <> expectedSource Then _
                Err.Raise vbObjectError + 3002, "TxValidateExistingWeeklyRows", "Existing weekly SourceCell does not match PATIENT_PLANNER"
            sourceKey = patientId & "|" & treatment & "|" & weekdayText & "|" & sourceCell
            If treatment = "ΕΦΑ" Then sourceKey = sourceKey & "|" & clockText
            If seenSources.Exists(sourceKey) Then _
                Err.Raise vbObjectError + 3004, "TxValidateExistingWeeklyRows", "Existing weekly source weekday duplicate"
            seenSources.Add sourceKey, True
            collisionKey = patientId & "|" & weekdayText & "|" & clockText
            If seen.Exists(collisionKey) Then _
                Err.Raise vbObjectError + 3003, "TxValidateExistingWeeklyRows", "Existing weekly patient slot collision"
            seen.Add collisionKey, True
            existingSlots.Add Array(patientId, treatment, weekdayText, _
                                    TxCoerceTimeValue(weekly.Cells(rowIndex, 4).Value), therapist, sourceCell)
        End If
    Next rowIndex
    If existingSlots.Count > 1 Then TxValidateSlotIntervals existingSlots
End Sub

Private Sub TxValidateCandidatePatientSlots(ByVal weekly As Worksheet, ByVal planner As Worksheet, _
                                            ByVal plannerRow As Long, ByVal patientId As String, _
                                            ByVal slots As Collection, ByVal replacingTreatments As Object, _
                                            ByVal lastRow As Long)
    Dim candidateSlots As Collection
    Dim weeklyTreatments As Object
    Dim rowIndex As Long
    Dim treatment As String
    Dim item As Variant
    Dim legacyTreatment As Variant
    Dim knownTreatments As Variant
    Dim timeCol As Long
    Dim daysCol As Long
    Dim providerCol As Long
    Dim providerHeader As String
    Dim sourceCell As String
    Dim rawTime As Variant
    Dim dayPattern As String
    Dim normalizedPattern As String
    Dim dayTokens() As String
    Dim dayToken As Variant
    Dim weekdayCode As String
    Dim therapist As String
    Dim daySeen As Object
    Dim dayItem As Variant

    Set candidateSlots = New Collection
    Set weeklyTreatments = CreateObject("Scripting.Dictionary")

    ' Granular rows supersede the corresponding legacy planner cell.
    ' Keep every unaffected weekly partition in the candidate schedule.
    For rowIndex = 2 To lastRow
        If StrComp(Trim$(CStr(weekly.Cells(rowIndex, 1).Value)), patientId, vbTextCompare) = 0 Then
            treatment = Trim$(CStr(weekly.Cells(rowIndex, 2).Value))
            If Not replacingTreatments.Exists(treatment) Then
                weeklyTreatments(treatment) = True
                candidateSlots.Add Array( _
                    patientId, treatment, UCase$(Trim$(CStr(weekly.Cells(rowIndex, 3).Value))), _
                    TxCoerceTimeValue(weekly.Cells(rowIndex, 4).Value), _
                    Trim$(CStr(weekly.Cells(rowIndex, 5).Value)), _
                    UCase$(Trim$(CStr(weekly.Cells(rowIndex, 6).Value))))
            End If
        End If
    Next rowIndex

    For Each item In slots
        candidateSlots.Add item
    Next item

    ' A treatment without granular rows is still represented by its legacy
    ' PATIENT_PLANNER time/day/provider cells. Do not silently omit it from
    ' cross-treatment patient-overlap validation.
    knownTreatments = Array("ΦΘ", "Ρομποτικό", "Ανακλινόμενο", "Πισίνα", _
                            "Εργο", "Λογο", "ΕΦΑ", "Ψυχ")
    For Each legacyTreatment In knownTreatments
        treatment = CStr(legacyTreatment)
        If Not replacingTreatments.Exists(treatment) And _
           Not weeklyTreatments.Exists(treatment) Then
            timeCol = TxHeaderColumn(planner, treatment & "_Ώρα")
            daysCol = TxHeaderColumn(planner, treatment & "_Ημέρες")
            If timeCol = 0 Or daysCol = 0 Then _
                Err.Raise vbObjectError + 3025, "TxValidateCandidatePatientSlots", _
                    "Legacy PATIENT_PLANNER source headers are incomplete"
            rawTime = planner.Cells(plannerRow, timeCol).Value
            If Len(Trim$(CStr(rawTime))) > 0 Then
                If Not TxIsValidTimeValue(rawTime) Then _
                    Err.Raise vbObjectError + 3026, "TxValidateCandidatePatientSlots", _
                        "Legacy PATIENT_PLANNER time is invalid"
                providerHeader = TxProviderHeader(treatment)
                providerCol = 0
                If Len(providerHeader) > 0 Then providerCol = TxHeaderColumn(planner, providerHeader)
                therapist = ""
                If providerCol > 0 Then therapist = Trim$(CStr(planner.Cells(plannerRow, providerCol).Value))
                If TxRequiredProvider(treatment) And Len(therapist) = 0 Then _
                    Err.Raise vbObjectError + 3027, "TxValidateCandidatePatientSlots", _
                        "Legacy PATIENT_PLANNER required therapist is missing"
                sourceCell = UCase$(planner.Cells(plannerRow, timeCol).Address(False, False))
                dayPattern = Trim$(CStr(planner.Cells(plannerRow, daysCol).Value))
                Set daySeen = CreateObject("Scripting.Dictionary")

                If Len(dayPattern) = 0 Or TxIsDailyPattern(dayPattern) Then
                    For Each dayItem In Array("ΔΕ", "ΤΡ", "ΤΕ", "ΠΕ", "ΠΑ")
                        candidateSlots.Add Array( _
                            patientId, treatment, CStr(dayItem), TxCoerceTimeValue(rawTime), therapist, sourceCell)
                    Next dayItem
                Else
                    normalizedPattern = Replace(Replace(dayPattern, "–", "-"), "—", "-")
                    dayTokens = Split(normalizedPattern, "-")
                    For Each dayToken In dayTokens
                        weekdayCode = TxLegacyWeekday(CStr(dayToken))
                        If Not daySeen.Exists(weekdayCode) Then
                            daySeen.Add weekdayCode, True
                            candidateSlots.Add Array( _
                                patientId, treatment, weekdayCode, TxCoerceTimeValue(rawTime), therapist, sourceCell)
                        End If
                    Next dayToken
                End If
            End If
        End If
    Next legacyTreatment

    If candidateSlots.Count > 1 Then TxValidateSlotIntervals candidateSlots
End Sub

Private Sub TxSnapshotCell(ByVal ws As Worksheet, ByVal rowIndex As Long, ByVal colIndex As Long, _
                           ByVal snapshot As Object)
    Dim key As String
    key = CStr(rowIndex) & "|" & CStr(colIndex)
    If snapshot.Exists(key) Then Exit Sub
    snapshot.Add key, Array(ws.Cells(rowIndex, colIndex).Formula, _
        ws.Cells(rowIndex, colIndex).NumberFormat, ws.Cells(rowIndex, colIndex).WrapText, _
        ws.Cells(rowIndex, colIndex).HorizontalAlignment, _
        ws.Cells(rowIndex, colIndex).VerticalAlignment)
End Sub

Private Sub TxSnapshotRange(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                            ByVal firstCol As Long, ByVal lastCol As Long, ByVal snapshot As Object)
    Dim rowIndex As Long
    Dim colIndex As Long
    For rowIndex = firstRow To lastRow
        For colIndex = firstCol To lastCol
            TxSnapshotCell ws, rowIndex, colIndex, snapshot
        Next colIndex
    Next rowIndex
End Sub

Private Sub TxRestoreSnapshot(ByVal ws As Worksheet, ByVal snapshot As Object)
    Dim key As Variant
    Dim parts() As String
    Dim state As Variant
    For Each key In snapshot.Keys
        parts = Split(CStr(key), "|")
        state = snapshot(key)
        With ws.Cells(CLng(parts(0)), CLng(parts(1)))
            .Formula = state(0)
            .NumberFormat = state(1)
            .WrapText = state(2)
            .HorizontalAlignment = state(3)
            .VerticalAlignment = state(4)
        End With
    Next key
End Sub

Private Sub TxVerifySnapshot(ByVal ws As Worksheet, ByVal snapshot As Object)
    Dim key As Variant
    Dim parts() As String
    Dim state As Variant
    Dim target As Range
    For Each key In snapshot.Keys
        parts = Split(CStr(key), "|")
        state = snapshot(key)
        Set target = ws.Cells(CLng(parts(0)), CLng(parts(1)))
        If CStr(target.Formula) <> CStr(state(0)) Or _
           CStr(target.NumberFormat) <> CStr(state(1)) Or _
           CStr(target.WrapText) <> CStr(state(2)) Or _
           CStr(target.HorizontalAlignment) <> CStr(state(3)) Or _
           CStr(target.VerticalAlignment) <> CStr(state(4)) Then
            Err.Raise vbObjectError + 3020, "TxVerifySnapshot", _
                "Snapshot readback mismatch in " & ws.Name & "!" & target.Address(False, False)
        End If
    Next key
End Sub

Private Function TxFindMasterRow(ByVal patients As Worksheet, ByVal master As Worksheet, _
                                 ByVal patientsRow As Long) As Long
    Dim headerRow As Long
    Dim rowIndex As Long
    Dim lastRow As Long
    Dim roomValue As String
    Dim patientName As String
    Dim txMasterPatientDisplayLine As String
    Dim parts() As String
    roomValue = Trim$(CStr(patients.Cells(patientsRow, 2).Value))
    patientName = Trim$(CStr(patients.Cells(patientsRow, 3).Value))
    If Len(roomValue) = 0 Or Len(patientName) = 0 Then _
        Err.Raise vbObjectError + 2977, "TxFindMasterRow", "PATIENTS room/name is incomplete"
    For rowIndex = 1 To 10
        If StrComp(Trim$(CStr(master.Cells(rowIndex, 2).Value)), "Θάλαμος", vbTextCompare) = 0 _
           And StrComp(Trim$(CStr(master.Cells(rowIndex, 3).Value)), "Ασθενής", vbTextCompare) = 0 Then
            headerRow = rowIndex
            Exit For
        End If
    Next rowIndex
    If headerRow = 0 Then Err.Raise vbObjectError + 2978, "TxFindMasterRow", "MASTER patient header row missing"
    lastRow = Application.Max(master.Cells(master.Rows.Count, 2).End(xlUp).Row, _
                              master.Cells(master.Rows.Count, 3).End(xlUp).Row)
    For rowIndex = headerRow + 1 To lastRow
        txMasterPatientDisplayLine = TxNormalizeCellText(CStr(master.Cells(rowIndex, 3).Value))
        parts = Split(txMasterPatientDisplayLine, vbLf)
        If StrComp(Trim$(CStr(master.Cells(rowIndex, 2).Value)), roomValue, vbTextCompare) = 0 _
           And StrComp(Trim$(parts(0)), patientName, vbTextCompare) = 0 Then
            If TxFindMasterRow > 0 Then _
                Err.Raise vbObjectError + 2979, "TxFindMasterRow", "Duplicate patient row in MASTER"
            TxFindMasterRow = rowIndex
        End If
    Next rowIndex
    If TxFindMasterRow = 0 Then _
        Err.Raise vbObjectError + 2980, "TxFindMasterRow", "Patient row missing from MASTER"
End Function

Private Function TxExpectedDisplay(ByVal treatment As String, ByVal slots As Collection) As String
    Dim groups As Object
    Dim daySets As Object
    Dim order As Collection
    Dim item As Variant
    Dim groupKey As String
    Dim days As Collection
    Dim daySet As Object
    Dim key As Variant
    Dim dayValue As Variant
    Dim parts() As String
    Dim dayPattern As String
    Dim blockText As String
    Set groups = CreateObject("Scripting.Dictionary")
    Set daySets = CreateObject("Scripting.Dictionary")
    Set order = New Collection
    For Each item In slots
        If StrComp(CStr(item(1)), treatment, vbTextCompare) = 0 Then
            groupKey = Format$(item(3), "hh:mm") & Chr$(30) & CStr(item(4))
            If Not groups.Exists(groupKey) Then
                Set days = New Collection
                groups.Add groupKey, days
                Set daySet = CreateObject("Scripting.Dictionary")
                daySets.Add groupKey, daySet
                order.Add groupKey
            End If
            Set days = groups(groupKey)
            Set daySet = daySets(groupKey)
            If Not daySet.Exists(CStr(item(2))) Then
                days.Add TxWeekday(CStr(item(2)))
                daySet.Add CStr(item(2)), True
            End If
        End If
    Next item
    For Each key In order
        parts = Split(CStr(key), Chr$(30))
        Set days = groups(CStr(key))
        dayPattern = ""
        For Each dayValue In days
            If Len(dayPattern) > 0 Then dayPattern = dayPattern & "-"
            dayPattern = dayPattern & CStr(dayValue)
        Next dayValue
        blockText = parts(0) & vbLf & dayPattern
        If Len(parts(1)) > 0 Then blockText = blockText & vbLf & parts(1)
        If Len(TxExpectedDisplay) > 0 Then TxExpectedDisplay = TxExpectedDisplay & vbLf & vbLf
        TxExpectedDisplay = TxExpectedDisplay & blockText
    Next key
End Function

Private Function TxSingleLegacyGroup(ByVal treatment As String, ByVal slots As Collection, _
                                        ByRef startTime As Date, ByRef dayPattern As String, _
                                        ByRef providerText As String) As Boolean
    Dim item As Variant
    Dim groupKey As String
    Dim firstKey As String
    Dim seenDays As Object
    Dim days As Collection
    Dim dayValue As Variant
    Set seenDays = CreateObject("Scripting.Dictionary")
    Set days = New Collection
    For Each item In slots
        If StrComp(CStr(item(1)), treatment, vbTextCompare) = 0 Then
            groupKey = Format$(item(3), "hh:mm") & Chr$(30) & CStr(item(4))
            If Len(firstKey) = 0 Then
                firstKey = groupKey
                startTime = CDate(item(3))
                providerText = CStr(item(4))
            ElseIf StrComp(groupKey, firstKey, vbBinaryCompare) <> 0 Then
                Exit Function
            End If
            If Not seenDays.Exists(CStr(item(2))) Then
                seenDays.Add CStr(item(2)), True
                days.Add TxWeekday(CStr(item(2)))
            End If
        End If
    Next item
    If Len(firstKey) = 0 Then Exit Function
    dayPattern = ""
    For Each dayValue In days
        If Len(dayPattern) > 0 Then dayPattern = dayPattern & "-"
        dayPattern = dayPattern & CStr(dayValue)
    Next dayValue
    TxSingleLegacyGroup = True
End Function

Private Sub TxVerifyWeekly(ByVal weekly As Worksheet, ByVal patientId As String, _
                           ByVal slots As Collection, ByVal treatments As Object)
    Dim expected As Object
    Dim observed As Object
    Dim item As Variant
    Dim rowIndex As Long
    Dim lastRow As Long
    Dim treatment As Variant
    Dim key As Variant
    Set expected = CreateObject("Scripting.Dictionary")
    Set observed = CreateObject("Scripting.Dictionary")
    For Each item In slots
        key = CStr(item(1)) & "|" & CStr(item(2)) & "|" & Format$(item(3), "hh:mm") & "|" & _
              CStr(item(4)) & "|" & CStr(item(5))
        expected.Add key, True
    Next item
    lastRow = weekly.Cells(weekly.Rows.Count, 1).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(Trim$(CStr(weekly.Cells(rowIndex, 1).Value)), patientId, vbTextCompare) = 0 Then
            treatment = Trim$(CStr(weekly.Cells(rowIndex, 2).Value))
            If treatments.Exists(CStr(treatment)) Then
                key = CStr(treatment) & "|" & UCase$(Trim$(CStr(weekly.Cells(rowIndex, 3).Value))) & "|" & _
                      Format$(TxCoerceTimeValue(weekly.Cells(rowIndex, 4).Value), "hh:mm") & "|" & _
                      Trim$(CStr(weekly.Cells(rowIndex, 5).Value)) & "|" & _
                      UCase$(Trim$(CStr(weekly.Cells(rowIndex, 6).Value)))
                If observed.Exists(key) Then _
                    Err.Raise vbObjectError + 2981, "TxVerifyWeekly", "Duplicate weekly row after write"
                observed.Add key, True
            End If
        End If
    Next rowIndex
    If expected.Count <> observed.Count Then _
        Err.Raise vbObjectError + 2982, "TxVerifyWeekly", "PROGRAM_WEEKLY_SLOTS row-count readback mismatch"
    For Each key In expected.Keys
        If Not observed.Exists(CStr(key)) Then _
            Err.Raise vbObjectError + 2983, "TxVerifyWeekly", "PROGRAM_WEEKLY_SLOTS value readback mismatch"
    Next key
End Sub

Public Sub PersistGroupedPatientProgram(ByVal patientId As String, ByVal response As String)
    Dim planner As Worksheet
    Dim weekly As Worksheet
    Dim patients As Worksheet
    Dim master As Worksheet
    Dim slots As Collection
    Dim treatments As Object
    Dim clearTreatments As Object
    Dim clearSourceCells As Object
    Dim oldRows As Object
    Dim usedCounts As Object
    Dim plannerSnapshot As Object
    Dim weeklySnapshot As Object
    Dim masterSnapshot As Object
    Dim plannerRow As Long
    Dim patientsRow As Long
    Dim masterRow As Long
    Dim lastWeeklyRow As Long
    Dim nextRow As Long
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim item As Variant
    Dim treatment As Variant
    Dim rowsForTreatment As Collection
    Dim rowPosition As Long
    Dim timeCol As Long
    Dim daysCol As Long
    Dim providerCol As Long
    Dim providerHeader As String
    Dim sourceCell As String
    Dim previousEvents As Boolean
    Dim eventsCaptured As Boolean
    Dim writesStarted As Boolean
    Dim commitComplete As Boolean
    Dim errorText As String
    Dim rollbackFailure As String
    Dim cleanupFailure As String
    Dim expectedDisplay As String
    Dim txHeaderRow As Long
    Dim legacyStartTime As Date
    Dim legacyDayPattern As String
    Dim legacyProvider As String
    Dim hasLegacyMirror As Boolean
    Dim rendererErrorNumber As Long
    Dim rendererErrorSource As String
    Dim rendererErrorDescription As String

    patientId = Trim$(patientId)
    If Len(patientId) = 0 Then Err.Raise vbObjectError + 2984, "PersistGroupedPatientProgram", "PatientID is required"
    Set slots = New Collection
    Set treatments = CreateObject("Scripting.Dictionary")
    Set clearTreatments = CreateObject("Scripting.Dictionary")
    Set clearSourceCells = CreateObject("Scripting.Dictionary")
    TxParseResponse patientId, response, slots, treatments, clearTreatments, clearSourceCells

    Set planner = ThisWorkbook.Worksheets("PATIENT_PLANNER")
    Set weekly = ThisWorkbook.Worksheets("PROGRAM_WEEKLY_SLOTS")
    Set patients = ThisWorkbook.Worksheets("PATIENTS")
    Set master = ThisWorkbook.Worksheets("MASTER_SCHEDULE")
    If CStr(weekly.Cells(1, 1).Value) <> "PatientID" Or _
       CStr(weekly.Cells(1, 2).Value) <> "Treatment" Or _
       CStr(weekly.Cells(1, 3).Value) <> "Weekday" Or _
       CStr(weekly.Cells(1, 4).Value) <> "StartTime" Or _
       CStr(weekly.Cells(1, 5).Value) <> "Therapist" Or _
       CStr(weekly.Cells(1, 6).Value) <> "SourceCell" Then _
        Err.Raise vbObjectError + 2985, "PersistGroupedPatientProgram", "PROGRAM_WEEKLY_SLOTS headers differ from contract"

    plannerRow = TxPatientRow(planner, patientId)
    patientsRow = TxPatientRow(patients, patientId)
    If plannerRow = 0 Or patientsRow = 0 Then _
        Err.Raise vbObjectError + 2986, "PersistGroupedPatientProgram", "PatientID missing from planner or registry"
    masterRow = TxFindMasterRow(patients, master, patientsRow)
    lastWeeklyRow = TxLastWeeklyRow(weekly)
    TxValidateExistingWeeklyRows weekly, planner, patients, lastWeeklyRow
    TxValidateCandidatePatientSlots weekly, planner, plannerRow, patientId, slots, treatments, lastWeeklyRow
    For Each treatment In treatments.Keys
        If CStr(treatment) = "Ψυχ" Then
            For txHeaderRow = 1 To 10
                If StrComp(Trim$(CStr(master.Cells(txHeaderRow, 2).Value)), "Θάλαμος", vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(master.Cells(txHeaderRow, 3).Value)), "Ασθενής", vbTextCompare) = 0 Then Exit For
            Next txHeaderRow
            If txHeaderRow > 10 Or StrComp(Trim$(CStr(master.Cells(txHeaderRow, 11).Value)), "ΨΥΧΟΛΟΓΟΙ", vbTextCompare) <> 0 Then _
                Err.Raise vbObjectError + 2996, "PersistGroupedPatientProgram", "MASTER psychology column is unavailable"
        End If
    Next treatment

    Set oldRows = CreateObject("Scripting.Dictionary")
    Set usedCounts = CreateObject("Scripting.Dictionary")
    For Each treatment In treatments.Keys
        timeCol = TxHeaderColumn(planner, CStr(treatment) & "_Ώρα")
        daysCol = TxHeaderColumn(planner, CStr(treatment) & "_Ημέρες")
        If timeCol = 0 Or daysCol = 0 Then _
            Err.Raise vbObjectError + 2987, "PersistGroupedPatientProgram", "Required PATIENT_PLANNER header missing"
        sourceCell = UCase$(planner.Cells(plannerRow, timeCol).Address(False, False))
        If clearTreatments.Exists(CStr(treatment)) Then
            If CStr(clearSourceCells(CStr(treatment))) <> sourceCell Then _
                Err.Raise vbObjectError + 3014, "PersistGroupedPatientProgram", _
                    "CLEAR SourceCell does not match PATIENT_PLANNER: treatment=[" & CStr(treatment) & _
                    "], supplied=[" & CStr(clearSourceCells(CStr(treatment))) & _
                    "], expected=[" & sourceCell & "]"
        End If
        For Each item In slots
            If StrComp(CStr(item(1)), CStr(treatment), vbTextCompare) = 0 Then
                If StrComp(CStr(item(5)), sourceCell, vbTextCompare) <> 0 Then _
                    Err.Raise vbObjectError + 2988, "PersistGroupedPatientProgram", "SLOT SourceCell does not match PATIENT_PLANNER"
            End If
        Next item
        providerHeader = TxProviderHeader(CStr(treatment))
        providerCol = 0
        If Len(providerHeader) > 0 Then
            providerCol = TxHeaderColumn(planner, providerHeader)
            If providerCol = 0 Then
                If TxRequiredProvider(CStr(treatment)) Then _
                    Err.Raise vbObjectError + 2989, "PersistGroupedPatientProgram", "Required provider column missing"
                For Each item In slots
                    If StrComp(CStr(item(1)), CStr(treatment), vbTextCompare) = 0 _
                       And Len(Trim$(CStr(item(4)))) > 0 Then _
                        Err.Raise vbObjectError + 2994, "PersistGroupedPatientProgram", "Provider value supplied but planner provider column is missing"
                Next item
            End If
        End If
        Set rowsForTreatment = New Collection
        lastWeeklyRow = weekly.Cells(weekly.Rows.Count, 1).End(xlUp).Row
        For rowIndex = 2 To lastWeeklyRow
            If StrComp(Trim$(CStr(weekly.Cells(rowIndex, 1).Value)), patientId, vbTextCompare) = 0 _
               And StrComp(Trim$(CStr(weekly.Cells(rowIndex, 2).Value)), CStr(treatment), vbTextCompare) = 0 Then
                rowsForTreatment.Add rowIndex
            End If
        Next rowIndex
        oldRows.Add CStr(treatment), rowsForTreatment
        If clearTreatments.Exists(CStr(treatment)) And rowsForTreatment.Count = 0 Then
            If Len(Trim$(CStr(planner.Cells(plannerRow, timeCol).Value))) = 0 And _
               Len(Trim$(CStr(planner.Cells(plannerRow, daysCol).Value))) = 0 And _
               (providerCol = 0 Or Len(Trim$(CStr(planner.Cells(plannerRow, providerCol).Value))) = 0) Then _
                Err.Raise vbObjectError + 3016, "PersistGroupedPatientProgram", _
                    "CLEAR target treatment has no existing weekly or legacy schedule"
        End If
    Next treatment

    lastWeeklyRow = weekly.Cells(weekly.Rows.Count, 1).End(xlUp).Row
    If lastWeeklyRow + slots.Count > weekly.Rows.Count Then _
        Err.Raise vbObjectError + 2995, "PersistGroupedPatientProgram", "PROGRAM_WEEKLY_SLOTS row capacity exceeded"
    nextRow = lastWeeklyRow + 1
    Set plannerSnapshot = CreateObject("Scripting.Dictionary")
    Set weeklySnapshot = CreateObject("Scripting.Dictionary")
    Set masterSnapshot = CreateObject("Scripting.Dictionary")

    For Each treatment In treatments.Keys
        timeCol = TxHeaderColumn(planner, CStr(treatment) & "_Ώρα")
        daysCol = TxHeaderColumn(planner, CStr(treatment) & "_Ημέρες")
        providerHeader = TxProviderHeader(CStr(treatment))
        providerCol = 0
        If Len(providerHeader) > 0 Then providerCol = TxHeaderColumn(planner, providerHeader)
        TxSnapshotCell planner, plannerRow, timeCol, plannerSnapshot
        TxSnapshotCell planner, plannerRow, daysCol, plannerSnapshot
        If providerCol > 0 Then TxSnapshotCell planner, plannerRow, providerCol, plannerSnapshot
    Next treatment
    TxSnapshotRange weekly, 1, lastWeeklyRow + slots.Count, 1, 6, weeklySnapshot
    TxSnapshotRange master, masterRow, masterRow, 4, 11, masterSnapshot

    previousEvents = Application.EnableEvents
    eventsCaptured = True
    On Error GoTo TransactionError
    Application.EnableEvents = False
    writesStarted = True

    For Each treatment In treatments.Keys
        Set rowsForTreatment = oldRows(CStr(treatment))
        For Each item In rowsForTreatment
            For colIndex = 1 To 6
                weekly.Cells(CLng(item), colIndex).ClearContents
            Next colIndex
        Next item
    Next treatment

    For Each item In slots
        treatment = CStr(item(1))
        Set rowsForTreatment = oldRows(CStr(treatment))
        rowPosition = 1
        If usedCounts.Exists(CStr(treatment)) Then
            rowPosition = CLng(usedCounts(CStr(treatment))) + 1
            usedCounts(CStr(treatment)) = rowPosition
        Else
            usedCounts.Add CStr(treatment), rowPosition
        End If
        If rowPosition <= rowsForTreatment.Count Then
            rowIndex = CLng(rowsForTreatment(rowPosition))
        Else
            rowIndex = nextRow
            nextRow = nextRow + 1
        End If
        weekly.Cells(CLng(rowIndex), 1).Value = item(0)
        weekly.Cells(CLng(rowIndex), 2).Value = item(1)
        weekly.Cells(CLng(rowIndex), 3).Value = item(2)
        weekly.Cells(CLng(rowIndex), 4).Value = item(3)
        weekly.Cells(CLng(rowIndex), 4).NumberFormat = "hh:mm"
        weekly.Cells(CLng(rowIndex), 5).Value = item(4)
        weekly.Cells(CLng(rowIndex), 6).Value = item(5)
    Next item

    For Each treatment In treatments.Keys
        timeCol = TxHeaderColumn(planner, CStr(treatment) & "_Ώρα")
        daysCol = TxHeaderColumn(planner, CStr(treatment) & "_Ημέρες")
        providerHeader = TxProviderHeader(CStr(treatment))
        providerCol = 0
        If Len(providerHeader) > 0 Then providerCol = TxHeaderColumn(planner, providerHeader)
        legacyDayPattern = ""
        legacyProvider = ""
        hasLegacyMirror = TxSingleLegacyGroup( _
            CStr(treatment), slots, legacyStartTime, legacyDayPattern, legacyProvider)
        If hasLegacyMirror Then
            planner.Cells(plannerRow, timeCol).Value = legacyStartTime
            planner.Cells(plannerRow, timeCol).NumberFormat = "hh:mm"
            planner.Cells(plannerRow, daysCol).Value = legacyDayPattern
            If providerCol > 0 Then planner.Cells(plannerRow, providerCol).Value = legacyProvider
            If Not TxIsValidTimeValue(planner.Cells(plannerRow, timeCol).Value) Or _
               Format$(TxCoerceTimeValue(planner.Cells(plannerRow, timeCol).Value), "hh:mm") <> Format$(legacyStartTime, "hh:mm") Or _
               Trim$(CStr(planner.Cells(plannerRow, daysCol).Value)) <> legacyDayPattern Then _
                Err.Raise vbObjectError + 2990, "PersistGroupedPatientProgram", "Legacy planner single-group mirror readback mismatch"
            If providerCol > 0 Then
                If Trim$(CStr(planner.Cells(plannerRow, providerCol).Value)) <> legacyProvider Then _
                    Err.Raise vbObjectError + 3007, "PersistGroupedPatientProgram", "Legacy planner provider mirror readback mismatch"
            End If
        Else
            planner.Cells(plannerRow, timeCol).ClearContents
            planner.Cells(plannerRow, daysCol).ClearContents
            If providerCol > 0 Then planner.Cells(plannerRow, providerCol).ClearContents
            If Len(Trim$(CStr(planner.Cells(plannerRow, timeCol).Value))) > 0 Or _
               Len(Trim$(CStr(planner.Cells(plannerRow, daysCol).Value))) > 0 Then _
                Err.Raise vbObjectError + 3008, "PersistGroupedPatientProgram", "Legacy planner multi-group cells did not clear"
            If providerCol > 0 Then
                If Len(Trim$(CStr(planner.Cells(plannerRow, providerCol).Value))) > 0 Then _
                    Err.Raise vbObjectError + 3018, "PersistGroupedPatientProgram", _
                        "Legacy planner multi-group provider cell did not clear"
            End If
        End If
    Next treatment

    ' Application.Run can surface renderer failures across the COM boundary.
    ' Capture locally, then re-raise inside this procedure so TransactionError
    ' owns rollback for every partial MASTER write.
    On Error Resume Next
    Err.Clear
    Application.Run "'" & ThisWorkbook.Name & "'!RefreshMasterPatientProgram", patientId
    rendererErrorNumber = Err.Number
    rendererErrorSource = Err.Source
    rendererErrorDescription = Err.Description
    Err.Clear
    On Error GoTo TransactionError
    If rendererErrorNumber <> 0 Then
        Err.Raise rendererErrorNumber, rendererErrorSource, rendererErrorDescription
    End If
    TxVerifyWeekly weekly, patientId, slots, treatments

    For Each treatment In treatments.Keys
        expectedDisplay = TxExpectedDisplay(CStr(treatment), slots)
        colIndex = TxMasterColumn(CStr(treatment))
        If colIndex = 0 Then Err.Raise vbObjectError + 2991, "PersistGroupedPatientProgram", "MASTER treatment column missing"
        If TxNormalizeCellText(CStr(master.Cells(masterRow, colIndex).Value)) <> expectedDisplay Then _
            Err.Raise vbObjectError + 2992, "PersistGroupedPatientProgram", "MASTER grouped display readback mismatch"
    Next treatment

    ThisWorkbook.Save
    commitComplete = True
    Application.EnableEvents = previousEvents
    eventsCaptured = False
    Exit Sub

TransactionError:
    errorText = Err.Description
    On Error Resume Next
    If writesStarted And Not commitComplete Then
        Err.Clear
        Application.EnableEvents = False
        If Err.Number <> 0 Then rollbackFailure = "Could not disable events for rollback: " & Err.Description

        Err.Clear
        TxRestoreSnapshot planner, plannerSnapshot
        If Err.Number <> 0 Then rollbackFailure = rollbackFailure & "; PATIENT_PLANNER restore: " & Err.Description

        Err.Clear
        TxRestoreSnapshot weekly, weeklySnapshot
        If Err.Number <> 0 Then rollbackFailure = rollbackFailure & "; PROGRAM_WEEKLY_SLOTS restore: " & Err.Description

        Err.Clear
        TxRestoreSnapshot master, masterSnapshot
        If Err.Number <> 0 Then rollbackFailure = rollbackFailure & "; MASTER restore: " & Err.Description

        Err.Clear
        TxVerifySnapshot planner, plannerSnapshot
        If Err.Number <> 0 Then rollbackFailure = rollbackFailure & "; PATIENT_PLANNER readback: " & Err.Description

        Err.Clear
        TxVerifySnapshot weekly, weeklySnapshot
        If Err.Number <> 0 Then rollbackFailure = rollbackFailure & "; PROGRAM_WEEKLY_SLOTS readback: " & Err.Description

        Err.Clear
        TxVerifySnapshot master, masterSnapshot
        If Err.Number <> 0 Then rollbackFailure = rollbackFailure & "; MASTER readback: " & Err.Description
    End If

    If eventsCaptured Then
        Err.Clear
        Application.EnableEvents = previousEvents
        If Err.Number = 0 Then
            eventsCaptured = False
        Else
            cleanupFailure = "Application.EnableEvents restore: " & Err.Description
        End If
    End If
    On Error GoTo 0

    If commitComplete Then
        If Len(cleanupFailure) = 0 Then Exit Sub
        Err.Raise vbObjectError + 3019, "PersistGroupedPatientProgram", _
            "Grouped patient-program transaction was saved; Excel event-state cleanup failed. Do not retry: " & cleanupFailure
    ElseIf Not writesStarted Then
        If Len(cleanupFailure) = 0 Then
            Err.Raise vbObjectError + 3021, "PersistGroupedPatientProgram", _
                "Grouped patient-program transaction was rejected before workbook writes: " & errorText
        End If
        Err.Raise vbObjectError + 3022, "PersistGroupedPatientProgram", _
            "Grouped patient-program transaction was rejected before writes, but Excel event-state cleanup failed: " & cleanupFailure
    ElseIf Len(rollbackFailure) = 0 And Len(cleanupFailure) = 0 Then
        Err.Raise vbObjectError + 2993, "PersistGroupedPatientProgram", _
            "Grouped patient-program transaction rolled back in memory and all affected snapshots were read back: " & errorText
    Else
        Err.Raise vbObjectError + 3023, "PersistGroupedPatientProgram", _
            "Grouped patient-program rollback could not be verified; workbook state is uncertain. Original failure: " & _
            errorText & "; rollback: " & rollbackFailure & "; cleanup: " & cleanupFailure
    End If
End Sub

'''


def install_patient_program_transaction_module(vbproject) -> None:
    """Install only the isolated native grouped transaction standard module."""
    try:
        component = vbproject.VBComponents(PATIENT_PROGRAM_TRANSACTION_MODULE_NAME)
    except Exception:
        component = None
    if component is None:
        component = vbproject.VBComponents.Add(1)
        component.Name = PATIENT_PROGRAM_TRANSACTION_MODULE_NAME
    code_module = component.CodeModule
    count = int(getattr(code_module, "CountOfLines", 0) or 0)
    if count:
        code_module.DeleteLines(1, count)
    code_module.AddFromString(PATIENT_PROGRAM_TRANSACTION_MODULE_CODE)
