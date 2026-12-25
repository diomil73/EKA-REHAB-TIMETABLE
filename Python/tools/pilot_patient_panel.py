"""Fictional R04C controls and bounded, date-filtered change list."""
BUTTONS = (("ABSENT", "Κατάσταση"), ("CANCEL", "Αναβολή"), ("RESTORE", "Επαναφορά"))
EXTRA = tuple(("R04C"+key, "PilotPatient"+key) for key, _ in BUTTONS)
PANEL = (("Pick", "PatientMark"), ("Undo", "PatientUndo"))
ACTIONS = ("PatientSelected", "PatientAll", "PatientNextDate")
MACROS = set(ACTIONS) | {m for _, m in PANEL} | {m for _, m in EXTRA}

VBA = r'''
Private Sub PatientDayEdit(ByVal kind As String)
    Dim chosen As Range, answer As String, target As String
    If dayBusy Then Exit Sub
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If ActiveSheet.Name <> "THERAPIST_DAILY" Then Exit Sub
    Set chosen = ActiveCell
    If Intersect(chosen, ActiveSheet.Range("B2:J8,B12:J18")) Is Nothing Then GoTo PickCell
    If chosen.HasFormula Or Len(CStr(chosen.Value2)) = 0 Then GoTo PickCell
    target = "HERE"
    If kind = "ABSENT" Then
        answer = InputBox("1 Διακομιδή" & vbCrLf & "2 Προσωρινό εξιτήριο" & vbCrLf & _
            "3 Ιατρική αναβολή ημέρας" & vbCrLf & "4 Ιατρική αναβολή ώρας ή διαστήματος" & vbCrLf & _
            "5 Δεν προσήλθε σε συνεδρία", "Κατάσταση ασθενούς")
        target = "DAY"
        Select Case answer
            Case "1"
                kind = "TRANSFER"
            Case "2"
                kind = "LEAVE"
            Case "3"
                kind = "MEDICAL"
            Case "4", "5"
                kind = IIf(answer = "4", "MEDICAL", "NOSHOW")
                target = Trim$(InputBox("Ώρα έναρξης π.χ. 10:00. Για ιατρικό διάστημα π.χ. 09:50-10:30", _
                    "Επιλογή ώρας", ActiveSheet.Cells(chosen.Row, 1).Text))
                If Not (target Like "##:##" Or (answer = "4" And target Like "##:##-##:##")) Then Exit Sub
            Case Else
                Exit Sub
        End Select
    ElseIf kind = "CANCEL" Then
        kind = "DEPT"
        answer = InputBox("1 Επιλεγμένη συνεδρία" & vbCrLf & "2 ΦΘ" & vbCrLf & _
            "3 Ρομποτική" & vbCrLf & "4 ΦΘ και Ρομποτική" & vbCrLf & "5 Συνεδρία συγκεκριμένης ώρας", _
            "Αναβολή από το τμήμα")
        Select Case answer
            Case "1"
                target = "HERE"
            Case "2"
                target = "PT"
            Case "3"
                target = "ROBOT"
            Case "4"
                target = "BOTH"
            Case "5"
                target = Trim$(InputBox("Ώρα έναρξης θεραπείας π.χ. 10:00"))
                If Not target Like "##:##" Then Exit Sub
            Case Else
                Exit Sub
        End Select
    End If
    RenderPilotDay kind & "|" & chosen.Address(False, False) & "|" & target
    Exit Sub
PickCell:
    MsgBox "Επιλέξτε πρώτα τη συνεδρία ΦΘ.", vbInformation
End Sub

Public Sub PatientNextDate()
    If MsgBox("Προσομοίωση Τρίτης 24/11/2026 ως Σήμερα. Δεν κλείνει η Δευτέρα.", vbYesNo) = vbYes Then RenderPilotDay "ASOF24"
End Sub

Public Sub PatientMark()
    Dim n As Long
    If dayBusy Then Exit Sub
    n = CLng(Right$(CStr(Application.Caller), 1))
    If ActiveSheet.Cells(21 + n, 6).Value2 <> "Ενεργή αλλαγή" Then Exit Sub
    With ActiveSheet.Shapes("R04CPick" & n).TextFrame2.TextRange
        .Text = IIf(.Text = "X", "-", "X")
    End With
End Sub

Public Sub PatientUndo()
    PatientBatch CLng(Right$(CStr(Application.Caller), 1))
End Sub

Public Sub PatientSelected()
    PatientBatch 0
End Sub

Public Sub PatientAll()
    PatientBatch -1
End Sub

Private Sub PatientBatch(ByVal which As Long)
    Dim i As Long, flags As String, selected As Boolean
    If dayBusy Then Exit Sub
    For i = 1 To 8
        selected = which = -1 Or which = i Or (which = 0 And ActiveSheet.Shapes("R04CPick" & i).TextFrame2.TextRange.Text = "X")
        flags = flags & IIf(selected And ActiveSheet.Cells(21 + i, 6).Value2 = "Ενεργή αλλαγή", "1", "0")
    Next i
    If InStr(flags, "1") > 0 Then RenderPilotDay "UNDO|" & flags
End Sub
'''

CHECK = r'''    If UBound(parts) <> 213 Then Err.Raise 5
    If parts(213) <> "R04C" Then Err.Raise 5
    If InStr(dayAction, "|") > 0 Then
        If grid.Shapes("R04Label0").TextFrame2.TextRange.Text <> parts(2) Then Err.Raise 5
        If Left$(dayAction, 5) <> "MOVE|" Then
            If MsgBox(ReadUtf8Text(folder & "\preview.txt"), vbYesNo + vbDefaultButton2 + vbQuestion, "Επιβεβαίωση ημέρας") <> vbYes Then GoTo Done
        End If
    End If
    oldPanel = grid.Range("B22:F29").Value2
    oldTitle = grid.Range("B20").Value2
    For i = 1 To 8
        oldFlags(i) = grid.Shapes("R04CPick" & i).TextFrame2.TextRange.Text
    Next i
    For Each slot In grid.Range("B2:J8,B12:J18").Cells
        oldStrike(slot.Row, slot.Column) = slot.Font.Strikethrough
    Next slot'''

DRAW = r'''    grid.Range("B20").Value2 = "Αλλαγές " & parts(0)
    For r = 22 To 29
        grid.Shapes("R04CPick" & (r - 21)).TextFrame2.TextRange.Text = "-"
        For c = 2 To 6
            grid.Cells(r, c).Value2 = parts(172 + 5 * (r - 22) + c - 2)
        Next c
    Next r
    For Each slot In grid.Range("B2:J8,B12:J18").Cells
        slot.Font.Strikethrough = InStr("," & parts(212) & ",", "," & slot.Address(False, False) & ",") > 0
    Next slot'''

ROLLBACK = r'''        grid.Range("B22:F29").Value2 = oldPanel
        grid.Range("B20").Value2 = oldTitle
        For i = 1 To 8
            grid.Shapes("R04CPick" & i).TextFrame2.TextRange.Text = oldFlags(i)
        Next i
        For Each slot In grid.Range("B2:J8,B12:J18").Cells
            slot.Font.Strikethrough = oldStrike(slot.Row, slot.Column)
        Next slot'''


def source(code):
    code = code.replace("pilot_day_move.py", "pilot_day_patient.py")
    code = code.replace("    Dim previousEvents As Boolean", """    Dim oldPanel As Variant, oldTitle As Variant, oldFlags(1 To 8) As String
    Dim oldStrike(1 To 18, 1 To 10) As Boolean
    Dim previousEvents As Boolean""")
    code = code.replace("    If UBound(parts) <> 171 Then Err.Raise 5", CHECK)
    code = code.replace("    grid.Activate", DRAW+"\n    grid.Activate")
    code = code.replace("        logCells.ClearContents", ROLLBACK+"\n        logCells.ClearContents")
    if any(code.count(fragment) != 1 for fragment in (CHECK, DRAW, ROLLBACK)):
        raise ValueError("Unexpected R04B bridge")
    code += "\n" + VBA
    for (key, _), (_, macro) in zip(BUTTONS, EXTRA):
        code += f'\nPublic Sub {macro}()\n    PatientDayEdit "{key}"\nEnd Sub\n'
    return code.strip()
