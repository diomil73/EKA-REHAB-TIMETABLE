"""R03 uses the installed form designers. Only the fictional copy receives these handlers."""
import re

from rehab_excel.therapist_registration_form_vba import THERAPIST_FORM_CODE, THERAPIST_FORM_NAME
from rehab_excel.student_registration_form_vba import STUDENT_FORM_CODE, STUDENT_FORM_NAME

MODULE = "modPilotStaff"
EXTRA = (("CommandButton", "cmdDemo"), ("ComboBox", "cboLeave"), ("CommandButton", "cmdLeave"))


# Do not repurpose the old disabled registration commands. Their designer
# names and case formatting are not the interface of the R02 pilot.
BUTTONS = (("cmdPilotStaffPT", "Φυσικοθεραπευτές", THERAPIST_FORM_NAME, 200),
           ("cmdPilotStaffStudent", "Φοιτητές", STUDENT_FORM_NAME, 246))


def check_menu_controls(names, *, installed):
    keys = [name.casefold() for name in names]
    required = {"cmdpatient", "cmdeditpatient", "cmdpilotprogramme", "cmdclose"}
    if not required.issubset(keys) or len(keys) != len(set(keys)):
        raise ValueError("Missing or duplicate R02 menu controls")
    for name, *_ in BUTTONS:
        if (name.casefold() in keys) != installed:
            raise ValueError("Unexpected R03 control inventory: " + name)


def menu_source(old):
    """Extend only the R02 initializer and append two independent modal handlers."""
    text = old.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    for name, *_ in BUTTONS:
        if name.casefold() in text.casefold():
            raise ValueError("R03 staff menu already present: " + name)
    starts = list(re.finditer(
        r"(?im)^[ \t]*Private[ \t]+Sub[ \t]+UserForm_Initialize\([ \t]*\)[ \t]*$", text))
    if len(starts) != 1:
        raise ValueError("R02 menu initialization not unique")
    pos = starts[0].end()
    end = re.search(r"(?im)^[ \t]*End[ \t]+Sub[ \t]*$", text[pos:])
    if end is None:
        raise ValueError("Unterminated R02 menu initialization")
    insert = pos + end.start()
    init = text[pos:insert]
    if (re.search(r"(?im)^[ \t]*(?:Private|Public|End)[ \t]+(?:Sub|Function)\b", init)
            or len(re.findall(r"(?im)^[ \t]*With[ \t]+cmdPilotProgramme[ \t]*$", init)) != 1
            or len(re.findall(r'(?im)^[ \t]*Me\.Caption[ \t]*=[ \t]*"DIOMIL - FICTIONAL PILOT 02"[ \t]*$', init)) != 1):
        raise ValueError("Expected the accepted R02 programme menu")
    layout = ['    Me.Caption = "DIOMIL - FICTIONAL PILOT 03"', '    Me.Height = 395']
    handlers = []
    for name, caption, form, top in BUTTONS:
        layout.append(f'''    With {name}
        .Caption = "{caption}"
        .Left = cmdPatient.Left
        .Top = {top}
        .Width = cmdPatient.Width
        .Height = cmdPatient.Height
        .Font.Size = 11
        .Font.Bold = True
        .Enabled = True
        .Visible = True
    End With''')
        handlers.append(f'''Private Sub {name}_Click()
    On Error GoTo Failed
    {form}.Show vbModal
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "{caption}"
End Sub''')
    layout.append("    cmdClose.Top = 305")
    return text[:insert] + "\n".join(layout) + "\n" + text[insert:] + "\n\n" + "\n\n".join(handlers)


def form_source(student):
    base = STUDENT_FORM_CODE if student else THERAPIST_FORM_CODE
    source = base[:base.index("Private Function ValidateForm()")]
    if student:
        source = source.replace("Νέος φοιτητής", "Μητρώο φοιτητών")
        source = source.replace(".Height = 500", ".Height = 532").replace(".Left = 105", ".Left = 20")
        source = source.replace(".Left = 250", ".Left = 330")
        request = '''    If InStr(txtDisplayName.Text & txtPlacementStart.Text & txtPlacementEnd.Text, "|") > 0 Then
        MsgBox "Ο χαρακτήρας | δεν επιτρέπεται.", vbExclamation
        Exit Sub
    End If
    request = "ADD_STUDENT|" & Trim$(txtDisplayName.Text) & "|" & Trim$(txtPlacementStart.Text) & "|" & _
              Trim$(txtPlacementEnd.Text) & "|" & Trim$(cboSupervisor.Value) & "|" & _
              IIf(chkReplacement.Value, "1", "0") & "|" & IIf(chkRobotic.Value, "1", "0")'''
        demo = '''    On Error GoTo MissingPT
    cboSupervisor.Value = "DEMO PT 02"
    txtDisplayName.Text = "DEMO STUDENT 01"
    txtPlacementStart.Text = "02/11/2026"
    txtPlacementEnd.Text = "29/01/2027"
    chkReplacement.Value = True
    chkRobotic.Value = False
    Exit Sub
MissingPT:
    MsgBox "Καταχωρίστε πρώτα τον DEMO PT 02.", vbExclamation'''
        action, caption, sheet, top, bottom = "END_STUDENT", "Λήξη πρακτικής", "STUDENTS", 408, 458
        label = 'CStr(ws.Cells(i, 2).Value2) & "  [" & CStr(ws.Cells(i, 1).Value2) & "]"'
        eligible = 'ws.Cells(i, 4).Value2 >= CDbl(DateSerial(2026, 11, 23))'
    else:
        source = source.replace(".Height = 260", ".Height = 300").replace(".Left = 82", ".Left = 15")
        source = source.replace(".Left = 220", ".Left = 296").replace(".Width = 170", ".Width = 130")
        source = source.replace("Έλεγχος και preview", "Αποθήκευση").replace("Νέος θεραπευτής", "Μητρώο φυσικοθεραπευτών")
        source = source.replace("Ο θεραπευτής θα προστεθεί με ασφαλές preview στο SETTINGS / THERAPISTS_FTH.",
                                "Η εγγραφή προσθέτει τον φυσικοθεραπευτή στις επιλογές προγράμματος και εποπτείας.")
        request = '''    If InStr(txtDisplayName.Text, "|") > 0 Then
        MsgBox "Ο χαρακτήρας | δεν επιτρέπεται.", vbExclamation
        Exit Sub
    End If
    request = "ADD_PT|" & Trim$(txtDisplayName.Text)'''
        demo = '    txtDisplayName.Text = "DEMO PT 02"'
        action, caption, sheet, top, bottom = "RETIRE_PT", "Αποχώρηση ΦΘ", "SETTINGS", 175, 220
        label = 'CStr(ws.Cells(i, 1).Value2)'
        eligible = 'Len(Trim$(CStr(ws.Cells(i, 1).Value2))) > 0'
    source = source.replace("    txtDisplayName.SetFocus", f'''    cmdDemo.Caption = "Στοιχεία δοκιμής"
    cmdDemo.Move 148, {top}, 140, 32
    cboLeave.Move 15, {bottom}, 255, 24
    cboLeave.ColumnCount = 2
    cboLeave.ColumnWidths = "235 pt;0 pt"
    cmdLeave.Caption = "{caption}"
    cmdLeave.Move 280, {bottom}, 145, 26
    LoadLeaveChoices
    txtDisplayName.SetFocus''')
    return source + f'''Private Sub LoadLeaveChoices()
    Dim ws As Worksheet, i As Long
    Set ws = ThisWorkbook.Worksheets("{sheet}")
    cboLeave.Clear
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If {eligible} Then
            cboLeave.AddItem {label}
            cboLeave.List(cboLeave.ListCount - 1, 1) = CStr(ws.Cells(i, 1).Value2)
        End If
    Next i
    cmdLeave.Enabled = (cboLeave.ListCount > 0)
End Sub

Private Sub cmdDemo_Click()
{demo}
End Sub

Private Sub cmdSave_Click()
    Dim request As String
{request}
    If PilotStaffSave(request) Then Unload Me
End Sub

Private Sub cmdLeave_Click()
    If cboLeave.ListIndex < 0 Then
        MsgBox "Επιλέξτε όνομα από την κάτω λίστα.", vbInformation
        Exit Sub
    End If
    If MsgBox("{caption} από 23/11/2026 για " & cboLeave.Text & " με διατήρηση ιστορικού;", _
              vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    If PilotStaffSave("{action}|" & CStr(cboLeave.List(cboLeave.ListIndex, 1))) Then Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub'''


def worker_source(python):
    if any(c in python for c in '"%\r\n'):
        raise ValueError("Unexpected Python path")
    helpers = THERAPIST_FORM_CODE[THERAPIST_FORM_CODE.index("Private Sub WriteUtf8Text"):
                                  THERAPIST_FORM_CODE.index("Private Sub cmdCancel_Click")]
    return WORKER.replace("@PYTHON@", python) + "\n" + helpers.strip()


WORKER = r'''Option Explicit
Private staffLocked As Boolean

Public Function PilotStaffSave(ByVal request As String) As Boolean
    Dim fso As Object, folder As String, job As String, q As String, commandLine As String
    Dim rc As Long, previousEvents As Boolean, writes As Boolean, attempted As Boolean
    Dim parts As Variant, fields As Variant, op As String, n As Long, h As Long
    Dim ws As Worksheet, history As Worksheet, target As Range, logCells As Range
    Dim savedFormats() As String, logFormats(1 To 4) As String
    Dim oldValues As Variant, lastRow As Long, i As Long, reason As String
    previousEvents = Application.EnableEvents
    On Error GoTo Failed
    If staffLocked Or ThisWorkbook.ReadOnly Then Err.Raise 5, , "Απαιτείται επανέλεγχος του βιβλίου."
    If ThisWorkbook.Worksheets("_DIOMIL_SYNTHETIC_PROVENANCE").Range("B1").Value2 <> "NO_CLINICAL_SOURCE" Then Err.Raise 5
    If Not ThisWorkbook.Name Like "DIOMIL_FUNCTIONAL_PILOT_????????????.xlsm" Then Err.Raise 5
    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = ThisWorkbook.Path & "\R03_" & fso.GetTempName
    job = fso.GetAbsolutePathName(ThisWorkbook.Path & "\..\..\Python\tools\pilot_staff_check.py")
    If Not fso.FileExists(job) Then Err.Raise 5, , "Δεν βρέθηκε ο έλεγχος μητρώου."
    fso.CreateFolder folder
    Application.EnableEvents = False
    ThisWorkbook.Worksheets("PATIENT_PLANNER").Calculate
    ThisWorkbook.SaveCopyAs folder & "\before.xlsm"
    WriteUtf8Text folder & "\request.txt", request
    q = Chr$(34)
    commandLine = q & "@PYTHON@" & q & " " & q & job & q & " " & q & folder & q
    rc = CreateObject("WScript.Shell").Run(commandLine, 0, True)
    If rc <> 0 Then
        If fso.FileExists(folder & "\error.txt") Then Err.Raise 5, , ReadUtf8Text(folder & "\error.txt")
        Err.Raise 5, , "Αποτυχία ελέγχου στον φάκελο " & folder
    End If
    parts = Split(ReadUtf8Text(folder & "\plan.txt"), vbTab)
    fields = Split(request, "|")
    op = fields(0)
    If parts(0) <> op Then Err.Raise 5
    n = CLng(parts(1))
    h = CLng(parts(2))
    Set history = ThisWorkbook.Worksheets("PILOT_STAFF_LOG")
    If n < 2 Or h <> history.Cells(history.Rows.Count, 1).End(xlUp).Row + 1 Then Err.Raise 5
    Set logCells = history.Cells(h, 1).Resize(1, 4)
    If Application.CountA(logCells) <> 0 Then Err.Raise 5
    If op = "ADD_PT" Or op = "RETIRE_PT" Then
        Set ws = ThisWorkbook.Worksheets("SETTINGS")
    Else
        Set ws = ThisWorkbook.Worksheets("STUDENTS")
    End If
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Select Case op
        Case "ADD_PT", "ADD_STUDENT"
            If n <> lastRow + 1 Then Err.Raise 5
            Set target = ws.Cells(n, 1).Resize(1, IIf(op = "ADD_PT", 1, 7))
            If Application.CountA(target) <> 0 Then Err.Raise 5
            If op = "ADD_STUDENT" Then
                If UBound(parts) <> 9 Then Err.Raise 5
                If parts(4) <> fields(1) Or parts(7) <> fields(4) Then Err.Raise 5
            End If
        Case "RETIRE_PT", "END_STUDENT"
            If n > lastRow Or CStr(ws.Cells(n, 1).Value2) <> fields(1) Then Err.Raise 5
            If op = "RETIRE_PT" Then
                Set target = ws.Cells(n, 1).Resize(lastRow - n + 1, 1)
            Else
                Set target = ws.Cells(n, 4)
                If CLng(parts(3)) <> CLng(DateSerial(2026, 11, 22)) Then Err.Raise 5
            End If
        Case Else
            Err.Raise 5
    End Select
    If target.HasFormula Or logCells.HasFormula Then Err.Raise 5
    ReDim savedFormats(1 To target.Cells.Count)
    For i = 1 To target.Cells.Count
        savedFormats(i) = target.Cells(i).NumberFormat
    Next i
    For i = 1 To 4
        logFormats(i) = logCells.Cells(i).NumberFormat
    Next i
    oldValues = target.Value2
    writes = True
    Select Case op
        Case "ADD_PT"
            target.NumberFormat = "@"
            target.Value2 = fields(1)
        Case "ADD_STUDENT"
            target.NumberFormat = "@"
            For i = 1 To 7
                If i = 3 Or i = 4 Then
                    target.Cells(1, i).NumberFormat = "dd/mm/yyyy"
                    target.Cells(1, i).Value2 = CLng(parts(i + 2))
                Else
                    target.Cells(1, i).Value2 = parts(i + 2)
                End If
            Next i
        Case "END_STUDENT"
            target.Value2 = CLng(parts(3))
        Case "RETIRE_PT"
            For i = n To lastRow - 1
                ws.Cells(i, 1).Value2 = ws.Cells(i + 1, 1).Value2
            Next i
            ws.Cells(lastRow, 1).ClearContents
    End Select
    logCells.NumberFormat = "@"
    logCells.Cells(1, 1).Value2 = "2026-11-23"
    logCells.Cells(1, 2).Value2 = op
    logCells.Cells(1, 3).Value2 = request
    logCells.Cells(1, 4).Value2 = fso.GetFileName(folder)
    ThisWorkbook.SaveCopyAs folder & "\staged.xlsm"
    rc = CreateObject("WScript.Shell").Run(commandLine & " --staged", 0, True)
    If rc <> 0 Then
        If fso.FileExists(folder & "\error.txt") Then Err.Raise 5, , ReadUtf8Text(folder & "\error.txt")
        Err.Raise 5, , "Αποτυχία επαλήθευσης πριν από την αποθήκευση. Φάκελος " & folder
    End If
    attempted = True
    ThisWorkbook.Save
    If Not ThisWorkbook.Saved Then Err.Raise 5
    Application.EnableEvents = previousEvents
    PilotStaffSave = True
    If op = "ADD_STUDENT" Then
        MsgBox "Η εγγραφή αποθηκεύτηκε. Κωδικός φοιτητή " & parts(3), vbInformation, "Μητρώο"
    Else
        MsgBox "Η αλλαγή αποθηκεύτηκε.", vbInformation, "Μητρώο"
    End If
    Exit Function
Failed:
    reason = Err.Description
    On Error Resume Next
    If attempted Then
        staffLocked = True
        reason = "Αβέβαιη αποθήκευση. Κλείστε χωρίς νέα αποθήκευση και διατηρήστε τον φάκελο " & folder
    ElseIf writes Then
        target.Value2 = oldValues
        logCells.ClearContents
        For i = 1 To target.Cells.Count
            target.Cells(i).NumberFormat = savedFormats(i)
        Next i
        For i = 1 To 4
            logCells.Cells(i).NumberFormat = logFormats(i)
        Next i
    End If
    Application.EnableEvents = previousEvents
    MsgBox reason, vbExclamation, "Μητρώο"
End Function
'''
