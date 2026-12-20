"""Small modal R02 editor. Reuse the canonical single-treatment writer and renderer."""
from rehab_excel.patient_program_form_vba import PATIENT_PROGRAM_FORM_CODE as BASE

FORM = "frmPilotProgramme"
CONTROLS = (
    ("Label", "lblPatient", "Ασθενής", 18, 19, 110, 20),
    ("ComboBox", "cboPatient", "", 138, 16, 300, 23),
    ("Label", "lblKind", "Θεραπεία", 18, 57, 110, 20),
    ("ComboBox", "lstTreatments", "", 138, 54, 300, 23),
    ("Label", "lblDays", "Ημέρες", 18, 95, 110, 20),
    ("ComboBox", "cboDays", "", 138, 92, 300, 23),
    ("Label", "lblTime", "Ώρα", 18, 133, 110, 20),
    ("ComboBox", "cboTime", "", 138, 130, 300, 23),
    ("Label", "lblProvider", "Θεραπευτής", 18, 171, 110, 20),
    ("ComboBox", "cboProvider", "", 138, 168, 300, 23),
    ("Label", "lblStatus", "", 18, 210, 420, 42),
    ("CommandButton", "cmdClose", "Κλείσιμο", 18, 263, 125, 32),
    ("CommandButton", "cmdSaveProgram", "Αποθήκευση προγράμματος", 183, 263, 255, 32),
)


def menu_source(old):
    body, sep, tail = old.replace("\r\n", "\n").replace("\r", "\n").partition("Private Sub UserForm_Initialize()")
    if not sep or "cmdPilotProgramme" in old:
        raise ValueError("Unexpected R01 menu")
    pos = tail.index("End Sub")
    return body + sep + tail[:pos] + '''    Me.Caption = "DIOMIL - FICTIONAL PILOT 02"
    Me.Height = 320
    cmdPatient.Top = 62
    cmdEditPatient.Top = 108
    With cmdPilotProgramme
        .Caption = "Πρόγραμμα θεραπείας"
        .Left = cmdPatient.Left
        .Width = cmdPatient.Width
        .Height = cmdPatient.Height
        .Top = 154
        .Font.Size = 11
        .Font.Bold = True
        .Visible = True
        .Enabled = True
    End With
    cmdClose.Top = 215
''' + tail[pos:].rstrip() + '''

Private Sub cmdPilotProgramme_Click()
    On Error GoTo Failed
    frmPilotProgramme.Show vbModal
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Πρόγραμμα θεραπείας"
End Sub'''


UI = r'''Option Explicit
Private mPatientId As String
Private mDraftTimes As Object, mDraftDays As Object, mDraftProviders As Object
Private mBusy As Boolean

Private Sub FillList(ByVal box As Object, ByVal col As Long)
    Dim ws As Worksheet, i As Long, item As String
    Set ws = ThisWorkbook.Worksheets("SETTINGS")
    box.Clear
    For i = 2 To ws.Cells(ws.Rows.Count, col).End(xlUp).Row
        item = Trim$(CStr(ws.Cells(i, col).Value2))
        If col = 2 And IsNumeric(ws.Cells(i, col).Value2) Then item = Format$(ws.Cells(i, col).Value2, "hh:mm")
        If Len(item) > 0 Then box.AddItem item
    Next i
End Sub

Private Sub UserForm_Initialize()
    Dim ws As Worksheet, i As Long
    mBusy = True
    Me.Caption = "Πρόγραμμα θεραπείας | Εβδομαδιαία ώρα"
    Me.Width = 470
    Me.Height = 345
    cboPatient.ColumnCount = 3
    cboPatient.ColumnWidths = "290 pt;0 pt;0 pt"
    Set ws = ThisWorkbook.Worksheets("PATIENTS")
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If CStr(ws.Cells(i, 6).Value2) = "Εσωτερικός" And Len(CStr(ws.Cells(i, 1).Value2)) > 0 Then
            cboPatient.AddItem CStr(ws.Cells(i, 3).Value2) & "  [" & CStr(ws.Cells(i, 1).Value2) & "]"
            cboPatient.List(cboPatient.ListCount - 1, 1) = CStr(ws.Cells(i, 1).Value2)
            cboPatient.List(cboPatient.ListCount - 1, 2) = CStr(i)
        End If
    Next i
    lstTreatments.AddItem "ΦΘ"
    lstTreatments.AddItem "Εργο"
    FillList cboDays, 4
    FillList cboTime, 2
    lstTreatments.ListIndex = 0
    mBusy = False
    lblStatus.Caption = "Επιλέξτε ασθενή και θεραπεία."
End Sub

Private Sub cboPatient_Change()
    LoadSlot
End Sub

Private Sub lstTreatments_Change()
    LoadSlot
End Sub

Private Sub LoadSlot()
    Dim ws As Worksheet, r As Long, col As Long, kind As String
    If mBusy Then Exit Sub
    mPatientId = ""
    cboDays.ListIndex = -1
    cboTime.ListIndex = -1
    cboProvider.Clear
    If cboPatient.ListIndex < 0 Or lstTreatments.ListIndex < 0 Then Exit Sub
    kind = lstTreatments.Value
    Set ws = ThisWorkbook.Worksheets("PATIENT_PLANNER")
    r = FindPlannerPatientRow(ws, CStr(cboPatient.List(cboPatient.ListIndex, 1)))
    If r < 2 Then Err.Raise 5, , "Δεν βρέθηκε μοναδικός ασθενής."
    FillList cboProvider, IIf(kind = "ΦΘ", 1, 10)
    If cboProvider.ListCount = 1 Then cboProvider.ListIndex = 0
    col = FindPlannerHeader(ws, kind & "_Ώρα")
    If Len(CStr(ws.Cells(r, col).Value2)) > 0 Then
        cboTime.Value = Format$(ws.Cells(r, col).Value2, "hh:mm")
        cboDays.Value = CStr(ws.Cells(r, FindPlannerHeader(ws, kind & "_Ημέρες")).Value2)
        cboProvider.Value = CStr(ws.Cells(r, FindPlannerHeader(ws, kind & "_Θεραπευτής")).Value2)
        lblStatus.Caption = "Υπάρχουσα ώρα. Η αποθήκευση θα ενημερώσει την ίδια θεραπεία."
    Else
        lblStatus.Caption = "Νέα θεραπεία. Επιλέξτε ημέρες και ώρα."
    End If
    mPatientId = CStr(cboPatient.List(cboPatient.ListIndex, 1))
End Sub

Private Function IsIncluded(ByVal kind As String) As Boolean
    IsIncluded = (kind = lstTreatments.Value)
End Function

Private Function SupportsProvider(ByVal kind As String) As Boolean
    SupportsProvider = True
End Function

Private Function RequiresProvider(ByVal kind As String) As Boolean
    RequiresProvider = True
End Function

Private Sub SaveValidationCopy(ByVal snap As String)
    Dim previousEvents As Boolean, reason As String
    previousEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    ThisWorkbook.Worksheets("PATIENT_PLANNER").Calculate
    ThisWorkbook.SaveCopyAs snap
    Application.EnableEvents = previousEvents
    Exit Sub
Failed:
    reason = Err.Description
    Application.EnableEvents = previousEvents
    Err.Raise 5, , reason
End Sub

Private Function ValidatedKey() As String
    Dim fso As Object, shell As Object, folder As String, snap As String, command As String
    Dim rc As Long, result As Object, q As String, job As String
    Dim selectedRow As Long, settings As Worksheet
    selectedRow = CLng(cboPatient.List(cboPatient.ListIndex, 2))
    If CStr(ThisWorkbook.Worksheets("PATIENTS").Cells(selectedRow, 1).Value2) <> mPatientId Then Err.Raise 5
    Set settings = ThisWorkbook.Worksheets("SETTINGS")
    If CStr(settings.Cells(2 + cboDays.ListIndex, 4).Value2) <> cboDays.Value Then Err.Raise 5
    If CStr(settings.Cells(2 + cboProvider.ListIndex, IIf(lstTreatments.ListIndex = 0, 1, 10)).Value2) <> cboProvider.Value Then Err.Raise 5
    If Format$(settings.Cells(2 + cboTime.ListIndex, 2).Value, "hh:mm") <> cboTime.Value Then Err.Raise 5
    If ThisWorkbook.ReadOnly Then Err.Raise 5, , "Το βιβλίο είναι μόνο για ανάγνωση."
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set shell = CreateObject("WScript.Shell")
    folder = ThisWorkbook.Path & "\R02_" & fso.GetTempName
    fso.CreateFolder folder
    snap = folder & "\before.xlsm"
    job = fso.GetAbsolutePathName(ThisWorkbook.Path & "\..\..\Python\tools\pilot_program_check.py")
    If Not fso.FileExists(job) Then Err.Raise 5, , "Δεν βρέθηκε ο έλεγχος προγράμματος."
    SaveValidationCopy snap
    q = Chr$(34)
    command = q & "@PYTHON@" & q & " " & q & job & q & " " & q & snap & q & " " & _
        CStr(CLng(cboPatient.List(cboPatient.ListIndex, 2))) & " " & CStr(lstTreatments.ListIndex) & " " & _
        CStr(cboDays.ListIndex) & " " & CStr(cboTime.ListIndex) & " " & CStr(cboProvider.ListIndex)
    rc = shell.Run(command, 0, True)
    If rc = 12 Then Err.Raise 5, , "Σύγκρουση ή μη διαθέσιμη ώρα. Επιλέξτε άλλη ώρα ή ημέρες."
    If rc <> 0 Then Err.Raise 5, , "Έλεγχος προγράμματος " & CStr(rc) & " - " & folder
    Set result = fso.OpenTextFile(folder & "\assignment.txt", 1)
    ValidatedKey = result.ReadAll
    result.Close
    If Left$(ValidatedKey, 11) <> "assignment:" Then Err.Raise 5, , "Μη έγκυρο αναγνωριστικό."
End Function

Private Sub cmdSaveProgram_Click()
    Dim kind As String
    If mBusy Then Exit Sub
    On Error GoTo Failed
    If Len(mPatientId) = 0 Or cboDays.ListIndex < 0 Or cboTime.ListIndex < 0 Or cboProvider.ListIndex < 0 Then _
        Err.Raise 5, , "Συμπληρώστε όλα τα πεδία."
    mBusy = True
    kind = lstTreatments.Value
    Set mDraftTimes = CreateObject("Scripting.Dictionary")
    Set mDraftDays = CreateObject("Scripting.Dictionary")
    Set mDraftProviders = CreateObject("Scripting.Dictionary")
    mDraftTimes(kind) = cboTime.Value
    mDraftDays(kind) = cboDays.Value
    mDraftProviders(kind) = cboProvider.Value
    lblStatus.Caption = "Έλεγχος διαθεσιμότητας..."
    Me.Repaint
    SavePatientProgramAtomic
    mBusy = False
    Exit Sub
Failed:
    lblStatus.Caption = Err.Description
    mBusy = False
    MsgBox lblStatus.Caption, vbExclamation, "Πρόγραμμα θεραπείας"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
'''

PREPARE = r'''    Dim ids As Worksheet, idRow As Long, added As Boolean, assignment As String
    Dim idx As Long, saveAttempted As Boolean
    assignment = ValidatedKey()
    Set ids = ThisWorkbook.Worksheets("RECURRING_ASSIGNMENT_IDS")
    For idx = 2 To ids.Cells(ids.Rows.Count, 1).End(xlUp).Row
        If CStr(ids.Cells(idx, 2).Value2) = mPatientId And CStr(ids.Cells(idx, 3).Value2) = lstTreatments.Value Then
            If CStr(ids.Cells(idx, 1).Value2) <> assignment Or idRow > 0 Then Err.Raise 5, , "Ασυμφωνία ταυτότητας."
            idRow = idx
        End If
    Next idx
    If idRow = 0 Then
        idRow = ids.Cells(ids.Rows.Count, 1).End(xlUp).Row + 1
        If Application.CountA(ids.Range("A" & idRow & ":C" & idRow)) <> 0 Then Err.Raise 5
    End If

'''
FINISH = r'''    If Len(CStr(ids.Cells(idRow, 1).Value2)) = 0 Then
        added = True
        ids.Cells(idRow, 1).Value2 = assignment
        ids.Cells(idRow, 2).NumberFormat = "@"
        ids.Cells(idRow, 2).Value2 = mPatientId
        ids.Cells(idRow, 3).Value2 = lstTreatments.Value
    End If
    If CStr(ids.Cells(idRow, 1).Value2) <> assignment Or CStr(ids.Cells(idRow, 2).Value2) <> mPatientId Or _
       CStr(ids.Cells(idRow, 3).Value2) <> lstTreatments.Value Then Err.Raise 5, , "Αποτυχία ελέγχου ταυτότητας."
    RefreshMasterPatientProgram mPatientId
    saveAttempted = True
    ThisWorkbook.Save
    If Not ThisWorkbook.Saved Then Err.Raise 5, , "Η αποθήκευση χρειάζεται έλεγχο."'''


def form_source(python):
    if any(c in python for c in '"%\r\n'):
        raise ValueError("Unexpected Python executable path")
    helpers = BASE[BASE.index("Private Function DraftValue("):BASE.index("Private Function IsIncluded(")]
    worker = BASE[BASE.index("Private Function FindPlannerHeader("):BASE.index("Private Sub cmdSaveProgram_Click()")]
    start = worker.index("    SaveCurrentDraft")
    end = worker.index('    Set ws = ThisWorkbook.Worksheets("PATIENT_PLANNER")', start)
    # This modal editor only exposes a single selected treatment. The bridge
    # rejects ALL grouped rows, including a single existing weekly row.
    worker = worker[:start] + PREPARE + worker[end:]
    if worker.count("    ThisWorkbook.Save") != 1 or worker.count("        RestoreSnapshots ws, oldValues, oldFormats") != 1:
        raise ValueError("Unexpected canonical single-treatment save routine")
    worker = worker.replace("    ThisWorkbook.Save", FINISH)
    worker = worker.replace("        RestoreSnapshots ws, oldValues, oldFormats",
                            '''        If added Then ids.Range("A" & idRow & ":C" & idRow).ClearContents
        RestoreSnapshots ws, oldValues, oldFormats''')
    worker = worker.replace("    If eventsCaptured Then Application.EnableEvents = previousEvents",
                            '''    If writesStarted Then RefreshMasterPatientProgram mPatientId
    If saveAttempted Then
        cmdSaveProgram.Enabled = False
        errorText = errorText & " Κλείστε χωρίς άλλη αποθήκευση και ελέγξτε το αρχείο."
    End If
    If eventsCaptured Then Application.EnableEvents = previousEvents''')
    return UI.replace("@PYTHON@", python) + "\n" + helpers + worker
