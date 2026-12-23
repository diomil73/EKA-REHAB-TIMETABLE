"""Fictional R04 controls. Use the existing pilot host and workbook owner Save."""
from rehab_excel.master_toolbar_vba import _add_navigation_button
from tools import pilot_day_check as day
from tools.pilot_staff_forms import THERAPIST_FORM_CODE

MODULE = "modPilotDay"
ACTIONS = (*day.ACTIONS, "REFRESH")
MACROS = tuple("PilotDay" + action.title() for action in ACTIONS)
ALLOWED = ((day.r1.MASTER_ALLOWED - {"ToolbarTherapistDaily"}) | {MACROS[0]},
           day.r1.THERAPIST_ALLOWED | set(MACROS))


def source(python):
    day.require(not any(c in python for c in '"%\r\n'), "Unexpected interpreter path")
    helpers = THERAPIST_FORM_CODE[THERAPIST_FORM_CODE.index("Private Sub WriteUtf8Text"):
                                  THERAPIST_FORM_CODE.index("Private Sub cmdCancel_Click")]
    public = "\n\n".join(f'Public Sub {macro}()\n    RenderPilotDay "{action}"\nEnd Sub'
                         for macro, action in zip(MACROS, ACTIONS))
    return VBA.replace("@PUBLIC@", public).replace("@PYTHON@", python) + "\n\n" + helpers.strip()


def layout(ws, filename):
    day.require(not ws.ProtectContents and not ws.ProtectDrawingObjects, "Daily grid is protected")
    ws.Range("A:A").ColumnWidth = 11
    ws.Range("B:C").ColumnWidth = 32
    ws.Range("A1:C8").HorizontalAlignment = -4108
    ws.Range("A1:C8").VerticalAlignment = -4108
    ws.Range("A1:C8").Font.Name = "Calibri"
    ws.Range("A1:C8").Font.Size = 11
    ws.Range("A1:C8").RowHeight = 38
    ws.Range("A1:C1").Interior.Color = 0x604529
    ws.Range("A1:C1").Font.Color = 0xFFFFFF
    ws.Range("A1:C1").Font.Bold = True
    ws.Range("A2:A8").NumberFormat = "hh:mm"
    ws.Range("A2:A8").Font.Bold = True
    ws.Range("B2:C8").WrapText = True
    for row in range(2, 9):
        ws.Range(f"A{row}:C{row}").Interior.Color = 0xF9F5ED if row % 2 == 0 else 0xFFFFFF
    for addr in ("B2:J8", "B12:J18"):
        area = ws.Range(addr)
        day.require(area.HasFormula in (False, 0) and area.MergeCells in (False, 0), "Unexpected daily formulas or merges")
        area.NumberFormat = "@"
    left = float(ws.Range("D1").Left) + 10
    for index, (caption, macro) in enumerate(zip((*day.LABELS, "Ανανέωση"), MACROS)):
        _add_navigation_button(ws, name="R04Button" + str(index), caption=caption,
            macro=day.r1.bind_pilot_action(macro, ALLOWED[1], filename),
            left=left + (index % 2)*115, top=94 + (index//2)*36, width=109)
    for i, caption in enumerate(("Ημερήσιο πρόγραμμα", "Επιλέξτε ημέρα")):
        name = "R04Label" + str(i)
        _add_navigation_button(ws, name=name, caption=caption, macro="", left=left, top=6+34*i, width=224)
        label = ws.Shapes(name)
        label.TextFrame2.TextRange.Font.Size = 12 if i == 0 else 10
        label.Fill.ForeColor.RGB = 0xE2F3DE
    for i, name in enumerate(("ekaToolbar_BackToMaster", "ekaToolbar_ExitApp")):
        shape = ws.Shapes(name)
        shape.Left = left + 115*i
        shape.Top = 222
        shape.Width = 109


VBA = r'''Option Explicit
Private dayBusy As Boolean

@PUBLIC@

Private Sub RenderPilotDay(ByVal dayAction As String)
    Dim previousEvents As Boolean, previousScreen As Boolean, writing As Boolean
    Dim fso As Object, folder As String, job As String, q As String, commandLine As String
    Dim parts As Variant, rc As Long, why As String, grid As Worksheet, history As Worksheet
    Dim logCells As Range, oldTop As Variant, oldBottom As Variant, n As Long
    Dim i As Long, r As Long, c As Long, v As String, slot As Range
    Dim labels(0 To 6) As String, oldText(0 To 6) As String
    If dayBusy Then Exit Sub
    dayBusy = True
    previousEvents = Application.EnableEvents
    previousScreen = Application.ScreenUpdating
    On Error GoTo Failed
    If ThisWorkbook.ReadOnly Then Err.Raise 5, , "Απαιτείται επεξεργάσιμο βιβλίο."
    If ThisWorkbook.Worksheets("_DIOMIL_SYNTHETIC_PROVENANCE").Range("B1").Value2 <> "NO_CLINICAL_SOURCE" Then Err.Raise 5
    If Not ThisWorkbook.Name Like "DIOMIL_FUNCTIONAL_PILOT_????????????.xlsm" Then Err.Raise 5
    Set grid = ThisWorkbook.Worksheets("THERAPIST_DAILY")
    Set history = ThisWorkbook.Worksheets("PILOT_DAY_VIEWS")
    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = ThisWorkbook.Path & "\R04_" & fso.GetTempName
    job = fso.GetAbsolutePathName(ThisWorkbook.Path & "\..\..\Python\tools\pilot_day_check.py")
    If Not fso.FileExists(job) Then Err.Raise 5, , "Δεν βρέθηκε ο έλεγχος προγράμματος."
    fso.CreateFolder folder
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ThisWorkbook.Worksheets("PATIENT_PLANNER").Calculate
    ThisWorkbook.Worksheets("MASTER_SCHEDULE").Calculate
    ThisWorkbook.SaveCopyAs folder & "\before.xlsm"
    WriteUtf8Text folder & "\request.txt", dayAction
    q = Chr$(34)
    commandLine = q & "@PYTHON@" & q & " " & q & job & q & " " & q & folder & q
    rc = CreateObject("WScript.Shell").Run(commandLine, 0, True)
    If rc <> 0 Then
        If fso.FileExists(folder & "\error.txt") Then Err.Raise 5, , ReadUtf8Text(folder & "\error.txt")
        Err.Raise 5, , "Αποτυχία ανάγνωσης προγράμματος."
    End If
    parts = Split(ReadUtf8Text(folder & "\plan.txt"), vbTab)
    If UBound(parts) <> 135 Then Err.Raise 5
    If parts(135) <> "END" Then Err.Raise 5
    n = history.Cells(history.Rows.Count, 1).End(xlUp).Row + 1
    Set logCells = history.Cells(n, 1).Resize(1, 4)
    If Application.CountA(logCells) <> 0 Then Err.Raise 5
    oldTop = grid.Range("B2:J8").Value2
    oldBottom = grid.Range("B12:J18").Value2
    If IsNull(grid.Range("B2:J8").HasFormula) Or IsNull(grid.Range("B12:J18").HasFormula) Then Err.Raise 5
    If grid.Range("B2:J8").HasFormula Or grid.Range("B12:J18").HasFormula Then Err.Raise 5
    labels(0) = "R04Label0"
    labels(1) = "R04Label1"
    For i = 2 To 6
        labels(i) = "R04Button" & CStr(i - 2)
    Next i
    For i = 0 To 6
        oldText(i) = grid.Shapes(labels(i)).TextFrame2.TextRange.Text
    Next i
    writing = True
    grid.Range("B2:J8").ClearContents
    grid.Range("B12:J18").ClearContents
    i = 9
    For r = 2 To 18
        If r <= 8 Or r >= 12 Then
            For c = 2 To 10
                v = CStr(parts(i))
                Set slot = grid.Cells(r, c)
                If Len(v) > 0 Then
                    If InStr(1, "=+-@'#", Left$(v, 1)) > 0 Then Err.Raise 5
                    slot.Value2 = v
                End If
                If slot.HasFormula Or CStr(slot.Value2) <> v Then Err.Raise 5
                i = i + 1
            Next c
        End If
    Next r
    For i = 0 To 6
        grid.Shapes(labels(i)).TextFrame2.TextRange.Text = parts(i + 2)
    Next i
    logCells.NumberFormat = "@"
    logCells.Cells(1, 1).Value2 = parts(0)
    logCells.Cells(1, 2).Value2 = dayAction
    logCells.Cells(1, 3).Value2 = fso.GetFileName(folder)
    logCells.Cells(1, 4).Value2 = parts(1)
    grid.Activate
    grid.Range("A1").Select
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ActiveWindow.Zoom = 95
    KeepApplicationShell
    ThisWorkbook.SaveCopyAs folder & "\staged.xlsm"
    writing = False
Done:
    Application.ScreenUpdating = previousScreen
    Application.EnableEvents = previousEvents
    dayBusy = False
    Exit Sub
Failed:
    why = Err.Description
    On Error Resume Next
    If writing Then
        grid.Range("B2:J8").Value2 = oldTop
        grid.Range("B12:J18").Value2 = oldBottom
        For i = 0 To 6
            grid.Shapes(labels(i)).TextFrame2.TextRange.Text = oldText(i)
        Next i
        logCells.ClearContents
    End If
    ThisWorkbook.Worksheets("MASTER_SCHEDULE").Activate
    MsgBox "Δεν έγινε ενημέρωση. " & why & vbCrLf & folder, vbExclamation, "Πρόγραμμα θεραπευτών"
    GoTo Done
End Sub'''
