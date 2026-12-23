"""Fictional R04 controls. Use the existing pilot host and workbook owner Save."""
from rehab_excel.master_toolbar_vba import _add_navigation_button
from tools import pilot_day_check as day
from tools.pilot_staff_forms import THERAPIST_FORM_CODE

MODULE = "modPilotDay"
ACTIONS = (*day.ACTIONS, "REFRESH")
MACROS = tuple("PilotDay" + action.title() for action in ACTIONS)
CHECK = "PilotCheckWeek"
ALLOWED = ((day.r1.MASTER_ALLOWED - {"ToolbarTherapistDaily"}) | {MACROS[0]},
           day.r1.THERAPIST_ALLOWED | set(MACROS) | {CHECK})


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
    day.require(ws.Range("B1").Value2 == day.PROVIDERS[0] and ws.Range("C1").Value2 == day.PROVIDERS[1],
                "Unexpected R03 headers")
    ws.Range("B:J").ColumnWidth = 31
    for first, last in ((1, 8), (11, 18)):
        area = ws.Range(f"A{first}:J{last}")
        day.require(area.HasFormula in (False, 0) and area.MergeCells in (False, 0),
                    "Unexpected daily formulas or merges")
        area.HorizontalAlignment = -4108
        area.VerticalAlignment = -4108
        area.Font.Name = "Calibri"
        area.Font.Size = 11
        area.RowHeight = 32
        ws.Range(f"B{first}:J{last}").NumberFormat = "@"
        ws.Range(f"B{first}:J{last}").WrapText = True
        header = ws.Range(f"A{first}:J{first}")
        header.Interior.Color = 0x604529
        header.Font.Color = 0xFFFFFF
        header.Font.Bold = True
        ws.Range(f"A{first+1}:A{last}").NumberFormat = "hh:mm"
        ws.Range(f"A{first+1}:A{last}").Font.Bold = True
        for row in range(first+1, last+1):
            ws.Range(f"A{row}:J{row}").Interior.Color = 0xF9F5ED if row % 2 == 0 else 0xFFFFFF
    ws.Range("C1").Value2 = "Φοιτ.1"
    ws.Range("B2:J8").ClearContents()
    ws.Range("B12:J18").ClearContents()
    # Row 9 and row 10 are outside both grids, so no staff column is obscured.
    ws.Range("A9:A10").RowHeight = 38
    top = float(ws.Range("A9").Top) + 6
    for index, (caption, macro) in enumerate(zip((*day.LABELS, "Ανανέωση"), MACROS)):
        _add_navigation_button(ws, name="R04Button" + str(index), caption=caption,
            macro=day.r1.bind_pilot_action(macro, ALLOWED[1], filename),
            left=4 + index*94, top=top, width=90)
    for i, caption in enumerate(("Ημερήσιο ΦΘ", "Επιλέξτε ημέρα")):
        name = "R04Label" + str(i)
        _add_navigation_button(ws, name=name, caption=caption, macro="", left=4 + 154*i,
                              top=top+38, width=150 if i == 0 else 117)
        label = ws.Shapes(name)
        label.TextFrame2.TextRange.Font.Size = 10
        label.Fill.ForeColor.RGB = 0xE2F3DE
    _add_navigation_button(ws, name="R04Check", caption="Έλεγχος εβδομάδας",
                           macro=day.r1.bind_pilot_action(CHECK, ALLOWED[1], filename),
                           left=280, top=top+38, width=115)
    for i, name in enumerate(("ekaToolbar_BackToMaster", "ekaToolbar_ExitApp")):
        shape = ws.Shapes(name)
        shape.Left = 400 + 84*i
        shape.Top = top+38
        shape.Width = 80


VBA = r'''Option Explicit
Private dayBusy As Boolean
Private dayOK As Boolean

@PUBLIC@

Public Sub PilotCheckWeek()
    Dim item As Variant, lastAction As String
    If dayBusy Then Exit Sub
    With ThisWorkbook.Worksheets("PILOT_DAY_VIEWS")
        lastAction = CStr(.Cells(.Rows.Count, 2).End(xlUp).Value2)
    End With
    If lastAction <> "TODAY" Then
        RenderPilotDay "TODAY"
        If Not dayOK Then Exit Sub
    End If
    For Each item In Array("TOMORROW", "REFRESH", "WED", "TODAY")
        RenderPilotDay CStr(item)
        If Not dayOK Then Exit Sub
    Next item
    MsgBox "Ολοκληρώθηκαν οι εναλλαγές. Επιστροφή στο MASTER και Save & Exit.", vbInformation, "Έλεγχος ΦΘ"
End Sub

Private Sub RenderPilotDay(ByVal dayAction As String)
    Dim previousEvents As Boolean, previousScreen As Boolean, writing As Boolean
    Dim fso As Object, folder As String, job As String, q As String, commandLine As String
    Dim parts As Variant, rc As Long, why As String, grid As Worksheet, history As Worksheet
    Dim logCells As Range, oldTop As Variant, oldBottom As Variant, n As Long
    Dim i As Long, r As Long, c As Long, v As String, slot As Range
    Dim labels(0 To 6) As String, oldText(0 To 6) As String
    Dim oldHeaders(0 To 17) As Variant, oldColors(0 To 17) As Long
    If dayBusy Then Exit Sub
    dayOK = False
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
    commandLine = q & "@PYTHON@" & q & " " & q & job & q & " " & q & folder & q & " --pt-team"
    rc = CreateObject("WScript.Shell").Run(commandLine, 0, True)
    If rc <> 0 Then
        If fso.FileExists(folder & "\error.txt") Then Err.Raise 5, , ReadUtf8Text(folder & "\error.txt")
        Err.Raise 5, , "Αποτυχία ανάγνωσης προγράμματος."
    End If
    parts = Split(ReadUtf8Text(folder & "\plan.txt"), vbTab)
    If UBound(parts) <> 171 Then Err.Raise 5
    If parts(171) <> "END" Then Err.Raise 5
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
    For i = 0 To 17
        Set slot = grid.Cells(1 + 10 * (i \ 9), 2 + (i Mod 9))
        If slot.HasFormula Then Err.Raise 5
        oldHeaders(i) = slot.Value2
        oldColors(i) = slot.Font.Color
    Next i
    writing = True
    For i = 0 To 17
        Set slot = grid.Cells(1 + 10 * (i \ 9), 2 + (i Mod 9))
        v = CStr(parts(135 + i))
        If Len(v) > 0 Then
            If InStr(1, "=+-@'#", Left$(v, 1)) > 0 Then Err.Raise 5
            slot.Value2 = v
        Else
            slot.ClearContents
        End If
        If slot.HasFormula Or CStr(slot.Value2) <> v Then Err.Raise 5
        If parts(153 + i) = "1" Then
            slot.Font.Color = RGB(129, 255, 160)
        Else
            slot.Font.Color = vbWhite
        End If
    Next i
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
    ActiveWindow.Zoom = 85
    KeepApplicationShell
    ThisWorkbook.SaveCopyAs folder & "\staged.xlsm"
    writing = False
    dayOK = True
Done:
    Application.ScreenUpdating = previousScreen
    Application.EnableEvents = previousEvents
    dayBusy = False
    Exit Sub
Failed:
    why = Err.Description
    On Error Resume Next
    If writing Then
        For i = 0 To 17
            Set slot = grid.Cells(1 + 10 * (i \ 9), 2 + (i Mod 9))
            slot.Value2 = oldHeaders(i)
            slot.Font.Color = oldColors(i)
        Next i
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
