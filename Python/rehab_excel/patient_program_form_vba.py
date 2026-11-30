from __future__ import annotations

PATIENT_PROGRAM_FORM_NAME = "frmPatientScheduling"
PATIENT_PROGRAM_MODULE_NAME = "PatientProgramRuntime"

PATIENT_PROGRAM_MODULE_CODE = r'''Option Explicit

Private Function QuoteArg(ByVal value As String) As String
    QuoteArg = Chr$(34) & Replace(value, Chr$(34), "") & Chr$(34)
End Function

Private Function ProgramBridgePath() As String
    Dim candidate As String
    candidate = ThisWorkbook.Path & "\python\tools\patient_program_bridge.py"
    If Len(Dir$(candidate)) > 0 Then ProgramBridgePath = candidate: Exit Function
    candidate = ThisWorkbook.Path & "\..\python\tools\patient_program_bridge.py"
    If Len(Dir$(candidate)) > 0 Then ProgramBridgePath = candidate: Exit Function
    candidate = ThisWorkbook.Path & "\..\..\python\tools\patient_program_bridge.py"
    If Len(Dir$(candidate)) > 0 Then ProgramBridgePath = candidate: Exit Function
    Err.Raise vbObjectError + 2910, "ProgramBridgePath", "Δεν βρέθηκε το patient_program_bridge.py."
End Function

Private Function PythonLauncher() As String
    Dim shell As Object
    Dim rc As Long
    Set shell = CreateObject("WScript.Shell")
    rc = shell.Run("cmd /d /c python --version >nul 2>&1", 0, True)
    If rc = 0 Then PythonLauncher = "python": Exit Function
    rc = shell.Run("cmd /d /c py -3 --version >nul 2>&1", 0, True)
    If rc = 0 Then PythonLauncher = "py -3": Exit Function
    Err.Raise vbObjectError + 2911, "PythonLauncher", "Δεν βρέθηκε διαθέσιμο Python runtime."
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

Private Function RunProgramBridge(ByVal arguments As String) As String
    Dim shell As Object
    Dim tempFile As String
    Dim command As String
    Dim rc As Long

    tempFile = Environ$("TEMP") & "\eka_patient_program_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    command = "cmd /d /c set PYTHONIOENCODING=utf-8&& " & PythonLauncher() & " " & _
              QuoteArg(ProgramBridgePath()) & " " & arguments & " > " & QuoteArg(tempFile) & " 2>&1"
    Set shell = CreateObject("WScript.Shell")
    rc = shell.Run(command, 0, True)
    RunProgramBridge = ReadUtf8Text(tempFile)
    On Error Resume Next
    Kill tempFile
    On Error GoTo 0
    If rc <> 0 And Left$(Trim$(RunProgramBridge), 5) <> "ERROR" Then _
        Err.Raise vbObjectError + 2912, "RunProgramBridge", Trim$(RunProgramBridge)
End Function

Public Function LoadPatientProgramConfig(ByVal patientId As String) As String
    LoadPatientProgramConfig = RunProgramBridge( _
        "config-vba " & QuoteArg(ThisWorkbook.FullName) & _
        " --patient-id " & QuoteArg(patientId) _
    )
End Function

Public Function CompletePatientProgram(ByVal patientId As String, ByVal requestArguments As String) As String
    CompletePatientProgram = RunProgramBridge( _
        "complete-vba " & QuoteArg(ThisWorkbook.FullName) & _
        " --patient-id " & QuoteArg(patientId) & requestArguments _
    )
End Function

Public Function ExpandPatientProgramGroups(ByVal patientId As String, ByVal requestArguments As String) As String
    ExpandPatientProgramGroups = RunProgramBridge( _
        "expand-editor-vba " & QuoteArg(ThisWorkbook.FullName) & _
        " --patient-id " & QuoteArg(patientId) & requestArguments _
    )
End Function

Public Function FindPatientDisplayName(ByVal patientId As String) As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Set ws = ThisWorkbook.Worksheets("PATIENTS")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, 1).Value)), Trim$(patientId), vbTextCompare) = 0 Then
            FindPatientDisplayName = Trim$(CStr(ws.Cells(rowIndex, 3).Value))
            Exit Function
        End If
    Next rowIndex
End Function

Public Sub OpenPatientScheduling(ByVal patientId As String)
    On Error GoTo OpenError
    Load frmPatientScheduling
    If frmPatientScheduling.Visible Then Exit Sub
    frmPatientScheduling.Configure patientId
    frmPatientScheduling.Show vbModeless
    Exit Sub
OpenError:
    Dim errorText As String
    errorText = Err.Description
    Err.Raise vbObjectError + 2913, "OpenPatientScheduling", errorText
End Sub
'''

PATIENT_PROGRAM_FORM_CODE = r'''Option Explicit

Private mPatientId As String
Private mCurrentTreatment As String
Private mLoading As Boolean
Private mProviderKinds As Object
Private mRequiresProviders As Object
Private mProviders As Object
Private mDraftDays As Object
Private mDraftTimes As Object
Private mDraftProviders As Object
Private mCurrentGroups As Object
Private mHadCurrentGroups As Object
Private mIncluded As Object
Private mGroupEditMode As Object
Private mSourceCells As Object
Private mSelectedGroupIndex As Long
Private mStandardSlots As Collection
Private mReclinedSlots As Collection

Public Sub Configure(ByVal patientId As String)
    Dim patientName As String
    mPatientId = Trim$(patientId)
    patientName = FindPatientDisplayName(mPatientId)
    If Len(patientName) > 0 Then
        lblPatient.Caption = "Ασθενής: " & patientName & "   |   Patient ID: " & mPatientId
    Else
        lblPatient.Caption = "Ασθενής: Patient ID " & mPatientId
    End If
    LoadProgramConfiguration
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "Πρόγραμμα θεραπείας ασθενούς"
    Me.Width = 1080
    Me.Height = 665
    Me.BackColor = RGB(245, 247, 250)

    lblTitle.Caption = "Πρόγραμμα θεραπείας ασθενούς"
    lblTitle.Font.Bold = True
    lblTitle.Font.Size = 15
    lblHint.Caption = "Επίλεξε μία θεραπεία κάθε φορά. Οι αλλαγές μένουν στο πρόχειρο μέχρι την επιβεβαιωμένη αποθήκευση. Η Αυτόματη συμπλήρωση προσθέτει μόνο τα κενά στοιχεία."

    lstTreatments.MultiSelect = 0
    lstTreatments.ListStyle = 1
    lstTreatments.ColumnCount = 5
    lstTreatments.ColumnWidths = "135 pt;32 pt;105 pt;65 pt;205 pt"
    cboDayPattern.Style = 2
    cboProvider.Style = 0
    cboTime.Style = 2

    Set mProviderKinds = CreateObject("Scripting.Dictionary")
    Set mRequiresProviders = CreateObject("Scripting.Dictionary")
    Set mProviders = CreateObject("Scripting.Dictionary")
    Set mDraftDays = CreateObject("Scripting.Dictionary")
    Set mDraftTimes = CreateObject("Scripting.Dictionary")
    Set mDraftProviders = CreateObject("Scripting.Dictionary")
    Set mCurrentGroups = CreateObject("Scripting.Dictionary")
    Set mHadCurrentGroups = CreateObject("Scripting.Dictionary")
    Set mIncluded = CreateObject("Scripting.Dictionary")
    Set mGroupEditMode = CreateObject("Scripting.Dictionary")
    Set mSourceCells = CreateObject("Scripting.Dictionary")
    mSelectedGroupIndex = 0
    Set mStandardSlots = New Collection
    Set mReclinedSlots = New Collection

    cmdAutoComplete.Enabled = False
    cmdSaveProgram.Enabled = False
    lblStatus.Caption = "Επίλεξε την πρώτη θεραπεία που θέλεις να ρυθμίσεις."
End Sub

Private Sub LoadProgramConfiguration()
    Dim response As String
    Dim lines() As String
    Dim fields() As String
    Dim i As Long
    Dim rowIndex As Long
    Dim treatment As String
    Dim provider As String

    On Error GoTo LoadError
    mLoading = True
    lstTreatments.Clear
    cboDayPattern.Clear
    cboProvider.Clear
    cboTime.Clear

    response = LoadPatientProgramConfig(mPatientId)
    lines = Split(Replace(response, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) = 0 Then GoTo NextLine
        fields = Split(lines(i), vbTab)
        If fields(0) = "ERROR" Then Err.Raise vbObjectError + 2920, , fields(1)
        Select Case fields(0)
            Case "TREATMENT"
                If UBound(fields) >= 4 Then
                    treatment = fields(2)
                    lstTreatments.AddItem treatment
                    rowIndex = lstTreatments.ListCount - 1
                    lstTreatments.List(rowIndex, 1) = ""
                    lstTreatments.List(rowIndex, 2) = ""
                    lstTreatments.List(rowIndex, 3) = ""
                    lstTreatments.List(rowIndex, 4) = ""
                    mProviderKinds(treatment) = fields(3)
                    mRequiresProviders(treatment) = (Trim$(fields(4)) = "1")
                    If Not mProviders.Exists(treatment) Then _
                        Set mProviders(treatment) = New Collection
                End If
            Case "PROVIDER"
                If UBound(fields) >= 2 Then
                    treatment = fields(1)
                    provider = fields(2)
                    If Not mProviders.Exists(treatment) Then _
                        Set mProviders(treatment) = New Collection
                    mProviders(treatment).Add provider
                End If
            Case "SOURCE_CELL"
                If UBound(fields) >= 2 Then
                    mSourceCells(fields(1)) = fields(2)
                End If
            Case "CURRENT"
                If UBound(fields) >= 4 Then
                    treatment = fields(1)
                    mIncluded(treatment) = True
                    mHadCurrentGroups(treatment) = True
                    AddCurrentGroup treatment, Trim$(fields(2)), Trim$(fields(3)), Trim$(fields(4))
                End If
            Case "DAY_PATTERN"
                If UBound(fields) >= 1 Then cboDayPattern.AddItem fields(1)
            Case "STANDARD_SLOT"
                If UBound(fields) >= 1 Then mStandardSlots.Add fields(1)
            Case "RECLINED_SLOT"
                If UBound(fields) >= 1 Then mReclinedSlots.Add fields(1)
        End Select
NextLine:
    Next i

    ' Do not expose a lossy single-value editor for treatments with repeated CURRENT rows.
    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If CurrentGroupCount(treatment) > 1 Then
            If mDraftDays.Exists(treatment) Then mDraftDays.Remove treatment
            If mDraftTimes.Exists(treatment) Then mDraftTimes.Remove treatment
            If mDraftProviders.Exists(treatment) Then mDraftProviders.Remove treatment
        ElseIf CurrentGroupCount(treatment) = 1 Then
            LoadSingleCurrentGroupIntoLegacyDraft treatment
        End If
    Next i

    mLoading = False
    RefreshAllTreatmentRows
    UpdateDraftStatus
    If mIncluded.Count > 0 Then
        lblStatus.Caption = "Φορτώθηκε το υπάρχον πρόγραμμα. Επίλεξε θεραπεία για αλλαγές."
    Else
        lblStatus.Caption = CStr(lstTreatments.ListCount) & " θεραπείες διαθέσιμες. Επίλεξε μία για επεξεργασία."
    End If
    Exit Sub
LoadError:
    mLoading = False
    lblStatus.Caption = "Δεν ήταν δυνατή η φόρτωση του προγράμματος: " & Err.Description
End Sub

Private Sub AddCurrentGroup(ByVal treatment As String, ByVal dayPattern As String, _
                           ByVal rawTime As String, ByVal provider As String)
    Dim groups As Collection
    If Not mCurrentGroups.Exists(treatment) Then
        Set groups = New Collection
        mCurrentGroups.Add treatment, groups
    Else
        Set groups = mCurrentGroups(treatment)
    End If
    groups.Add Array(dayPattern, rawTime, provider)
End Sub

Private Function CurrentGroupCount(ByVal treatment As String) As Long
    Dim groups As Collection
    If mCurrentGroups.Exists(treatment) Then
        Set groups = mCurrentGroups(treatment)
        CurrentGroupCount = groups.Count
    End If
End Function

Private Sub LoadSingleCurrentGroupIntoLegacyDraft(ByVal treatment As String)
    Dim item As Variant
    Dim groups As Collection
    If CurrentGroupCount(treatment) <> 1 Then Exit Sub
    Set groups = mCurrentGroups(treatment)
    item = groups(1)
    If Len(CStr(item(0))) > 0 Then mDraftDays(treatment) = CStr(item(0))
    If Len(CStr(item(1))) > 0 Then mDraftTimes(treatment) = CStr(item(1))
    If Len(CStr(item(2))) > 0 Then mDraftProviders(treatment) = CStr(item(2))
End Sub

Private Function CurrentGroupSummary(ByVal treatment As String, ByVal fieldIndex As Long) As String
    Dim item As Variant
    Dim groups As Collection
    Dim value As String
    If Not mCurrentGroups.Exists(treatment) Then Exit Function
    Set groups = mCurrentGroups(treatment)
    For Each item In groups
        value = CStr(item(fieldIndex))
        If Len(value) > 0 Then
            If Len(CurrentGroupSummary) > 0 Then CurrentGroupSummary = CurrentGroupSummary & " / "
            CurrentGroupSummary = CurrentGroupSummary & value
        End If
    Next item
End Function

Private Function HasMultipleCurrentGroups() As Boolean
    Dim key As Variant
    For Each key In mCurrentGroups.Keys
        If CurrentGroupCount(CStr(key)) > 1 Then
            HasMultipleCurrentGroups = True
            Exit Function
        End If
    Next key
    For Each key In mGroupEditMode.Keys
        If CBool(mGroupEditMode(CStr(key))) Then
            HasMultipleCurrentGroups = True
            Exit Function
        End If
    Next key
End Function

Private Function GroupEditorHasUncommittedChanges() As Boolean
    Dim groups As Collection
    Dim item As Variant

    If Len(mCurrentTreatment) = 0 Then Exit Function
    If Not mGroupEditMode.Exists(mCurrentTreatment) Then Exit Function
    If Not CBool(mGroupEditMode(mCurrentTreatment)) Then Exit Function

    If mSelectedGroupIndex > 0 Then
        If Not mCurrentGroups.Exists(mCurrentTreatment) Then
            GroupEditorHasUncommittedChanges = True
            Exit Function
        End If
        Set groups = mCurrentGroups(mCurrentTreatment)
        If mSelectedGroupIndex > groups.Count Then
            GroupEditorHasUncommittedChanges = True
            Exit Function
        End If
        item = groups(mSelectedGroupIndex)
        GroupEditorHasUncommittedChanges = _
            (CStr(item(0)) <> Trim$(cboDayPattern.Value) Or _
             CStr(item(1)) <> Trim$(cboTime.Value) Or _
             CStr(item(2)) <> Trim$(cboProvider.Value))
    Else
        GroupEditorHasUncommittedChanges = _
            (Len(Trim$(cboDayPattern.Value)) > 0 Or _
             Len(Trim$(cboTime.Value)) > 0 Or _
             Len(Trim$(cboProvider.Value)) > 0)
    End If
End Function

Private Sub RestoreTreatmentSelection(ByVal treatment As String)
    Dim i As Long

    mLoading = True
    For i = 0 To lstTreatments.ListCount - 1
        If StrComp(CStr(lstTreatments.List(i, 0)), treatment, vbTextCompare) = 0 Then
            lstTreatments.ListIndex = i
            Exit For
        End If
    Next i
    mLoading = False
End Sub

Private Sub lstTreatments_Click()
    Dim newTreatment As String

    If mLoading Then Exit Sub
    If lstTreatments.ListIndex < 0 Then Exit Sub
    newTreatment = CStr(lstTreatments.List(lstTreatments.ListIndex, 0))

    If Len(mCurrentTreatment) > 0 Then
        If GroupEditorHasUncommittedChanges() Then
            RestoreTreatmentSelection mCurrentTreatment
            MsgBox "Πάτησε Ενημέρωση ή Προσθήκη για να διατηρηθούν οι αλλαγές της τρέχουσας ομάδας πριν αλλάξεις θεραπεία.", _
                vbExclamation, "Ομάδες εβδομάδας"
            Exit Sub
        End If
        If StrComp(newTreatment, mCurrentTreatment, vbTextCompare) = 0 Then Exit Sub
        SaveCurrentDraft
    End If

    mSelectedGroupIndex = 0
    mCurrentTreatment = newTreatment
    mIncluded(newTreatment) = True
    RefreshTreatmentRow newTreatment
    If CurrentGroupCount(newTreatment) > 1 Then
        mGroupEditMode(newTreatment) = True
    End If
    LoadCurrentTreatmentEditor
    RenderCurrentGroups newTreatment
End Sub

Private Sub SaveCurrentDraft()
    If Len(mCurrentTreatment) = 0 Then Exit Sub
    If mGroupEditMode.Exists(mCurrentTreatment) Then
        If CBool(mGroupEditMode(mCurrentTreatment)) Then Exit Sub
    End If
    If CurrentGroupCount(mCurrentTreatment) > 1 Then Exit Sub

    If Len(Trim$(cboDayPattern.Value)) > 0 Then
        mDraftDays(mCurrentTreatment) = Trim$(cboDayPattern.Value)
    ElseIf mDraftDays.Exists(mCurrentTreatment) Then
        mDraftDays.Remove mCurrentTreatment
    End If

    If Len(Trim$(cboTime.Value)) > 0 Then
        mDraftTimes(mCurrentTreatment) = Trim$(cboTime.Value)
    ElseIf mDraftTimes.Exists(mCurrentTreatment) Then
        mDraftTimes.Remove mCurrentTreatment
    End If

    If Len(Trim$(cboProvider.Value)) > 0 Then
        mDraftProviders(mCurrentTreatment) = Trim$(cboProvider.Value)
    ElseIf mDraftProviders.Exists(mCurrentTreatment) Then
        mDraftProviders.Remove mCurrentTreatment
    End If

    mIncluded(mCurrentTreatment) = True
    RefreshTreatmentRow mCurrentTreatment
End Sub

Private Function DraftValue(ByVal dictionary As Object, ByVal treatment As String) As String
    If dictionary.Exists(treatment) Then
        DraftValue = Trim$(CStr(dictionary(treatment)))
    Else
        DraftValue = ""
    End If
End Function

Private Function IsIncluded(ByVal treatment As String) As Boolean
    If mIncluded.Exists(treatment) Then IsIncluded = CBool(mIncluded(treatment))
End Function

Private Function SupportsProvider(ByVal treatment As String) As Boolean
    If Not mProviderKinds.Exists(treatment) Then Exit Function
    SupportsProvider = (StrComp(CStr(mProviderKinds(treatment)), "none", vbTextCompare) <> 0)
End Function

Private Function RequiresProvider(ByVal treatment As String) As Boolean
    If Not mRequiresProviders.Exists(treatment) Then Exit Function
    RequiresProvider = CBool(mRequiresProviders(treatment))
End Function

Private Function TreatmentIsComplete(ByVal treatment As String) As Boolean
    If Not IsIncluded(treatment) Then Exit Function
    If CurrentGroupCount(treatment) > 1 Then Exit Function
    If mGroupEditMode.Exists(treatment) Then
        If CBool(mGroupEditMode(treatment)) Then Exit Function
    End If
    If Len(DraftValue(mDraftDays, treatment)) = 0 Then Exit Function
    If Len(DraftValue(mDraftTimes, treatment)) = 0 Then Exit Function
    If RequiresProvider(treatment) Then
        If Len(DraftValue(mDraftProviders, treatment)) = 0 Then Exit Function
    End If
    TreatmentIsComplete = True
End Function

Private Function DraftIsComplete() As Boolean
    Dim i As Long
    Dim treatment As String
    Dim includedCount As Long

    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If IsIncluded(treatment) Then
            includedCount = includedCount + 1
            If Not TreatmentIsComplete(treatment) Then Exit Function
        End If
    Next i
    DraftIsComplete = (includedCount > 0)
End Function

Private Sub RefreshTreatmentRow(ByVal treatment As String)
    Dim i As Long
    For i = 0 To lstTreatments.ListCount - 1
        If StrComp(CStr(lstTreatments.List(i, 0)), treatment, vbTextCompare) = 0 Then
            If IsIncluded(treatment) Then
                lstTreatments.List(i, 1) = "✓"
            Else
                lstTreatments.List(i, 1) = ""
            End If
            If CurrentGroupCount(treatment) > 1 Or _
               (mGroupEditMode.Exists(treatment) And CBool(mGroupEditMode(treatment))) Then
                lstTreatments.List(i, 2) = CurrentGroupSummary(treatment, 0)
                lstTreatments.List(i, 3) = CurrentGroupSummary(treatment, 1)
                lstTreatments.List(i, 4) = CurrentGroupSummary(treatment, 2)
            Else
                lstTreatments.List(i, 2) = DraftValue(mDraftDays, treatment)
                lstTreatments.List(i, 3) = DraftValue(mDraftTimes, treatment)
                lstTreatments.List(i, 4) = DraftValue(mDraftProviders, treatment)
            End If
            Exit Sub
        End If
    Next i
End Sub

Private Sub RefreshAllTreatmentRows()
    Dim i As Long
    Dim treatment As String
    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        RefreshTreatmentRow treatment
    Next i
End Sub

Private Sub LoadCurrentTreatmentEditor()
    Dim item As Variant
    Dim treatment As String
    treatment = mCurrentTreatment
    mLoading = True

    lblEditing.Caption = "Ρυθμίσεις θεραπείας: " & treatment
    lblDays.Caption = "Ημέρες για " & treatment
    lblTime.Caption = "Ώρα για " & treatment

    cboProvider.Clear
    cboTime.Clear

    If SupportsProvider(treatment) Then
        If RequiresProvider(treatment) Then
            lblProvider.Caption = "Θεραπευτής για " & treatment & " *"
            cboProvider.Style = 2
            cboProvider.MatchRequired = True
        Else
            lblProvider.Caption = "Όνομα για " & treatment & " (προαιρετικό)"
            cboProvider.Style = 0
            cboProvider.MatchRequired = False
        End If
        If mProviders.Exists(treatment) Then
            For Each item In mProviders(treatment)
                cboProvider.AddItem CStr(item)
            Next item
        End If
        lblProvider.Visible = True
        cboProvider.Visible = True
    Else
        lblProvider.Visible = False
        cboProvider.Visible = False
    End If

    If StrComp(treatment, "Ανακλινόμενο", vbTextCompare) = 0 Then
        For Each item In mReclinedSlots
            cboTime.AddItem CStr(item)
        Next item
        lblPreference.Caption = "Προτίμηση: το Ανακλινόμενο θα τοποθετείται πριν ή μετά τη ΦΘ όπου είναι εφικτό."
    Else
        For Each item In mStandardSlots
            cboTime.AddItem CStr(item)
        Next item
        lblPreference.Caption = ""
    End If

    cboDayPattern.ListIndex = -1
    cboTime.ListIndex = -1
    cboProvider.ListIndex = -1
    lstGroups.Clear
    lstGroups.ColumnCount = 3
    lstGroups.ColumnWidths = "110 pt;75 pt;150 pt"
    cboProvider.Value = ""
    If mDraftDays.Exists(treatment) Then cboDayPattern.Value = mDraftDays(treatment)
    If mDraftTimes.Exists(treatment) Then cboTime.Value = mDraftTimes(treatment)
    If mDraftProviders.Exists(treatment) Then cboProvider.Value = mDraftProviders(treatment)

    mLoading = False
    RenderCurrentGroups treatment
    UpdateDraftStatus
End Sub

Private Sub RenderCurrentGroups(ByVal treatment As String)
    Dim groups As Collection
    Dim item As Variant
    Dim rowIndex As Long
    lstGroups.Clear
    If Not mCurrentGroups.Exists(treatment) Then Exit Sub
    Set groups = mCurrentGroups(treatment)
    For Each item In groups
        lstGroups.AddItem CStr(item(0))
        rowIndex = lstGroups.ListCount - 1
        lstGroups.List(rowIndex, 1) = CStr(item(1))
        lstGroups.List(rowIndex, 2) = CStr(item(2))
    Next item
End Sub

Private Sub EnsureGroupEditMode(ByVal treatment As String)
    Dim groups As Collection
    Dim newGroups As Collection
    Dim draftItem As Variant
    If Not mCurrentGroups.Exists(treatment) Then
        Set groups = New Collection
        mCurrentGroups.Add treatment, groups
    Else
        Set groups = mCurrentGroups(treatment)
    End If
    If Len(DraftValue(mDraftDays, treatment)) > 0 Or _
       Len(DraftValue(mDraftTimes, treatment)) > 0 Or _
       Len(DraftValue(mDraftProviders, treatment)) > 0 Then
        draftItem = Array(DraftValue(mDraftDays, treatment), _
                          DraftValue(mDraftTimes, treatment), _
                          DraftValue(mDraftProviders, treatment))
        If groups.Count = 0 Then
            groups.Add draftItem
        ElseIf groups.Count = 1 Then
            Set newGroups = New Collection
            newGroups.Add draftItem
            Set mCurrentGroups(treatment) = newGroups
        End If
    End If
    If mDraftDays.Exists(treatment) Then mDraftDays.Remove treatment
    If mDraftTimes.Exists(treatment) Then mDraftTimes.Remove treatment
    If mDraftProviders.Exists(treatment) Then mDraftProviders.Remove treatment
    mGroupEditMode(treatment) = True
    RenderCurrentGroups treatment
    UpdateDraftStatus
End Sub

Private Sub LoadGroupAtIndex(ByVal groupIndex As Long)
    Dim groups As Collection
    Dim item As Variant
    If Len(mCurrentTreatment) = 0 Then Exit Sub
    If Not mCurrentGroups.Exists(mCurrentTreatment) Then Exit Sub
    Set groups = mCurrentGroups(mCurrentTreatment)
    If groupIndex < 1 Or groupIndex > groups.Count Then Exit Sub
    item = groups(groupIndex)
    mLoading = True
    cboDayPattern.Value = CStr(item(0))
    cboTime.Value = CStr(item(1))
    cboProvider.Value = CStr(item(2))
    mSelectedGroupIndex = groupIndex
    mLoading = False
End Sub

Private Sub ReplaceGroupAtIndex(ByVal groupIndex As Long, ByVal newItem As Variant)
    Dim oldGroups As Collection
    Dim newGroups As Collection
    Dim item As Variant
    Dim i As Long
    Set oldGroups = mCurrentGroups(mCurrentTreatment)
    Set newGroups = New Collection
    For i = 1 To oldGroups.Count
        If i = groupIndex Then
            newGroups.Add newItem
        Else
            item = oldGroups(i)
            newGroups.Add item
        End If
    Next i
    Set mCurrentGroups(mCurrentTreatment) = newGroups
End Sub

Private Function GroupEditorValuesAreComplete() As Boolean
    If Len(Trim$(cboDayPattern.Value)) = 0 Then Exit Function
    If Len(Trim$(cboTime.Value)) = 0 Then Exit Function
    If RequiresProvider(mCurrentTreatment) And Len(Trim$(cboProvider.Value)) = 0 Then Exit Function
    GroupEditorValuesAreComplete = True
End Function

Private Sub lstGroups_Click()
    Dim requestedIndex As Long
    If mLoading Or lstGroups.ListIndex < 0 Then Exit Sub
    If Len(mCurrentTreatment) = 0 Then Exit Sub
    requestedIndex = lstGroups.ListIndex + 1

    If GroupEditorHasUncommittedChanges() Then
        mLoading = True
        If mSelectedGroupIndex > 0 Then
            lstGroups.ListIndex = mSelectedGroupIndex - 1
        Else
            lstGroups.ListIndex = -1
        End If
        mLoading = False
        MsgBox "Πάτησε Ενημέρωση ή Προσθήκη πριν αλλάξεις ομάδα.", _
            vbExclamation, "Ομάδες εβδομάδας"
        Exit Sub
    End If

    If Not mGroupEditMode.Exists(mCurrentTreatment) Then
        mLoading = True
        EnsureGroupEditMode mCurrentTreatment
        mLoading = False
    ElseIf Not CBool(mGroupEditMode(mCurrentTreatment)) Then
        mLoading = True
        EnsureGroupEditMode mCurrentTreatment
        mLoading = False
    End If

    If requestedIndex > CurrentGroupCount(mCurrentTreatment) Then Exit Sub
    LoadGroupAtIndex requestedIndex
End Sub

Private Function BuildGroupedExpansionRequestArguments() As String
    Dim i As Long
    Dim treatment As String
    Dim groups As Collection
    Dim item As Variant
    Dim payload As String
    Dim clearPayload As String
    Dim slotRequestCount As Long
    Dim clearRequestCount As Long
    Dim groupMode As Boolean
    Dim useCurrentGroups As Boolean

    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If IsIncluded(treatment) Then
            If Not mSourceCells.Exists(treatment) Then
                Err.Raise vbObjectError + 2940, "BuildGroupedExpansionRequestArguments", _
                    "Δεν βρέθηκε έγκυρο κελί προέλευσης για: " & treatment
            End If

            groupMode = False
            If mGroupEditMode.Exists(treatment) Then _
                groupMode = CBool(mGroupEditMode(treatment))
            useCurrentGroups = (CurrentGroupCount(treatment) > 1 Or groupMode)

            If useCurrentGroups Then
                If Not mCurrentGroups.Exists(treatment) Then
                    Err.Raise vbObjectError + 2941, "BuildGroupedExpansionRequestArguments", _
                        "Λείπουν οι εβδομαδιαίες ομάδες για: " & treatment
                End If
                Set groups = mCurrentGroups(treatment)
                If groups.Count = 0 Then
                    If mHadCurrentGroups.Exists(treatment) And groupMode Then
                        clearPayload = treatment & "|" & CStr(mSourceCells(treatment))
                        BuildGroupedExpansionRequestArguments = _
                            BuildGroupedExpansionRequestArguments & _
                            " --clear-treatment " & Chr$(34) & _
                            Replace(clearPayload, Chr$(34), "") & Chr$(34)
                        clearRequestCount = clearRequestCount + 1
                    Else
                        Err.Raise vbObjectError + 2942, "BuildGroupedExpansionRequestArguments", _
                            "Δεν υπάρχουν ομάδες για αποθήκευση. Για νέα θεραπεία πρόσθεσε τουλάχιστον μία ομάδα."
                    End If
                Else
                    If groupMode And StrComp(treatment, mCurrentTreatment, vbTextCompare) = 0 Then
                        If mSelectedGroupIndex > 0 Then
                            item = groups(mSelectedGroupIndex)
                            If CStr(item(0)) <> Trim$(cboDayPattern.Value) Or _
                               CStr(item(1)) <> Trim$(cboTime.Value) Or _
                               CStr(item(2)) <> Trim$(cboProvider.Value) Then
                                Err.Raise vbObjectError + 2943, "BuildGroupedExpansionRequestArguments", _
                                    "Πάτησε Ενημέρωση πριν από τον έλεγχο της επιλεγμένης ομάδας."
                            End If
                        ElseIf Len(Trim$(cboDayPattern.Value)) > 0 Or _
                               Len(Trim$(cboTime.Value)) > 0 Or _
                               Len(Trim$(cboProvider.Value)) > 0 Then
                            Err.Raise vbObjectError + 2944, "BuildGroupedExpansionRequestArguments", _
                                "Πάτησε Προσθήκη πριν από τον έλεγχο της νέας ομάδας."
                        End If
                    End If

                    For Each item In groups
                        payload = treatment & "|" & CStr(item(0)) & "|" & _
                                  CStr(item(1)) & "|" & CStr(item(2)) & "|" & _
                                  CStr(mSourceCells(treatment))
                        BuildGroupedExpansionRequestArguments = _
                            BuildGroupedExpansionRequestArguments & _
                            " --request " & Chr$(34) & Replace(payload, Chr$(34), "") & Chr$(34)
                        slotRequestCount = slotRequestCount + 1
                    Next item
                End If
            Else
                If Not mDraftDays.Exists(treatment) Or Not mDraftTimes.Exists(treatment) Then
                    Err.Raise vbObjectError + 2945, "BuildGroupedExpansionRequestArguments", _
                        "Η θεραπεία δεν έχει πλήρεις ημέρες και ώρα: " & treatment
                End If
                Set groups = New Collection
                groups.Add Array( _
                    DraftValue(mDraftDays, treatment), _
                    DraftValue(mDraftTimes, treatment), _
                    DraftValue(mDraftProviders, treatment))
                For Each item In groups
                    payload = treatment & "|" & CStr(item(0)) & "|" & _
                              CStr(item(1)) & "|" & CStr(item(2)) & "|" & _
                              CStr(mSourceCells(treatment))
                    BuildGroupedExpansionRequestArguments = _
                        BuildGroupedExpansionRequestArguments & _
                        " --request " & Chr$(34) & Replace(payload, Chr$(34), "") & Chr$(34)
                    slotRequestCount = slotRequestCount + 1
                Next item
            End If
        End If
    Next i

    If Len(BuildGroupedExpansionRequestArguments) = 0 Then
        Err.Raise vbObjectError + 2946, "BuildGroupedExpansionRequestArguments", _
            "Δεν υπάρχουν επιλεγμένες θεραπείες για έλεγχο."
    End If
    If slotRequestCount = 0 And clearRequestCount > 0 Then
        Err.Raise vbObjectError + 2949, "BuildGroupedExpansionRequestArguments", _
            "Δεν επιτρέπεται η αφαίρεση όλων των ενεργών θεραπειών πριν εγκριθεί ρητά η περίπτωση κενού προγράμματος."
    End If
End Function

Private Sub cmdValidateGroups_Click()
    Dim response As String
    Dim lines() As String
    Dim fields() As String
    Dim i As Long
    Dim slotCount As Long
    Dim clearCount As Long

    On Error GoTo ValidationError
    SaveCurrentDraft
    response = ExpandPatientProgramGroups( _
        mPatientId, BuildGroupedExpansionRequestArguments())
    lines = Split(Replace(response, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) = 0 Then GoTo NextValidationLine
        fields = Split(lines(i), vbTab)
        If fields(0) = "ERROR" Then
            Err.Raise vbObjectError + 2947, "cmdValidateGroups_Click", fields(1)
        ElseIf fields(0) = "SLOT" Then
            slotCount = slotCount + 1
        ElseIf fields(0) = "CLEAR" Then
            clearCount = clearCount + 1
        End If
NextValidationLine:
    Next i
    If slotCount = 0 Then
        Err.Raise vbObjectError + 2948, "cmdValidateGroups_Click", _
            "Δεν επιτρέπεται η αφαίρεση όλων των ενεργών θεραπειών πριν εγκριθεί ρητά η περίπτωση κενού προγράμματος."
    End If
    lblStatus.Caption = "Ο έλεγχος ολοκληρώθηκε: " & CStr(slotCount) & _
        " εβδομαδιαίες εγγραφές, " & CStr(clearCount) & _
        " ρητές αφαιρέσεις θεραπειών. Δεν έγινε αποθήκευση στο Excel."
    Exit Sub
ValidationError:
    lblStatus.Caption = "Ο έλεγχος δεν ολοκληρώθηκε: " & Err.Description
    MsgBox Err.Description, vbExclamation, "Έλεγχος εβδομαδιαίου προγράμματος"
End Sub

Private Sub cmdGroupNew_Click()
    If Len(mCurrentTreatment) = 0 Then Exit Sub
    If GroupEditorHasUncommittedChanges() Then
        MsgBox "Πάτησε Ενημέρωση ή Προσθήκη πριν ξεκινήσεις νέα ομάδα.", _
            vbExclamation, "Ομάδες εβδομάδας"
        Exit Sub
    End If
    EnsureGroupEditMode mCurrentTreatment
    mSelectedGroupIndex = 0
    mLoading = True
    cboDayPattern.Value = ""
    cboTime.Value = ""
    cboProvider.Value = ""
    mLoading = False
    lstGroups.ListIndex = -1
    lblStatus.Caption = "Νέα ομάδα σε επεξεργασία. Συμπλήρωσε τα πεδία και πάτησε Προσθήκη."
End Sub

Private Sub cmdGroupAdd_Click()
    Dim groups As Collection
    Dim alreadyEditingGroups As Boolean
    On Error GoTo GroupError
    If Len(mCurrentTreatment) = 0 Then Exit Sub
    alreadyEditingGroups = False
    If mGroupEditMode.Exists(mCurrentTreatment) Then _
        alreadyEditingGroups = CBool(mGroupEditMode(mCurrentTreatment))
    If Not alreadyEditingGroups Then
        EnsureGroupEditMode mCurrentTreatment
        mSelectedGroupIndex = 0
        mLoading = True
        cboDayPattern.Value = ""
        cboTime.Value = ""
        cboProvider.Value = ""
        mLoading = False
        lblStatus.Caption = "Η επεξεργασία ομάδων ενεργοποιήθηκε στο πρόχειρο. Συμπλήρωσε τα πεδία και πάτησε Προσθήκη ομάδας."
        Exit Sub
    End If
    If mSelectedGroupIndex > 0 Then
        MsgBox "Για νέα εγγραφή πάτησε πρώτα Νέα. Για αλλαγή της επιλεγμένης ομάδας πάτησε Ενημέρωση.", _
            vbInformation, "Ομάδες εβδομάδας"
        Exit Sub
    End If
    If Not GroupEditorValuesAreComplete() Then
        MsgBox "Συμπλήρωσε ημέρες, ώρα και τον απαιτούμενο θεραπευτή.", vbExclamation, "Νέα ομάδα"
        Exit Sub
    End If
    Set groups = mCurrentGroups(mCurrentTreatment)
    groups.Add Array(Trim$(cboDayPattern.Value), Trim$(cboTime.Value), Trim$(cboProvider.Value))
    RenderCurrentGroups mCurrentTreatment
    mSelectedGroupIndex = 0
    mLoading = True
    cboDayPattern.Value = ""
    cboTime.Value = ""
    cboProvider.Value = ""
    mLoading = False
    RefreshTreatmentRow mCurrentTreatment
    UpdateDraftStatus
    lblStatus.Caption = "Η ομάδα προστέθηκε στο πρόχειρο. Δεν έχει αποθηκευτεί στο Excel."
    Exit Sub
GroupError:
    MsgBox Err.Description, vbExclamation, "Νέα ομάδα"
End Sub

Private Sub cmdGroupUpdate_Click()
    On Error GoTo GroupError
    If Len(mCurrentTreatment) = 0 Or mSelectedGroupIndex < 1 Then Exit Sub
    If Not GroupEditorValuesAreComplete() Then
        MsgBox "Συμπλήρωσε ημέρες, ώρα και τον απαιτούμενο θεραπευτή.", vbExclamation, "Ενημέρωση ομάδας"
        Exit Sub
    End If
    EnsureGroupEditMode mCurrentTreatment
    ReplaceGroupAtIndex mSelectedGroupIndex, _
        Array(Trim$(cboDayPattern.Value), Trim$(cboTime.Value), Trim$(cboProvider.Value))
    RenderCurrentGroups mCurrentTreatment
    RefreshTreatmentRow mCurrentTreatment
    UpdateDraftStatus
    lblStatus.Caption = "Η ομάδα ενημερώθηκε στο πρόχειρο. Δεν έχει αποθηκευτεί στο Excel."
    Exit Sub
GroupError:
    MsgBox Err.Description, vbExclamation, "Ενημέρωση ομάδας"
End Sub

Private Sub cmdGroupRemove_Click()
    Dim oldGroups As Collection
    Dim newGroups As Collection
    Dim item As Variant
    Dim i As Long
    If GroupEditorHasUncommittedChanges() Then
        MsgBox "Πάτησε Ενημέρωση ή Προσθήκη πριν αφαιρέσεις ομάδα.", _
            vbExclamation, "Ομάδες εβδομάδας"
        Exit Sub
    End If
    If Len(mCurrentTreatment) = 0 Or mSelectedGroupIndex < 1 Then Exit Sub
    If Not mCurrentGroups.Exists(mCurrentTreatment) Then Exit Sub
    EnsureGroupEditMode mCurrentTreatment
    Set oldGroups = mCurrentGroups(mCurrentTreatment)
    If mSelectedGroupIndex > oldGroups.Count Then Exit Sub
    Set newGroups = New Collection
    For i = 1 To oldGroups.Count
        If i <> mSelectedGroupIndex Then
            item = oldGroups(i)
            newGroups.Add item
        End If
    Next i
    Set mCurrentGroups(mCurrentTreatment) = newGroups
    mSelectedGroupIndex = 0
    mLoading = True
    cboDayPattern.Value = ""
    cboTime.Value = ""
    cboProvider.Value = ""
    mLoading = False
    RenderCurrentGroups mCurrentTreatment
    RefreshTreatmentRow mCurrentTreatment
    UpdateDraftStatus
    lblStatus.Caption = "Η ομάδα αφαιρέθηκε από το πρόχειρο. Δεν έχει αποθηκευτεί στο Excel."
End Sub

Private Sub cboDayPattern_Change()
    If Not mLoading Then SaveCurrentDraft: UpdateDraftStatus
End Sub

Private Sub cboTime_Change()
    If Not mLoading Then SaveCurrentDraft: UpdateDraftStatus
End Sub

Private Sub cboProvider_Change()
    If Not mLoading Then SaveCurrentDraft: UpdateDraftStatus
End Sub

Private Sub UpdateDraftStatus()
    Dim includedCount As Long
    Dim completeCount As Long
    Dim i As Long
    Dim treatment As String

    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If IsIncluded(treatment) Then
            includedCount = includedCount + 1
            If TreatmentIsComplete(treatment) Then completeCount = completeCount + 1
        End If
    Next i

    cmdAutoComplete.Enabled = (includedCount > 0 And Not HasMultipleCurrentGroups())
    cmdSaveProgram.Enabled = (DraftIsComplete() And Not HasMultipleCurrentGroups())
    If Len(mCurrentTreatment) > 0 Then
        lblStatus.Caption = CStr(completeCount) & "/" & CStr(includedCount) & _
            " θεραπείες πλήρεις. Ενεργή τώρα: " & mCurrentTreatment
    Else
        lblStatus.Caption = CStr(completeCount) & "/" & CStr(includedCount) & " θεραπείες πλήρεις."
    End If
End Sub

Private Function BuildAutomaticRequestArguments() As String
    Dim i As Long
    Dim treatment As String
    Dim payload As String
    Dim providerPayload As String

    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If IsIncluded(treatment) Then
            providerPayload = ""
            If RequiresProvider(treatment) Then _
                providerPayload = DraftValue(mDraftProviders, treatment)
            payload = treatment & "|" & _
                      DraftValue(mDraftDays, treatment) & "|" & _
                      DraftValue(mDraftTimes, treatment) & "|" & _
                      providerPayload
            BuildAutomaticRequestArguments = BuildAutomaticRequestArguments & _
                " --request " & Chr$(34) & Replace(payload, Chr$(34), "") & Chr$(34)
        End If
    Next i
End Function

Private Sub ApplyAutomaticCompletion(ByVal response As String)
    Dim lines() As String
    Dim fields() As String
    Dim i As Long
    Dim treatment As String
    Dim assignmentCount As Long
    Dim unresolvedCount As Long
    Dim unresolvedText As String

    lines = Split(Replace(response, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) = 0 Then GoTo NextLine
        fields = Split(lines(i), vbTab)
        If fields(0) = "ERROR" Then Err.Raise vbObjectError + 2921, , fields(1)
        Select Case fields(0)
            Case "ASSIGNMENT"
                If UBound(fields) >= 6 Then
                    treatment = fields(1)
                    mIncluded(treatment) = True
                    If Not mDraftDays.Exists(treatment) And Len(Trim$(fields(2))) > 0 Then _
                        mDraftDays(treatment) = Trim$(fields(2))
                    If Not mDraftTimes.Exists(treatment) And Len(Trim$(fields(3))) > 0 Then _
                        mDraftTimes(treatment) = Trim$(fields(3))
                    If Not mDraftProviders.Exists(treatment) And Len(Trim$(fields(5))) > 0 Then _
                        mDraftProviders(treatment) = Trim$(fields(5))
                    assignmentCount = assignmentCount + 1
                End If
            Case "UNRESOLVED"
                unresolvedCount = unresolvedCount + 1
                If UBound(fields) >= 3 Then
                    If Len(unresolvedText) > 0 Then unresolvedText = unresolvedText & vbCrLf
                    unresolvedText = unresolvedText & fields(1) & ": " & fields(3)
                End If
        End Select
NextLine:
    Next i

    RefreshAllTreatmentRows
    If Len(mCurrentTreatment) > 0 Then LoadCurrentTreatmentEditor
    UpdateDraftStatus

    If unresolvedCount = 0 Then
        lblStatus.Caption = "Η αυτόματη συμπλήρωση πρόσθεσε " & CStr(assignmentCount) & _
            " προτάσεις. Μπορείς να ανοίξεις οποιαδήποτε θεραπεία και να τις αλλάξεις."
    Else
        lblStatus.Caption = "Αυτόματες προτάσεις: " & CStr(assignmentCount) & _
            ". Εκκρεμούν: " & CStr(unresolvedCount) & "."
        MsgBox unresolvedText, vbInformation, "Θεραπείες που χρειάζονται παρέμβαση"
    End If
End Sub

Private Sub cmdAutoComplete_Click()
    Dim requestArguments As String
    Dim response As String

    On Error GoTo AutoError
    SaveCurrentDraft
    requestArguments = BuildAutomaticRequestArguments()
    If Len(Trim$(requestArguments)) = 0 Then
        MsgBox "Επίλεξε τουλάχιστον μία θεραπεία για το πρόγραμμα.", vbExclamation, "Αυτόματη συμπλήρωση"
        Exit Sub
    End If

    lblStatus.Caption = "Υπολογίζονται τα κενά στοιχεία του προγράμματος..."
    DoEvents
    response = CompletePatientProgram(mPatientId, requestArguments)
    ApplyAutomaticCompletion response
    Exit Sub

AutoError:
    lblStatus.Caption = "Η αυτόματη συμπλήρωση δεν ολοκληρώθηκε."
    MsgBox Err.Description, vbExclamation, "Αυτόματη συμπλήρωση"
End Sub

Private Function FindPlannerHeader(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim lastCol As Long
    Dim colIndex As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For colIndex = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, colIndex).Value)), Trim$(headerName), vbTextCompare) = 0 Then
            FindPlannerHeader = colIndex
            Exit Function
        End If
    Next colIndex
End Function

Private Function FindPlannerPatientRow(ByVal ws As Worksheet, ByVal patientId As String) As Long
    Dim patientCol As Long
    Dim lastRow As Long
    Dim rowIndex As Long
    patientCol = FindPlannerHeader(ws, "PatientID")
    If patientCol = 0 Then Exit Function
    lastRow = ws.Cells(ws.Rows.Count, patientCol).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, patientCol).Value)), Trim$(patientId), vbTextCompare) = 0 Then
            FindPlannerPatientRow = rowIndex
            Exit Function
        End If
    Next rowIndex
End Function

Private Function ProviderHeaderName(ByVal treatment As String) As String
    If Not SupportsProvider(treatment) Then Exit Function
    If StrComp(treatment, "Ψυχ", vbTextCompare) = 0 Then
        ProviderHeaderName = "Ψυχ_Ψυχολόγος"
    Else
        ProviderHeaderName = treatment & "_Θεραπευτής"
    End If
End Function

Private Sub SnapshotCell(ByVal ws As Worksheet, ByVal rowIndex As Long, ByVal colIndex As Long, _
                         ByVal oldValues As Object, ByVal oldFormats As Object)
    Dim key As String
    key = CStr(rowIndex) & "|" & CStr(colIndex)
    If oldValues.Exists(key) Then Exit Sub
    oldValues.Add key, ws.Cells(rowIndex, colIndex).Value
    oldFormats.Add key, ws.Cells(rowIndex, colIndex).NumberFormat
End Sub

Private Sub RestoreSnapshots(ByVal ws As Worksheet, ByVal oldValues As Object, ByVal oldFormats As Object)
    Dim key As Variant
    Dim parts() As String
    For Each key In oldValues.Keys
        parts = Split(CStr(key), "|")
        ws.Cells(CLng(parts(0)), CLng(parts(1))).Value = oldValues(key)
        ws.Cells(CLng(parts(0)), CLng(parts(1))).NumberFormat = oldFormats(key)
    Next key
End Sub

Private Sub SavePatientProgramAtomic()
    Dim ws As Worksheet
    Dim patientRow As Long
    Dim includedCount As Long
    Dim index As Long
    Dim i As Long
    Dim treatment As String
    Dim timeHeader As String
    Dim daysHeader As String
    Dim providerHeader As String
    Dim timeCols() As Long
    Dim daysCols() As Long
    Dim providerCols() As Long
    Dim treatments() As String
    Dim oldValues As Object
    Dim oldFormats As Object
    Dim previousEvents As Boolean
    Dim eventsCaptured As Boolean
    Dim writesStarted As Boolean
    Dim errorText As String

    SaveCurrentDraft
    If HasMultipleCurrentGroups() Then
        Err.Raise vbObjectError + 2938, "SavePatientProgramAtomic", _
            "Υπάρχουν πολλαπλές εβδομαδιαίες εγγραφές. Η παλιά αποθήκευση μίας ώρας/ημερών δεν επιτρέπεται να τις συμπτύξει. Η νέα συναλλαγή δεν έχει ενεργοποιηθεί ακόμη."
    End If
    If Not DraftIsComplete() Then
        Err.Raise vbObjectError + 2930, "SavePatientProgramAtomic", _
            "Το πρόγραμμα δεν είναι ακόμη πλήρες. Χρησιμοποίησε Αυτόματη συμπλήρωση ή συμπλήρωσε τα κενά πεδία."
    End If

    Set ws = ThisWorkbook.Worksheets("PATIENT_PLANNER")
    patientRow = FindPlannerPatientRow(ws, mPatientId)
    If patientRow = 0 Then
        Err.Raise vbObjectError + 2931, "SavePatientProgramAtomic", _
            "Δεν βρέθηκε ο ασθενής στο PATIENT_PLANNER."
    End If

    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If IsIncluded(treatment) Then includedCount = includedCount + 1
    Next i

    ReDim treatments(1 To includedCount)
    ReDim timeCols(1 To includedCount)
    ReDim daysCols(1 To includedCount)
    ReDim providerCols(1 To includedCount)
    Set oldValues = CreateObject("Scripting.Dictionary")
    Set oldFormats = CreateObject("Scripting.Dictionary")

    ' Resolve every target header and snapshot every touched cell before writes.
    index = 0
    For i = 0 To lstTreatments.ListCount - 1
        treatment = CStr(lstTreatments.List(i, 0))
        If IsIncluded(treatment) Then
            index = index + 1
            treatments(index) = treatment
            timeHeader = treatment & "_Ώρα"
            daysHeader = treatment & "_Ημέρες"
            timeCols(index) = FindPlannerHeader(ws, timeHeader)
            daysCols(index) = FindPlannerHeader(ws, daysHeader)
            If timeCols(index) = 0 Or daysCols(index) = 0 Then
                Err.Raise vbObjectError + 2932, "SavePatientProgramAtomic", _
                    "Λείπουν στήλες PATIENT_PLANNER για τη θεραπεία: " & treatment
            End If

            providerHeader = ProviderHeaderName(treatment)
            If Len(providerHeader) > 0 Then
                providerCols(index) = FindPlannerHeader(ws, providerHeader)
                If providerCols(index) = 0 Then
                    If RequiresProvider(treatment) Or Len(DraftValue(mDraftProviders, treatment)) > 0 Then
                        Err.Raise vbObjectError + 2933, "SavePatientProgramAtomic", _
                            "Λείπει η στήλη provider: " & providerHeader
                    End If
                End If
            End If

            SnapshotCell ws, patientRow, timeCols(index), oldValues, oldFormats
            SnapshotCell ws, patientRow, daysCols(index), oldValues, oldFormats
            If providerCols(index) > 0 Then _
                SnapshotCell ws, patientRow, providerCols(index), oldValues, oldFormats
        End If
    Next i

    previousEvents = Application.EnableEvents
    eventsCaptured = True
    On Error GoTo SaveError

    Application.EnableEvents = False
    writesStarted = True

    For index = 1 To includedCount
        treatment = treatments(index)
        ws.Cells(patientRow, timeCols(index)).Value = TimeValue(DraftValue(mDraftTimes, treatment))
        ws.Cells(patientRow, timeCols(index)).NumberFormat = "hh:mm"
        ws.Cells(patientRow, daysCols(index)).Value = DraftValue(mDraftDays, treatment)
        If providerCols(index) > 0 Then
            ws.Cells(patientRow, providerCols(index)).Value = DraftValue(mDraftProviders, treatment)
        End If
    Next index

    ws.Rows(patientRow).Calculate

    ' Verify every value while events remain disabled.
    For index = 1 To includedCount
        treatment = treatments(index)
        If Format$(ws.Cells(patientRow, timeCols(index)).Value, "hh:mm") <> _
           Format$(TimeValue(DraftValue(mDraftTimes, treatment)), "hh:mm") Then
            Err.Raise vbObjectError + 2934, "SavePatientProgramAtomic", _
                "Αποτυχία επαλήθευσης ώρας για: " & treatment
        End If
        If Trim$(CStr(ws.Cells(patientRow, daysCols(index)).Value)) <> _
           DraftValue(mDraftDays, treatment) Then
            Err.Raise vbObjectError + 2935, "SavePatientProgramAtomic", _
                "Αποτυχία επαλήθευσης ημερών για: " & treatment
        End If
        If providerCols(index) > 0 Then
            If Trim$(CStr(ws.Cells(patientRow, providerCols(index)).Value)) <> _
               DraftValue(mDraftProviders, treatment) Then
                Err.Raise vbObjectError + 2936, "SavePatientProgramAtomic", _
                    "Αποτυχία επαλήθευσης provider για: " & treatment
            End If
        End If
    Next index

    ThisWorkbook.Save
    Application.EnableEvents = previousEvents
    eventsCaptured = False
    lblStatus.Caption = "Το πρόγραμμα αποθηκεύτηκε επιτυχώς για " & CStr(includedCount) & " θεραπείες."
    MsgBox "Το πρόγραμμα του ασθενούς αποθηκεύτηκε επιτυχώς.", _
           vbInformation, "Αποθήκευση προγράμματος"
    Exit Sub

SaveError:
    errorText = Err.Description
    On Error Resume Next
    If writesStarted Then
        Application.EnableEvents = False
        RestoreSnapshots ws, oldValues, oldFormats
        ws.Rows(patientRow).Calculate
    End If
    If eventsCaptured Then Application.EnableEvents = previousEvents
    On Error GoTo 0
    Err.Raise vbObjectError + 2937, "SavePatientProgramAtomic", errorText
End Sub

Private Sub cmdSaveProgram_Click()
    On Error GoTo SaveButtonError
    SavePatientProgramAtomic
    Exit Sub
SaveButtonError:
    lblStatus.Caption = "Η αποθήκευση δεν ολοκληρώθηκε. Δεν διατηρήθηκαν μερικές αλλαγές."
    MsgBox Err.Description, vbCritical, "Αποθήκευση προγράμματος"
End Sub

Private Sub cmdClose_Click()
    SaveCurrentDraft
    Unload Me
End Sub
'''


def _get_component(vbproject, component_name: str):
    try:
        return vbproject.VBComponents(component_name)
    except Exception:
        return None


def _replace_code(component, code: str) -> None:
    code_module = component.CodeModule
    count = int(getattr(code_module, "CountOfLines", 0) or 0)
    if count:
        code_module.DeleteLines(1, count)
    code_module.AddFromString(code)


def _ensure_control(designer, prog_id: str, name: str, caption: str | None, left: float, top: float, width: float, height: float, *, position_control):
    try:
        control = designer.Controls(name)
    except Exception:
        control = designer.Controls.Add(prog_id, name, True)
    if caption is not None:
        control.Caption = caption
    position_control(control, left, top)
    try:
        control.Width = width
        control.Height = height
    except Exception:
        pass
    return control


def install_patient_program_ui(vbproject, *, position_control) -> None:
    module = _get_component(vbproject, PATIENT_PROGRAM_MODULE_NAME)
    if module is None:
        module = vbproject.VBComponents.Add(1)
        module.Name = PATIENT_PROGRAM_MODULE_NAME
    _replace_code(module, PATIENT_PROGRAM_MODULE_CODE)

    form = _get_component(vbproject, PATIENT_PROGRAM_FORM_NAME)
    if form is None:
        form = vbproject.VBComponents.Add(3)
        form.Name = PATIENT_PROGRAM_FORM_NAME
    designer = form.Designer
    designer.Caption = "Πρόγραμμα θεραπείας ασθενούς"
    try:
        designer.Width = 1045
        designer.Height = 635
    except Exception:
        pass

    controls = (
        ("Forms.Label.1", "lblTitle", "Πρόγραμμα θεραπείας ασθενούς", 18, 16, 520, 26),
        ("Forms.Label.1", "lblPatient", "Ασθενής:", 18, 48, 960, 22),
        ("Forms.Label.1", "lblHint", "", 18, 76, 990, 38),
        ("Forms.Label.1", "lblColTreatment", "Θεραπεία", 18, 122, 135, 18),
        ("Forms.Label.1", "lblColIncluded", "Στο πρ.", 163, 122, 40, 18),
        ("Forms.Label.1", "lblColDays", "Ημέρες", 205, 122, 100, 18),
        ("Forms.Label.1", "lblColTime", "Ώρα", 315, 122, 60, 18),
        ("Forms.Label.1", "lblColProvider", "Θεραπευτής / όνομα", 385, 122, 200, 18),
        ("Forms.ListBox.1", "lstTreatments", None, 18, 144, 575, 310),
        ("Forms.CommandButton.1", "cmdValidateGroups", "Έλεγχος εβδομαδιαίου προγράμματος", 18, 470, 230, 30),
        ("Forms.Label.1", "lblEditing", "Ρυθμίσεις θεραπείας", 620, 122, 390, 20),
        ("Forms.Label.1", "lblDays", "Ημέρες", 620, 262, 300, 18),
        ("Forms.ComboBox.1", "cboDayPattern", None, 620, 282, 300, 22),
        ("Forms.Label.1", "lblTime", "Ώρα", 620, 320, 300, 18),
        ("Forms.ComboBox.1", "cboTime", None, 620, 340, 300, 22),
        ("Forms.Label.1", "lblProvider", "Θεραπευτής / όνομα", 620, 378, 350, 18),
        ("Forms.ComboBox.1", "cboProvider", None, 620, 398, 350, 22),
        ("Forms.ListBox.1", "lstGroups", None, 620, 144, 390, 76),
        ("Forms.CommandButton.1", "cmdGroupNew", "Νέα", 620, 226, 72, 26),
        ("Forms.CommandButton.1", "cmdGroupAdd", "Προσθήκη", 698, 226, 92, 26),
        ("Forms.CommandButton.1", "cmdGroupUpdate", "Ενημέρωση", 796, 226, 98, 26),
        ("Forms.CommandButton.1", "cmdGroupRemove", "Αφαίρεση", 900, 226, 98, 26),
        ("Forms.Label.1", "lblPreference", "", 620, 438, 390, 42),
        ("Forms.Label.1", "lblStatus", "", 620, 482, 390, 48),
        ("Forms.CommandButton.1", "cmdAutoComplete", "Αυτόματη συμπλήρωση", 620, 540, 180, 30),
        ("Forms.CommandButton.1", "cmdSaveProgram", "Αποθήκευση προγράμματος", 810, 540, 200, 30),
        ("Forms.CommandButton.1", "cmdClose", "Κλείσιμο", 890, 580, 120, 30),
    )
    for prog_id, name, caption, left, top, width, height in controls:
        control = _ensure_control(
            designer, prog_id, name, caption, left, top, width, height,
            position_control=position_control,
        )
        if name in {"lblHint", "lblPreference", "lblStatus"}:
            try:
                control.WordWrap = True
            except Exception:
                pass

    _replace_code(form, PATIENT_PROGRAM_FORM_CODE)
