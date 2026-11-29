from rehab_excel.patient_program_form_vba import (
    PATIENT_PROGRAM_FORM_CODE,
    PATIENT_PROGRAM_MODULE_CODE,
)
from rehab_excel.patient_program_master_render_vba import (
    CONFLICT_FORM_CODE,
    MASTER_RENDER_MODULE_CODE,
    MASTER_RENDER_MODULE_NAME,
    _ensure_conflict_control,
    _patch_code_module,
    _patch_patient_edit_refresh,
    _patch_program_conflict_validation,
    _patch_runtime_validation,
)


def test_master_renderer_builds_time_days_and_optional_provider_lines():
    code = MASTER_RENDER_MODULE_CODE
    assert MASTER_RENDER_MODULE_NAME == "PatientProgramMasterRender"
    assert 'timeCol = FindHeaderColumn(planner, treatment & "_Ώρα")' in code
    assert 'daysCol = FindHeaderColumn(planner, treatment & "_Ημέρες")' in code
    assert 'ProviderHeaderName = treatment & "_Θεραπευτής"' in code
    assert 'ProviderHeaderName = "Ψυχ_Ψυχολόγος"' in code
    assert 'TimeText = Format$(rawValue, "hh:mm")' in code
    assert "result = result & vbLf" in code


def test_master_renderer_uses_general_format_for_composite_text_not_hhmm_number_format():
    code = MASTER_RENDER_MODULE_CODE
    assert '.NumberFormat = "General"' in code
    assert '.Value = BuildTreatmentDisplay(planner, plannerRow, treatment)' in code
    assert '.WrapText = True' in code


def test_master_renderer_maps_all_patient_program_treatments_to_master_columns():
    code = MASTER_RENDER_MODULE_CODE
    expected = {
        4: "ΦΘ",
        5: "Ρομποτικό",
        6: "Πισίνα",
        7: "Ανακλινόμενο",
        8: "Εργο",
        9: "Λογο",
        10: "ΕΦΑ",
    }
    for column, treatment in expected.items():
        assert f'WriteTreatmentCell master.Cells(masterRow, {column}), planner, plannerRow, "{treatment}"' in code
    assert '"ΨΥΧΟΛΟΓΟΙ"' in code
    assert 'WriteTreatmentCell master.Cells(masterRow, 11), planner, plannerRow, "Ψυχ"' in code


def test_master_renderer_guards_empty_patient_cells_before_split():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function FirstLine")
    end = code.index("Private Function FindMasterPatientRow", start)
    first_line = code[start:end]
    assert 'normalized = Trim$(Replace(valueText, vbCrLf, vbLf))' in first_line
    assert 'If Len(normalized) = 0 Then' in first_line
    assert 'FirstLine = ""' in first_line
    assert 'Exit Function' in first_line
    assert 'parts = Split(normalized, vbLf)' in first_line


def test_master_renderer_reports_precise_runtime_stage_on_failure():
    code = MASTER_RENDER_MODULE_CODE
    assert 'renderStage = "opening PATIENTS"' in code
    assert 'renderStage = "opening PATIENT_PLANNER"' in code
    assert 'renderStage = "opening MASTER_SCHEDULE"' in code
    assert 'renderStage = "locating patient rows"' in code
    assert 'renderStage = "locating MASTER row"' in code
    assert 'renderStage = "writing treatment cells"' in code
    assert '"MASTER refresh failed at " & renderStage & ": " & errorText' in code


def _fake_code_module(text):
    class FakeCodeModule:
        def __init__(self, source):
            self.text = source
            self.add_count = 0

        @property
        def CountOfLines(self):
            return len(self.text.splitlines())

        def Lines(self, start, count):
            return self.text

        def DeleteLines(self, start, count):
            self.text = ""

        def AddFromString(self, source):
            self.text = source
            self.add_count += 1

    return FakeCodeModule(text)


def test_master_render_patcher_matches_vbe_crlf_code_with_lf_markers():
    module = _fake_code_module(
        "before\r\n"
        "    ThisWorkbook.Save\r\n"
        "    Application.EnableEvents = previousEvents\r\n"
        "after\r\n"
    )

    _patch_code_module(
        module,
        "    ThisWorkbook.Save\n    Application.EnableEvents = previousEvents",
        "    RefreshMasterPatientProgram mPatientId\n"
        "    ThisWorkbook.Save\n"
        "    Application.EnableEvents = previousEvents",
        description="patient-program save refresh",
    )

    assert "RefreshMasterPatientProgram mPatientId" in module.text
    assert "ThisWorkbook.Save" in module.text


def test_master_render_patcher_is_idempotent_after_refresh_is_present():
    module = _fake_code_module(
        "    RefreshMasterPatientProgram mPatientId\r\n"
        "    ThisWorkbook.Save\r\n"
        "    Application.EnableEvents = previousEvents\r\n"
    )

    _patch_code_module(
        module,
        "    ThisWorkbook.Save\n    Application.EnableEvents = previousEvents",
        "    RefreshMasterPatientProgram mPatientId\n"
        "    ThisWorkbook.Save\n"
        "    Application.EnableEvents = previousEvents",
        description="patient-program save refresh",
    )

    assert module.add_count == 0


def test_patient_program_runtime_gets_shared_validation_bridge():
    module = _fake_code_module(PATIENT_PROGRAM_MODULE_CODE.replace("\n", "\r\n"))

    _patch_runtime_validation(module)

    assert "Public Function ValidatePatientProgram" in module.text
    assert '"validate-vba "' in module.text


def test_patient_program_runtime_validation_patch_is_procedure_scoped():
    module = _fake_code_module(
        "Option Explicit\r\n"
        "\r\n"
        "Public Function CompletePatientProgram(ByVal patientId As String, ByVal requestArguments As String) As String\r\n"
        "    CompletePatientProgram = RunProgramBridge(\"different spacing is fine\")\r\n"
        "End Function\r\n"
        "\r\n"
        "Public Function SomeOtherFunction() As String\r\n"
        "    SomeOtherFunction = \"ok\"\r\n"
        "End Function\r\n"
    )

    _patch_runtime_validation(module)

    assert "Public Function ValidatePatientProgram" in module.text
    assert module.text.index("Public Function ValidatePatientProgram") < module.text.index(
        "Public Function SomeOtherFunction"
    )


def test_patient_program_runtime_validation_patch_is_idempotent():
    module = _fake_code_module(
        PATIENT_PROGRAM_MODULE_CODE.replace(
            "Public Function FindPatientDisplayName",
            "Public Function ValidatePatientProgram(ByVal patientId As String, ByVal requestArguments As String) As String\n"
            "    ValidatePatientProgram = \"already here\"\n"
            "End Function\n\n"
            "Public Function FindPatientDisplayName",
        ).replace("\n", "\r\n")
    )

    _patch_runtime_validation(module)

    assert module.add_count == 0


def test_patient_program_form_validates_conflicts_before_auto_and_before_writes():
    module = _fake_code_module(PATIENT_PROGRAM_FORM_CODE.replace("\n", "\r\n"))

    _patch_program_conflict_validation(module)

    code = module.text
    assert "Private Function CurrentConflictText() As String" in code
    assert "ValidatePatientProgram(mPatientId, requestArguments)" in code
    assert 'MsgBox conflictText & vbCrLf & vbCrLf &' in code
    assert '"Διόρθωσε τη σύγκρουση και ξαναπάτησε Αυτόματη συμπλήρωση."' in code
    assert "If Not ConfirmConflictOverride(conflictText) Then" in code
    assert 'lblStatus.Caption = "Η αποθήκευση ακυρώθηκε για να διορθωθεί η σύγκρουση."' in code
    assert code.index("conflictText = CurrentConflictText()", code.index("Private Sub SavePatientProgramAtomic")) < code.index(
        'Set ws = ThisWorkbook.Worksheets("PATIENT_PLANNER")',
        code.index("Private Sub SavePatientProgramAtomic"),
    )


def test_conflict_form_has_explicit_continue_and_return_choices():
    code = CONFLICT_FORM_CODE
    assert "Public ContinueSelected As Boolean" in code
    assert "Private Sub cmdContinue_Click()" in code
    assert "Private Sub cmdReturn_Click()" in code
    assert "ContinueSelected = True" in code
    assert "ContinueSelected = False" in code
    assert "Θέλετε να συνεχίσετε την αποθήκευση ή να επιστρέψετε για διόρθωση;" in code


def test_conflict_control_sizing_tolerates_vbe_width_height_rejection():
    class FakeControl:
        Caption = ""
        Left = 0
        Top = 0

        @property
        def Width(self):
            return 100

        @Width.setter
        def Width(self, value):
            raise RuntimeError("Property '<unknown>.Width' can not be set")

        @property
        def Height(self):
            return 20

        @Height.setter
        def Height(self, value):
            raise RuntimeError("Property '<unknown>.Height' can not be set")

    class FakeControls:
        def __init__(self):
            self.control = FakeControl()

        def __call__(self, name):
            return self.control

        def Add(self, prog_id, name, visible):
            return self.control

    class FakeDesigner:
        def __init__(self):
            self.Controls = FakeControls()

    control = _ensure_conflict_control(
        FakeDesigner(), "Forms.Label.1", "lblConflict", "", 18, 18, 570, 220
    )

    assert control.Caption == ""
    assert control.Left == 18
    assert control.Top == 18


def test_patient_edit_refresh_patch_is_scoped_to_cmdsave_and_tolerates_vbe_spacing():
    module = _fake_code_module(
        "Private Function ValidateForm() As Boolean\r\n"
        "    If Len(Trim$(cboStatus.Value)) = 0 Then Exit Function\r\n"
        "End Function\r\n"
        "\r\n"
        "Private Sub cmdSave_Click()\r\n"
        "    Dim patientId As String\r\n"
        "    patientId = Trim$(txtPatientID.Text)\r\n"
        "    UpdatePatientInWorkbook _\r\n"
        "        patientId, _\r\n"
        "        Trim$(cboStatus.Value)\r\n"
        "    MsgBox \"Οι αλλαγές αποθηκεύτηκαν επιτυχώς.\"\r\n"
        "End Sub\r\n"
    )

    _patch_patient_edit_refresh(module)

    save_block = module.text.split("Private Sub cmdSave_Click()", 1)[1]
    assert "RefreshMasterPatientProgram patientId" in save_block
    assert save_block.index("RefreshMasterPatientProgram patientId") < save_block.index(
        'MsgBox "Οι αλλαγές αποθηκεύτηκαν επιτυχώς."'
    )


def test_patient_edit_refresh_patch_is_idempotent():
    module = _fake_code_module(
        "Private Sub cmdSave_Click()\r\n"
        "    Dim patientId As String\r\n"
        "    RefreshMasterPatientProgram patientId\r\n"
        "    MsgBox \"Οι αλλαγές αποθηκεύτηκαν επιτυχώς.\"\r\n"
        "End Sub\r\n"
    )

    _patch_patient_edit_refresh(module)

    assert module.add_count == 0


def test_master_renderer_prefers_granular_weekly_rows_before_legacy_cells():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function BuildTreatmentDisplay")
    end = code.index("Private Function FindMasterHeaderRow", start)
    block = code[start:end]
    assert 'ThisWorkbook.Worksheets("PROGRAM_WEEKLY_SLOTS")' in block
    assert "BuildWeeklyTreatmentDisplay( " in block
    assert "weekly, patientId, treatment, expectedSourceCell)" in block
    assert "If Len(weeklyDisplay) > 0 Then" in block
    assert block.index("If Len(weeklyDisplay) > 0 Then") < block.index(
        'If timeCol > 0 Then result = TimeText(planner.Cells(rowIndex, timeCol).Value)'
    )


def test_master_renderer_groups_granular_rows_by_clock_and_optional_name():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function BuildWeeklyTreatmentDisplay")
    end = code.index("Private Function BuildTreatmentDisplay", start)
    block = code[start:end]
    assert 'groupKey = clockText & Chr$(30) & providerText' in block
    assert "groups.Add groupKey, days" in block
    assert "daySets.Add groupKey, daySet" in block
    assert "If Not daySet.Exists(weekdayText) Then" in block
    assert 'part = parts(0) & vbLf & dayPattern' in block
    assert "part = part & vbLf & parts(1)" in block
    assert "result = result & vbLf & vbLf" in block


def test_master_renderer_preserves_same_weekday_at_different_times_as_distinct_groups():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function BuildWeeklyTreatmentDisplay")
    end = code.index("Private Function BuildTreatmentDisplay", start)
    block = code[start:end]
    # Clock is part of the group key; the weekday de-duplication set is scoped
    # to that key, so a repeated weekday at another clock remains a separate line.
    assert 'groupKey = clockText & Chr$(30) & providerText' in block
    assert "Set daySet = daySets(groupKey)" in block
    assert "daySet.Add weekdayText, True" in block


def test_master_renderer_requires_canonical_weekly_headers_and_valid_weekday_time():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function DisplayWeeklyWeekday")
    end = code.index("Private Function BuildTreatmentDisplay", start)
    block = code[start:end]
    for header in ("PatientID", "Treatment", "Weekday", "StartTime", "Therapist", "SourceCell"):
        assert f'FindHeaderColumn(weekly, "{header}")' in block
    assert 'Case "ΔΕ": DisplayWeeklyWeekday = "Δε"' in block
    assert 'Case "ΠΑ": DisplayWeeklyWeekday = "Πα"' in block
    assert "Invalid PROGRAM_WEEKLY_SLOTS weekday" in block
    assert "PROGRAM_WEEKLY_SLOTS contains an invalid start time" in block


def test_master_renderer_rejects_weekly_rows_with_wrong_legacy_source_cell():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function BuildWeeklyTreatmentDisplay")
    end = code.index("Private Function BuildTreatmentDisplay", start)
    block = code[start:end]
    assert "ByVal expectedSourceCell As String" in block
    assert "weekly.Cells(rowIndex, sourceCol).Value" in block
    assert "Trim$(expectedSourceCell)" in block
    assert "PROGRAM_WEEKLY_SLOTS SourceCell does not match PATIENT_PLANNER" in block


def test_master_renderer_fails_closed_when_weekly_schema_exists_but_planner_time_header_is_missing():
    code = MASTER_RENDER_MODULE_CODE
    start = code.index("Private Function BuildTreatmentDisplay")
    end = code.index("Private Function FindMasterHeaderRow", start)
    block = code[start:end]
    assert "If Not weekly Is Nothing Then" in block
    assert "If timeCol = 0 Then" in block
    assert "PATIENT_PLANNER treatment time header is missing" in block
    assert "planner.Cells(rowIndex, timeCol).Address(False, False)" in block


def test_isolated_master_renderer_installer_does_not_patch_other_components():
    from rehab_excel.patient_program_master_render_vba import (
        install_patient_program_master_render_module,
    )

    class FakeCodeModule:
        def __init__(self):
            self.text = ""

        @property
        def CountOfLines(self):
            return len(self.text.splitlines())

        def DeleteLines(self, start, count):
            self.text = ""

        def AddFromString(self, source):
            self.text = source

    class FakeComponent:
        def __init__(self, name):
            self.Name = name
            self.CodeModule = FakeCodeModule()

    class FakeComponents:
        def __init__(self):
            self.items = {"ExistingModule": FakeComponent("ExistingModule")}
            self.added = []

        def __call__(self, name):
            if name not in self.items:
                raise KeyError(name)
            return self.items[name]

        def Add(self, component_type):
            component = FakeComponent("")
            self.added.append((component_type, component))
            return component

    class FakeProject:
        def __init__(self):
            self.VBComponents = FakeComponents()

    project = FakeProject()
    existing = project.VBComponents.items["ExistingModule"]
    existing.CodeModule.AddFromString("Option Explicit\nPrivate Sub Keep()\nEnd Sub")

    install_patient_program_master_render_module(project)

    assert len(project.VBComponents.added) == 1
    assert project.VBComponents.added[0][0] == 1
    assert project.VBComponents.added[0][1].Name == MASTER_RENDER_MODULE_NAME
    assert project.VBComponents.added[0][1].CodeModule.text == MASTER_RENDER_MODULE_CODE
    assert existing.CodeModule.text == "Option Explicit\nPrivate Sub Keep()\nEnd Sub"
