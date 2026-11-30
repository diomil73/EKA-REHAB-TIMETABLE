from pathlib import Path

from rehab_excel.patient_program_form_vba import (
    PATIENT_PROGRAM_FORM_CODE,
    PATIENT_PROGRAM_MODULE_CODE,
)

PATIENT_PROGRAM_INSTALLER_SOURCE = (
    Path(__file__).resolve().parents[1]
    / "Python"
    / "rehab_excel"
    / "patient_program_form_vba.py"
).read_text(encoding="utf-8")


def test_program_form_loads_configuration_from_patient_program_bridge():
    runtime = PATIENT_PROGRAM_MODULE_CODE
    form = PATIENT_PROGRAM_FORM_CODE
    assert "patient_program_bridge.py" in runtime
    assert '"config-vba "' in runtime
    assert "LoadPatientProgramConfig" in runtime
    assert 'Case "TREATMENT"' in form
    assert 'Case "PROVIDER"' in form
    assert 'Case "CURRENT"' in form
    assert 'Case "DAY_PATTERN"' in form
    assert 'Case "STANDARD_SLOT"' in form
    assert 'Case "RECLINED_SLOT"' in form


def test_program_form_preloads_existing_program_into_same_draft():
    code = PATIENT_PROGRAM_FORM_CODE
    assert 'Case "CURRENT"' in code
    assert "mIncluded(treatment) = True" in code
    assert "AddCurrentGroup treatment, Trim$(fields(2)), Trim$(fields(3)), Trim$(fields(4))" in code
    assert "Private mCurrentGroups As Object" in code
    assert "CurrentGroupCount(treatment)" in code
    assert "Φορτώθηκε το υπάρχον πρόγραμμα" in code


def test_program_form_uses_one_active_treatment_editor_at_a_time():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "lstTreatments.MultiSelect = 0" in code
    assert "lstTreatments.ListStyle = 1" in code
    assert "lstTreatments.AddItem treatment" in code
    assert "mCurrentTreatment = newTreatment" in code
    assert "mIncluded(newTreatment) = True" in code
    assert "cboTreatment" not in code


def test_program_form_shows_each_treatments_draft_values_in_summary_columns():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "lstTreatments.ColumnCount = 5" in code
    assert "lstTreatments.ColumnWidths" in code
    assert "Private Sub RefreshTreatmentRow" in code
    assert 'lstTreatments.List(i, 1) = "✓"' in code
    assert "lstTreatments.List(i, 2) = DraftValue(mDraftDays, treatment)" in code
    assert "lstTreatments.List(i, 3) = DraftValue(mDraftTimes, treatment)" in code
    assert "lstTreatments.List(i, 4) = DraftValue(mDraftProviders, treatment)" in code
    assert "RefreshTreatmentRow mCurrentTreatment" in code
    assert "RefreshAllTreatmentRows" in code


def test_program_form_keeps_included_treatments_separate_from_active_selection():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Private mIncluded As Object" in code
    assert 'Set mIncluded = CreateObject("Scripting.Dictionary")' in code
    assert "Private Function IsIncluded" in code
    assert "If IsIncluded(treatment) Then" in code
    assert "If lstTreatments.Selected(i) Then" not in code


def test_program_form_keeps_independent_draft_fields_per_treatment():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "mDraftDays" in code
    assert "mDraftTimes" in code
    assert "mDraftProviders" in code
    assert "SaveCurrentDraft" in code
    assert "LoadCurrentTreatmentEditor" in code
    assert "mIncluded(mCurrentTreatment) = True" in code


def test_program_form_separates_provider_support_from_provider_requirement():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Private mRequiresProviders As Object" in code
    assert "Private Function SupportsProvider" in code
    assert "Private Function RequiresProvider" in code
    assert 'mRequiresProviders(treatment) = (Trim$(fields(4)) = "1")' in code
    assert 'StrComp(CStr(mProviderKinds(treatment)), "none", vbTextCompare) <> 0' in code


def test_program_form_allows_optional_manual_names_outside_physiotherapy():
    code = PATIENT_PROGRAM_FORM_CODE
    assert 'lblProvider.Caption = "Όνομα για " & treatment & " (προαιρετικό)"' in code
    assert "cboProvider.Style = 0" in code
    assert "cboProvider.MatchRequired = False" in code
    assert 'lblProvider.Caption = "Θεραπευτής για " & treatment & " *"' in code
    assert "cboProvider.Style = 2" in code
    assert "cboProvider.MatchRequired = True" in code


def test_program_form_populates_provider_list_when_available_but_keeps_optional_field_visible():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "For Each item In mProviders(treatment)" in code
    assert "cboProvider.AddItem CStr(item)" in code
    assert "If SupportsProvider(treatment) Then" in code
    assert "lblProvider.Visible = True" in code
    assert "cboProvider.Visible = True" in code


def test_program_form_populates_time_choices_for_active_treatment():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "For Each item In mStandardSlots" in code
    assert "For Each item In mReclinedSlots" in code
    assert "cboTime.AddItem CStr(item)" in code


def test_program_form_exposes_recliner_adjacency_preference():
    code = PATIENT_PROGRAM_FORM_CODE
    assert 'StrComp(treatment, "Ανακλινόμενο", vbTextCompare) = 0' in code
    assert "mReclinedSlots" in code
    assert "το Ανακλινόμενο θα τοποθετείται πριν ή μετά τη ΦΘ" in code


def test_program_form_calls_real_automatic_completion_bridge_for_all_included_treatments():
    runtime = PATIENT_PROGRAM_MODULE_CODE
    form = PATIENT_PROGRAM_FORM_CODE
    assert '"complete-vba "' in runtime
    assert "CompletePatientProgram" in runtime
    assert "BuildAutomaticRequestArguments" in form
    assert "If IsIncluded(treatment) Then" in form
    assert '" --request "' in form
    assert "response = CompletePatientProgram(mPatientId, requestArguments)" in form
    assert "ApplyAutomaticCompletion response" in form


def test_optional_manual_names_do_not_constrain_automatic_solver():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Function BuildAutomaticRequestArguments")
    end = code.index("Private Sub ApplyAutomaticCompletion", start)
    procedure = code[start:end]
    assert 'providerPayload = ""' in procedure
    assert "If RequiresProvider(treatment) Then" in procedure
    assert "providerPayload = DraftValue(mDraftProviders, treatment)" in procedure
    assert "DraftValue(mDraftProviders, treatment)" not in procedure.split("If RequiresProvider(treatment) Then")[0]


def test_program_form_only_fills_missing_draft_fields_from_solver():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "If Not mDraftDays.Exists(treatment)" in code
    assert "If Not mDraftTimes.Exists(treatment)" in code
    assert "If Not mDraftProviders.Exists(treatment)" in code
    assert 'Case "UNRESOLVED"' in code
    assert "RefreshAllTreatmentRows" in code
    assert "Μπορείς να ανοίξεις οποιαδήποτε θεραπεία και να τις αλλάξεις" in code


def test_save_button_enables_only_when_every_included_treatment_is_complete():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Private Function TreatmentIsComplete" in code
    assert "Private Function DraftIsComplete" in code
    assert "If RequiresProvider(treatment) Then" in code
    assert "cmdSaveProgram.Enabled = (DraftIsComplete() And Not HasMultipleCurrentGroups())" in code


def test_atomic_save_resolves_all_headers_and_snapshots_before_first_write():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub SavePatientProgramAtomic")
    save = code[start:]
    resolve_pos = save.index("timeCols(index) = FindPlannerHeader")
    snapshot_pos = save.index("SnapshotCell ws, patientRow, timeCols(index)")
    events_off_pos = save.index("Application.EnableEvents = False")
    first_write_pos = save.index("ws.Cells(patientRow, timeCols(index)).Value =")
    assert resolve_pos < snapshot_pos < events_off_pos < first_write_pos
    assert 'timeHeader = treatment & "_Ώρα"' in save
    assert 'daysHeader = treatment & "_Ημέρες"' in save
    assert 'ProviderHeaderName = "Ψυχ_Ψυχολόγος"' in code
    assert "If Not SupportsProvider(treatment) Then Exit Function" in code


def test_atomic_save_writes_optional_names_when_provider_column_exists():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub SavePatientProgramAtomic")
    end = code.index("Private Sub cmdSaveProgram_Click", start)
    save = code[start:end]
    assert "If providerCols(index) > 0 Then" in save
    assert "ws.Cells(patientRow, providerCols(index)).Value = DraftValue(mDraftProviders, treatment)" in save
    assert "RequiresProvider(treatment) Or Len(DraftValue(mDraftProviders, treatment)) > 0" in save


def test_atomic_save_writes_all_fields_verifies_and_saves_once():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub SavePatientProgramAtomic")
    end = code.index("Private Sub cmdSaveProgram_Click", start)
    save = code[start:end]
    assert 'NumberFormat = "hh:mm"' in save
    assert "Αποτυχία επαλήθευσης ώρας" in save
    assert "Αποτυχία επαλήθευσης ημερών" in save
    assert "Αποτυχία επαλήθευσης provider" in save
    assert save.count("ThisWorkbook.Save") == 1


def test_atomic_save_rolls_back_and_restores_event_state_on_failure():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub SavePatientProgramAtomic")
    end = code.index("Private Sub cmdSaveProgram_Click", start)
    save = code[start:end]
    assert "previousEvents = Application.EnableEvents" in save
    assert "RestoreSnapshots ws, oldValues, oldFormats" in save
    assert "If eventsCaptured Then Application.EnableEvents = previousEvents" in save
    assert "Application.EnableEvents = previousEvents" in save


def test_save_button_calls_atomic_program_save():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Private Sub cmdSaveProgram_Click()" in code
    assert "SavePatientProgramAtomic" in code
    assert "Δεν διατηρήθηκαν μερικές αλλαγές" in code


def test_program_form_stays_modeless_and_guarded_against_double_open():
    code = PATIENT_PROGRAM_MODULE_CODE
    start = code.index("Public Sub OpenPatientScheduling")
    procedure = code[start:]
    assert "If frmPatientScheduling.Visible Then Exit Sub" in procedure
    assert "frmPatientScheduling.Show vbModeless" in procedure


def test_program_form_accumulates_repeated_current_rows_in_ordered_collections():
    code = PATIENT_PROGRAM_FORM_CODE
    assert 'Set mCurrentGroups = CreateObject("Scripting.Dictionary")' in code
    assert "Private Sub AddCurrentGroup" in code
    assert "groups.Add Array(dayPattern, rawTime, provider)" in code
    assert "Private Function CurrentGroupCount" in code
    assert "For Each item In groups" in code


def test_program_form_displays_all_repeated_current_rows_without_collapsing():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "CurrentGroupSummary(treatment, 0)" in code
    assert "CurrentGroupSummary(treatment, 1)" in code
    assert "CurrentGroupSummary(treatment, 2)" in code
    assert 'CurrentGroupCount(treatment) > 1' in code


def test_program_form_blocks_lossy_edit_auto_completion_and_legacy_save_for_multiple_rows():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "If CurrentGroupCount(newTreatment) > 1 Then" in code
    assert "If CurrentGroupCount(mCurrentTreatment) > 1 Then Exit Sub" in code
    assert "Not HasMultipleCurrentGroups()" in code
    assert "Η παλιά αποθήκευση μίας ώρας/ημερών δεν επιτρέπεται να τις συμπτύξει" in code
    assert "Η νέα συναλλαγή δεν έχει ενεργοποιηθεί ακόμη" in code


def test_single_current_row_remains_compatible_with_legacy_editor():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "LoadSingleCurrentGroupIntoLegacyDraft treatment" in code
    assert "If CurrentGroupCount(treatment) <> 1 Then Exit Sub" in code
    assert "If CurrentGroupCount(treatment) > 1 Then Exit Function" in code

def test_grouped_editor_switch_resets_selection_and_blocks_uncommitted_changes():
    code = PATIENT_PROGRAM_FORM_CODE
    guard_start = code.index("Private Function GroupEditorHasUncommittedChanges")
    guard_end = code.index("Private Sub RestoreTreatmentSelection", guard_start)
    guard = code[guard_start:guard_end]
    assert "If mSelectedGroupIndex > 0 Then" in guard
    assert "item = groups(mSelectedGroupIndex)" in guard
    assert "CStr(item(0)) <> Trim$(cboDayPattern.Value)" in guard
    assert "CStr(item(1)) <> Trim$(cboTime.Value)" in guard
    assert "CStr(item(2)) <> Trim$(cboProvider.Value)" in guard
    assert "Len(Trim$(cboDayPattern.Value)) > 0" in guard

    selection_start = code.index("Private Sub lstTreatments_Click")
    selection_end = code.index("Private Sub SaveCurrentDraft", selection_start)
    selection = code[selection_start:selection_end]
    assert "If GroupEditorHasUncommittedChanges() Then" in selection
    assert "RestoreTreatmentSelection mCurrentTreatment" in selection
    assert selection.index("mSelectedGroupIndex = 0") < selection.index(
        "mCurrentTreatment = newTreatment"
    )
    assert "SaveCurrentDraft" in selection

    new_start = code.index("Private Sub cmdGroupNew_Click")
    new_end = code.index("Private Sub cmdGroupAdd_Click", new_start)
    new_handler = code[new_start:new_end]
    assert "If GroupEditorHasUncommittedChanges() Then" in new_handler
    assert "Πάτησε Ενημέρωση ή Προσθήκη πριν ξεκινήσεις νέα ομάδα." in new_handler
    assert new_handler.index("GroupEditorHasUncommittedChanges()") < new_handler.index(
        "mSelectedGroupIndex = 0"
    )



def test_program_form_has_lossless_draft_group_editor_controls():
    code = PATIENT_PROGRAM_FORM_CODE
    installer = PATIENT_PROGRAM_INSTALLER_SOURCE
    assert '("Forms.ListBox.1", "lstGroups"' in installer
    assert '("Forms.CommandButton.1", "cmdGroupNew"' in installer
    assert '("Forms.CommandButton.1", "cmdGroupAdd"' in installer
    assert '("Forms.CommandButton.1", "cmdGroupUpdate"' in installer
    assert '("Forms.CommandButton.1", "cmdGroupRemove"' in installer
    assert "Private Sub cmdGroupNew_Click" in code
    assert "Private Sub RenderCurrentGroups" in code
    assert "Private Sub LoadGroupAtIndex" in code
    assert "Private Sub ReplaceGroupAtIndex" in code
    assert "groups.Add Array(dayPattern, rawTime, provider)" in code


def test_program_form_group_editor_keeps_changes_draft_only_and_save_disabled():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Η ομάδα προστέθηκε στο πρόχειρο. Δεν έχει αποθηκευτεί στο Excel." in code
    assert "Η ομάδα ενημερώθηκε στο πρόχειρο. Δεν έχει αποθηκευτεί στο Excel." in code
    assert "Η ομάδα αφαιρέθηκε από το πρόχειρο. Δεν έχει αποθηκευτεί στο Excel." in code
    assert "If CBool(mGroupEditMode(CStr(key))) Then" in code
    assert "cmdSaveProgram.Enabled = (DraftIsComplete() And Not HasMultipleCurrentGroups())" in code


def test_program_form_group_editor_transitions_single_legacy_draft_without_duplicate():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "alreadyEditingGroups = False" in code
    assert "If Not alreadyEditingGroups Then" in code
    assert "EnsureGroupEditMode mCurrentTreatment" in code
    assert 'cboDayPattern.Value = ""' in code
    assert "mSelectedGroupIndex = 0" in code



def test_group_editor_transition_carries_forward_single_group_edits():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub EnsureGroupEditMode")
    end = code.index("Private Sub LoadGroupAtIndex", start)
    transition = code[start:end]
    assert "ElseIf groups.Count = 1 Then" in transition
    assert "draftItem = Array(DraftValue(mDraftDays, treatment)" in transition
    assert "Set mCurrentGroups(treatment) = newGroups" in transition



def test_group_mode_summary_and_add_action_preserve_clear_selection_state():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "mGroupEditMode.Exists(treatment) And CBool(mGroupEditMode(treatment))" in code
    start = code.index("Private Sub cmdGroupAdd_Click")
    end = code.index("Private Sub cmdGroupUpdate_Click", start)
    add_handler = code[start:end]
    assert "mSelectedGroupIndex = 0" in add_handler
    assert 'cboDayPattern.Value = ""' in add_handler
    assert 'cboTime.Value = ""' in add_handler



def test_group_editor_add_update_remove_handlers_mutate_only_ordered_draft_collection():
    code = PATIENT_PROGRAM_FORM_CODE
    add_start = code.index("Private Sub cmdGroupAdd_Click")
    update_start = code.index("Private Sub cmdGroupUpdate_Click", add_start)
    remove_start = code.index("Private Sub cmdGroupRemove_Click", update_start)
    close_start = code.index("Private Sub cboDayPattern_Change", remove_start)
    add_handler = code[add_start:update_start]
    update_handler = code[update_start:remove_start]
    remove_handler = code[remove_start:close_start]
    assert "groups.Add Array(" in add_handler
    assert "ReplaceGroupAtIndex mSelectedGroupIndex" in update_handler
    assert "For i = 1 To oldGroups.Count" in remove_handler
    assert "If i <> mSelectedGroupIndex Then" in remove_handler
    assert "EnsureGroupEditMode mCurrentTreatment" in remove_handler
    assert remove_handler.index("EnsureGroupEditMode mCurrentTreatment") < remove_handler.index(
        "Set oldGroups = mCurrentGroups(mCurrentTreatment)"
    )
    assert "ThisWorkbook.Save" not in add_handler + update_handler + remove_handler



def test_program_form_loads_authoritative_source_cell_mapping_records():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Private mSourceCells As Object" in code
    assert 'Set mSourceCells = CreateObject("Scripting.Dictionary")' in code
    assert 'Case "SOURCE_CELL"' in code
    assert "mSourceCells(fields(1)) = fields(2)" in code



def test_program_form_exposes_read_only_grouped_expansion_validation():
    runtime = PATIENT_PROGRAM_MODULE_CODE
    code = PATIENT_PROGRAM_FORM_CODE
    installer = PATIENT_PROGRAM_INSTALLER_SOURCE
    assert "Public Function ExpandPatientProgramGroups" in runtime
    assert '"expand-editor-vba "' in runtime
    assert "Private Function BuildGroupedExpansionRequestArguments" in code
    assert "For Each item In groups" in code
    assert "mSourceCells(treatment)" in code
    assert "Private Sub cmdValidateGroups_Click" in code
    assert "ExpandPatientProgramGroups(" in code
    assert '("Forms.CommandButton.1", "cmdValidateGroups"' in installer
    validation = code[
        code.index("Private Sub cmdValidateGroups_Click"):
        code.index("Private Sub cmdGroupNew_Click")
    ]
    assert "Δεν έγινε αποθήκευση στο Excel." in validation
    assert "ThisWorkbook.Save" not in validation


def test_grouped_expansion_builder_blocks_uncommitted_values_and_requires_explicit_existing_treatment_clear():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Function BuildGroupedExpansionRequestArguments")
    end = code.index("Private Sub cmdValidateGroups_Click", start)
    builder = code[start:end]
    assert "Πάτησε Ενημέρωση πριν από τον έλεγχο" in builder
    assert "Πάτησε Προσθήκη πριν από τον έλεγχο" in builder
    assert "mHadCurrentGroups.Exists(treatment) And groupMode" in builder
    assert '" --clear-treatment "' in builder
    assert "Για νέα θεραπεία πρόσθεσε τουλάχιστον μία ομάδα." in builder
    assert "Δεν βρέθηκε έγκυρο κελί προέλευσης" in builder



def test_group_add_requires_explicit_new_when_an_existing_group_is_selected():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub cmdGroupAdd_Click")
    end = code.index("Private Sub cmdGroupUpdate_Click", start)
    handler = code[start:end]
    assert "If mSelectedGroupIndex > 0 Then" in handler
    assert "Για νέα εγγραφή πάτησε πρώτα Νέα." in handler



def test_runtime_bridge_path_literals_use_stable_lowercase_windows_directory():
    runtime = PATIENT_PROGRAM_MODULE_CODE
    assert r'"\python\tools\patient_program_bridge.py"' in runtime
    assert r'"\..\python\tools\patient_program_bridge.py"' in runtime
    assert r'"\..\..\python\tools\patient_program_bridge.py"' in runtime
    assert r'"\Python\tools\patient_program_bridge.py"' not in runtime


def test_form_tracks_original_groups_to_distinguish_explicit_clear_from_empty_new_draft():
    code = PATIENT_PROGRAM_FORM_CODE
    assert "Private mHadCurrentGroups As Object" in code
    assert 'Set mHadCurrentGroups = CreateObject("Scripting.Dictionary")' in code
    assert 'mHadCurrentGroups(treatment) = True' in code
    builder = code[
        code.index("Private Function BuildGroupedExpansionRequestArguments"):
        code.index("Private Sub cmdValidateGroups_Click")
    ]
    assert "If groups.Count = 0 Then" in builder
    assert "If mHadCurrentGroups.Exists(treatment) And groupMode Then" in builder
    assert 'clearPayload = treatment & "|" & CStr(mSourceCells(treatment))' in builder
    assert "slotRequestCount = 0 And clearRequestCount > 0" in builder
    assert "πριν εγκριθεί ρητά η περίπτωση κενού προγράμματος" in builder


def test_form_validation_counts_explicit_clear_records_without_writing_workbook():
    code = PATIENT_PROGRAM_FORM_CODE
    validation = code[
        code.index("Private Sub cmdValidateGroups_Click"):
        code.index("Private Sub cmdGroupNew_Click")
    ]
    assert "Dim clearCount As Long" in validation
    assert 'ElseIf fields(0) = "CLEAR" Then' in validation
    assert "If slotCount = 0 Then" in validation
    assert "Δεν επιτρέπεται η αφαίρεση όλων των ενεργών θεραπειών" in validation
    assert "ρητές αφαιρέσεις θεραπειών" in validation
    assert "ThisWorkbook.Save" not in validation


def test_form_validation_rejects_all_program_empty_even_when_clear_records_exist():
    code = PATIENT_PROGRAM_FORM_CODE
    validation = code[
        code.index("Private Sub cmdValidateGroups_Click"):
        code.index("Private Sub cmdGroupNew_Click")
    ]
    assert "If slotCount = 0 Then" in validation
    assert "clearCount" in validation
    assert "πριν εγκριθεί ρητά η περίπτωση κενού προγράμματος" in validation

def test_grouped_editor_blocks_uncommitted_changes_when_switching_group_list_item():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub lstGroups_Click")
    end = code.index("End Sub", start)
    handler = code[start:end]
    assert "GroupEditorHasUncommittedChanges()" in handler
    assert "lstGroups.ListIndex = mSelectedGroupIndex - 1" in handler
    assert "lstGroups.ListIndex = -1" in handler
    assert "Πάτησε Ενημέρωση ή Προσθήκη πριν αλλάξεις ομάδα." in handler
    assert "EnsureGroupEditMode mCurrentTreatment" in handler
    assert "LoadGroupAtIndex requestedIndex" in handler
    assert handler.index("GroupEditorHasUncommittedChanges()") < handler.index(
        "EnsureGroupEditMode mCurrentTreatment"
    ) < handler.index("LoadGroupAtIndex requestedIndex")


def test_grouped_editor_remove_blocks_uncommitted_changes_before_mutating_collection():
    code = PATIENT_PROGRAM_FORM_CODE
    start = code.index("Private Sub cmdGroupRemove_Click")
    end = code.index("End Sub", start)
    handler = code[start:end]
    assert "If GroupEditorHasUncommittedChanges() Then" in handler
    assert "Πάτησε Ενημέρωση ή Προσθήκη πριν αφαιρέσεις ομάδα." in handler
    assert handler.index("GroupEditorHasUncommittedChanges()") < handler.index(
        "Set oldGroups = mCurrentGroups(mCurrentTreatment)"
    )
    assert handler.index("GroupEditorHasUncommittedChanges()") < handler.index(
        "EnsureGroupEditMode mCurrentTreatment"
    )
    assert "ThisWorkbook.Save" not in handler

