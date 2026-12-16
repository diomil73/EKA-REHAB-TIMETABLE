import re
from rehab_excel.patient_program_form_vba import PATIENT_PROGRAM_FORM_CODE
from rehab_excel.patient_program_transaction_vba import (
    PATIENT_PROGRAM_TRANSACTION_MODULE_CODE as CODE,
    PATIENT_PROGRAM_TRANSACTION_MODULE_NAME as MODULE_NAME,
    install_patient_program_transaction_module,
)


def test_native_grouped_transaction_is_isolated_from_legacy_save():
    assert MODULE_NAME == "PatientProgramTransaction"
    assert "Public Sub PersistGroupedPatientProgram(ByVal patientId As String, ByVal response As String)" in CODE
    assert "SavePatientProgramAtomic" not in CODE
    assert "cmdSaveProgram" not in CODE


def test_grouped_response_is_patient_bound_and_strictly_parsed():
    assert 'Case "OK"' in CODE
    assert 'Case "SLOT"' in CODE
    assert 'Case "ERROR"' in CODE
    assert "Grouped response PatientID mismatch" in CODE
    assert "SLOT PatientID mismatch" in CODE
    assert "Malformed SLOT record" in CODE
    assert "Non-canonical SLOT start time" in CODE
    assert "Duplicate grouped SLOT source weekday" in CODE
    assert "Invalid weekday in grouped response" in CODE


def test_grouped_transaction_checks_treatment_source_and_required_provider():
    assert "TxKnownTreatment" in CODE
    assert "SLOT SourceCell does not match PATIENT_PLANNER" in CODE
    assert "Required therapist missing from SLOT" in CODE
    assert "Required provider column missing" in CODE
    assert "Duplicate worksheet header" in CODE
    assert "Duplicate PatientID row" in CODE


def test_grouped_transaction_snapshots_and_restores_all_three_projections():
    assert "TxSnapshotRange weekly" in CODE
    assert "TxSnapshotCell planner" in CODE
    assert "TxSnapshotRange master" in CODE
    assert "TxRestoreSnapshot planner, plannerSnapshot" in CODE
    assert "TxRestoreSnapshot weekly, weeklySnapshot" in CODE
    assert "TxRestoreSnapshot master, masterSnapshot" in CODE
    assert "Application.EnableEvents = previousEvents" in CODE


def test_grouped_transaction_verifies_weekly_planner_and_master_before_save():
    assert "TxVerifyWeekly weekly, patientId, slots, treatments" in CODE
    assert "Legacy planner single-group mirror readback mismatch" in CODE
    assert "Legacy planner multi-group cells did not clear" in CODE
    assert "RefreshMasterPatientProgram" in CODE
    assert "MASTER grouped display readback mismatch" in CODE
    assert CODE.index("TxVerifyWeekly weekly, patientId, slots, treatments") < CODE.index("ThisWorkbook.Save")
    assert CODE.index("MASTER grouped display readback mismatch") < CODE.index("ThisWorkbook.Save")
    assert CODE.count("ThisWorkbook.Save") == 1


def test_grouped_transaction_reuses_old_rows_and_appends_without_shifting_other_patients():
    assert "oldRows.Add CStr(treatment), rowsForTreatment" in CODE
    assert "rowIndex = CLng(rowsForTreatment(rowPosition))" in CODE
    assert "rowIndex = nextRow" in CODE
    assert "weekly.Rows(" not in CODE
    assert ".Delete" not in CODE
    assert ".Insert" not in CODE
    assert "weekly.Cells(CLng(item), colIndex).ClearContents" in CODE


def test_grouped_transaction_calls_renderer_directly_inside_rollback_error_scope():
    assert "RefreshMasterPatientProgram patientId" in CODE
    assert "Application.Run" not in CODE
    assert "rendererErrorNumber" not in CODE
    assert "On Error GoTo TransactionError" in CODE

def test_grouped_transaction_fails_closed_and_rolls_back_in_memory():
    assert "On Error GoTo TransactionError" in CODE
    assert "Grouped patient-program transaction rolled back in memory" in CODE
    assert "PROGRAM_WEEKLY_SLOTS headers differ from contract" in CODE
    assert "MASTER patient header row missing" in CODE
    assert "MASTER psychology column is unavailable" in CODE
    assert "PROGRAM_WEEKLY_SLOTS row capacity exceeded" in CODE


def test_installer_changes_only_the_dedicated_standard_module():
    class FakeCodeModule:
        def __init__(self):
            self.text = ""

        @property
        def CountOfLines(self):
            return len(self.text.splitlines())

        def DeleteLines(self, start, count):
            self.text = ""

        def AddFromString(self, value):
            self.text = value

    class FakeComponent:
        def __init__(self, name):
            self.Name = name
            self.CodeModule = FakeCodeModule()

    class FakeComponents:
        def __init__(self):
            self.items = {"Unrelated": FakeComponent("Unrelated")}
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
    unrelated = project.VBComponents.items["Unrelated"]
    unrelated.CodeModule.AddFromString("Option Explicit\nPrivate Sub Keep()\nEnd Sub")

    install_patient_program_transaction_module(project)

    assert len(project.VBComponents.added) == 1
    component_type, installed = project.VBComponents.added[0]
    assert component_type == 1
    assert installed.Name == MODULE_NAME
    assert installed.CodeModule.text == CODE
    assert unrelated.CodeModule.text == "Option Explicit\nPrivate Sub Keep()\nEnd Sub"


def test_native_grouped_transaction_validates_existing_weekly_source_before_mutation():
    assert "TxValidateExistingWeeklyRows weekly, planner, patients, lastWeeklyRow" in CODE
    assert "TxLastWeeklyRow(weekly)" in CODE
    assert "Malformed existing weekly source row" in CODE
    assert "Existing weekly SourceCell does not match PATIENT_PLANNER" in CODE
    assert "Existing weekly patient slot collision" in CODE
    assert "Existing weekly row has no registered planner patient" in CODE


def test_native_grouped_transaction_preserves_existing_weekly_row_extent_across_all_columns():
    assert "For colIndex = 1 To 6" in CODE
    assert "candidate = weekly.Cells(weekly.Rows.Count, colIndex).End(xlUp).Row" in CODE
    assert "If candidate > TxLastWeeklyRow Then TxLastWeeklyRow = candidate" in CODE
    assert "TxSnapshotRange weekly, 1, lastWeeklyRow + slots.Count, 1, 6, weeklySnapshot" in CODE


def test_native_grouped_transaction_restores_application_event_state_on_failure():
    error_block = CODE.split("TransactionError:", 1)[1]
    assert "TxRestoreSnapshot planner, plannerSnapshot" in error_block
    assert "TxRestoreSnapshot weekly, weeklySnapshot" in error_block
    assert "TxRestoreSnapshot master, masterSnapshot" in error_block
    assert "If eventsCaptured Then" in error_block
    assert "Application.EnableEvents = previousEvents" in error_block
    assert "TxVerifySnapshot planner, plannerSnapshot" in error_block
    assert "TxVerifySnapshot weekly, weeklySnapshot" in error_block
    assert "TxVerifySnapshot master, masterSnapshot" in error_block


def test_native_grouped_transaction_matches_canonical_duplicate_weekday_rules():
    assert 'If treatment = "ΕΦΑ" Then slotKey = slotKey & "|" & fields(4)' in CODE
    assert 'If treatment = "ΕΦΑ" Then sourceKey = sourceKey & "|" & clockText' in CODE
    assert "Existing weekly source weekday duplicate" in CODE
    assert "Existing weekly patient slot collision" in CODE


def test_native_grouped_transaction_rechecks_patient_slot_collisions_across_treatments():
    assert "Dim patientSlots As Object" in CODE
    assert "patientSlotKey = patientId &" in CODE
    assert "Grouped patient slot collision" in CODE


def test_native_grouped_transaction_rechecks_real_treatment_durations():
    assert 'If treatment = "Ανακλινόμενο" Then' in CODE
    assert "TxDurationMinutes = 30" in CODE
    assert "TxDurationMinutes = 45" in CODE
    assert "TxValidateSlotIntervals slots" in CODE
    assert "Grouped patient programme contains overlapping treatment intervals" in CODE
    assert "leftStart < rightEnd And rightStart < leftEnd" in CODE


def test_native_grouped_transaction_preserves_legacy_mirror_only_when_lossless():
    assert "Private Function TxSingleLegacyGroup" in CODE
    assert "groupKey = Format$(item(3), \"hh:mm\") & Chr$(30) & CStr(item(4))" in CODE
    assert "planner.Cells(plannerRow, timeCol).Value = legacyStartTime" in CODE
    assert "planner.Cells(plannerRow, daysCol).Value = legacyDayPattern" in CODE
    assert "planner.Cells(plannerRow, timeCol).ClearContents" in CODE
    assert "planner.Cells(plannerRow, daysCol).ClearContents" in CODE
    assert "Legacy planner provider mirror readback mismatch" in CODE


def test_new_transaction_is_not_wired_and_grouped_save_remains_fail_closed():
    assert "cmdSaveProgram.Enabled = (DraftIsComplete() And Not HasMultipleCurrentGroups())" in PATIENT_PROGRAM_FORM_CODE
    save_handler = PATIENT_PROGRAM_FORM_CODE.split("Private Sub cmdSaveProgram_Click()", 1)[1].split("End Sub", 1)[0]
    assert "SavePatientProgramAtomic" in save_handler
    assert "PersistGroupedPatientProgram" not in PATIENT_PROGRAM_FORM_CODE


def test_native_grouped_transaction_rejects_preexisting_patient_interval_overlaps_before_mutation():
    assert "Dim existingSlots As Collection" in CODE
    assert "existingSlots.Add Array(patientId, treatment, weekdayText" in CODE
    assert "If existingSlots.Count > 1 Then TxValidateSlotIntervals existingSlots" in CODE
    assert "StrComp(CStr(leftItem(0)), CStr(rightItem(0)), vbTextCompare) = 0" in CODE


def test_native_grouped_transaction_accepts_explicit_clear_records_only_for_known_patient_treatment():
    assert 'Case "CLEAR"' in CODE
    assert "Malformed CLEAR record" in CODE
    assert "CLEAR PatientID mismatch" in CODE
    assert "Unsupported treatment in CLEAR record" in CODE
    assert "CLEAR SourceCell is blank" in CODE
    assert "Treatment cannot contain both SLOT and CLEAR records" in CODE
    assert "clearTreatments.Add treatment, True" in CODE
    assert "clearSourceCells.Add treatment, UCase$(Trim$(fields(3)))" in CODE


def test_native_grouped_transaction_blocks_clear_only_all_program_empty_response():
    assert "If slots.Count = 0 Then" in CODE
    assert "CLEAR-only grouped programme is blocked until all-program-empty policy is approved" in CODE
    assert "TxParseResponse patientId, response, slots, treatments, clearTreatments, clearSourceCells" in CODE


def test_native_grouped_transaction_verifies_clear_source_and_removes_only_that_treatment_partition():
    assert "If clearTreatments.Exists(CStr(treatment)) Then" in CODE
    assert "CLEAR SourceCell does not match PATIENT_PLANNER" in CODE
    assert 'supplied=[' in CODE
    assert 'expected=[' in CODE
    assert "clearSourceCells.Add treatment, UCase$(Trim$(fields(3)))" in CODE
    assert "clearTreatments.Add treatment, True" in CODE
    assert "oldRows.Add CStr(treatment), rowsForTreatment" in CODE
    assert "CLEAR target treatment has no existing weekly or legacy schedule" in CODE
    assert "If clearTreatments.Exists(CStr(treatment)) And rowsForTreatment.Count = 0 Then" in CODE
    assert "weekly.Cells(CLng(item), colIndex).ClearContents" in CODE
    assert "TxVerifyWeekly weekly, patientId, slots, treatments" in CODE
    assert "expectedDisplay = TxExpectedDisplay(CStr(treatment), slots)" in CODE
    assert "Legacy planner multi-group cells did not clear" in CODE


def test_native_grouped_transaction_accepts_clear_only_partition_only_when_other_slot_remains():
    parser = CODE.split('Case "CLEAR"', 1)[1].split("Case Else", 1)[0]
    assert "clearTreatments.Add treatment" in parser
    assert "If slots.Count = 0 Then" in CODE
    assert "TxVerifyWeekly weekly, patientId, slots, treatments" in CODE

def test_native_grouped_transaction_rejects_slot_after_clear_for_same_treatment():
    slot_parser = CODE.split('Case "SLOT"', 1)[1].split('Case "CLEAR"', 1)[0]
    assert "If clearTreatments.Exists(treatment) Then" in slot_parser
    assert "Treatment cannot contain both SLOT and CLEAR records" in slot_parser


def test_native_grouped_transaction_checks_candidate_against_unchanged_patient_partitions():
    assert "TxValidateCandidatePatientSlots weekly, planner, plannerRow, patientId, slots, treatments, lastWeeklyRow" in CODE
    candidate_validator = CODE.split(
        "Private Sub TxValidateCandidatePatientSlots", 1
    )[1].split("End Sub", 1)[0]
    assert "If Not replacingTreatments.Exists(treatment) Then" in candidate_validator
    assert "candidateSlots.Add item" in candidate_validator
    assert "TxValidateSlotIntervals candidateSlots" in candidate_validator
    assert "For Each legacyTreatment In knownTreatments" in candidate_validator
    assert "Not weeklyTreatments.Exists(treatment)" in candidate_validator
    assert "TxLegacyWeekday" in candidate_validator
    assert "TxIsDailyPattern" in candidate_validator
    assert CODE.index(
        "TxValidateCandidatePatientSlots weekly, planner, plannerRow, patientId, slots, treatments, lastWeeklyRow"
    ) < CODE.index("writesStarted = True")



def test_native_grouped_transaction_checks_legacy_only_patient_partitions():
    assert "Private Function TxLegacyWeekday" in CODE
    assert "Private Function TxIsDailyPattern" in CODE
    assert "knownTreatments = Array(" in CODE
    assert "If Not replacingTreatments.Exists(treatment) And _" in CODE
    assert "Not weeklyTreatments.Exists(treatment)" in CODE
    assert "Legacy PATIENT_PLANNER source headers are incomplete" in CODE
    assert "Legacy PATIENT_PLANNER time is invalid" in CODE
    assert "Legacy PATIENT_PLANNER required therapist is missing" in CODE
    assert "TxLegacyWeekday(CStr(dayToken))" in CODE
    assert 'For Each dayItem In Array("ΔΕ", "ΤΡ", "ΤΕ", "ΠΕ", "ΠΑ")' in CODE
    assert "candidateSlots.Add Array(" in CODE
    assert CODE.index("TxValidateCandidatePatientSlots weekly, planner, plannerRow") < CODE.index("writesStarted = True")


def test_native_legacy_day_pattern_parser_covers_single_letter_and_full_weekday_tokens():
    legacy = CODE.split("Private Function TxLegacyWeekday", 1)[1].split("End Function", 1)[0]
    for token in ('Case "Δ", "ΔΕ", "ΔΕΥ", "ΔΕΥΤΕΡΑ', 'Case "ΤΡ", "ΤΡΙ", "ΤΡΙΤΗ',
                  'Case "ΤΕ", "ΤΕΤ", "ΤΕΤΑΡΤΗ', 'Case "ΠΕ", "ΠΕΜ", "ΠΕΜΠΤΗ',
                  'Case "Π", "ΠΑ", "ΠΑΡ", "ΠΑΡΑΣΚΕΥΗ'):
        assert token in legacy
    daily = CODE.split("Private Function TxIsDailyPattern", 1)[1].split("End Function", 1)[0]
    assert 'token = "ΚΑΘ/ΝΑ" Or token = "ΚΑΘΗΜΕΡΙΝΑ" Or token = "ΚΑΘΗΜΕΡΙΝΟ"' in daily


def test_native_grouped_transaction_verifies_provider_cell_cleared_for_multi_group_mirror():
    assert "Legacy planner multi-group provider cell did not clear" in CODE
    clear_branch = CODE.split("Legacy planner multi-group cells did not clear", 1)[1].split("End If", 2)[0]
    assert "providerCol > 0" in clear_branch
    assert "planner.Cells(plannerRow, providerCol).Value" in clear_branch


def test_native_grouped_transaction_does_not_claim_rollback_after_successful_save():
    assert "Dim commitComplete As Boolean" in CODE
    assert "commitComplete = True" in CODE
    error_block = CODE.split("TransactionError:", 1)[1]
    assert "If writesStarted And Not commitComplete Then" in error_block
    assert "If Len(cleanupFailure) = 0 Then Exit Sub" in error_block
    assert "transaction was saved; Excel event-state cleanup failed. Do not retry:" in error_block

def test_native_grouped_transaction_verifies_values_and_formats_after_snapshot_restore():
    assert "Private Sub TxVerifySnapshot(ByVal ws As Worksheet, ByVal snapshot As Object)" in CODE
    verifier = CODE.split("Private Sub TxVerifySnapshot", 1)[1].split("End Sub", 1)[0]
    for marker in (
        "target.Formula",
        "target.NumberFormat",
        "target.WrapText",
        "target.HorizontalAlignment",
        "target.VerticalAlignment",
    ):
        assert marker in verifier
    error_block = CODE.split("TransactionError:", 1)[1]
    assert "TxVerifySnapshot planner, plannerSnapshot" in error_block
    assert "TxVerifySnapshot weekly, weeklySnapshot" in error_block
    assert "TxVerifySnapshot master, masterSnapshot" in error_block
    assert "rollback could not be verified; workbook state is uncertain" in error_block




def test_transaction_local_identifier_does_not_collide_with_master_renderer_first_line_function():
    assert "Dim txMasterPatientDisplayLine As String" in CODE
    assert "txMasterPatientDisplayLine = TxNormalizeCellText" in CODE
    assert "parts = Split(txMasterPatientDisplayLine, vbLf)" in CODE
    assert "firstline" not in CODE.lower()


def test_excel_numeric_time_serials_are_validated_and_coerced_as_clock_times():
    validator = CODE.split("Private Function TxIsValidTimeValue", 1)[1].split("End Function", 1)[0]
    assert "IsNumeric(rawValue)" in validator
    assert "CDbl(rawValue) >= 0# And CDbl(rawValue) < 1#" in validator
    assert "ElseIf IsDate(rawValue) Then" in validator

    coercer = CODE.split("Private Function TxCoerceTimeValue", 1)[1].split("End Function", 1)[0]
    assert "CDate(CDbl(rawValue))" in coercer
    assert 'Err.Raise vbObjectError + 3028' in coercer
    assert 'Err.Raise vbObjectError + 3029' in coercer

    assert "If Not TxIsValidTimeValue(weekly.Cells(rowIndex, 4).Value) Then" in CODE
    assert 'Format$(TxCoerceTimeValue(weekly.Cells(rowIndex, 4).Value), "hh:mm")' in CODE
    assert "If Not TxIsValidTimeValue(rawTime) Then" in CODE
    assert "TxCoerceTimeValue(rawTime)" in CODE
    assert "If Not IsDate(weekly.Cells(rowIndex, 4).Value) Then" not in CODE
    assert "If Not IsDate(rawTime) Then" not in CODE
    assert re.search(r"(?<![A-Za-z0-9_])TimeValue\s*\(\s*rawTime\s*\)", CODE) is None
    assert re.search(
        r"(?<![A-Za-z0-9_])TimeValue\s*\(\s*weekly\.Cells\(rowIndex, 4\)\.Value\s*\)",
        CODE,
    ) is None
    assert "If Not IsDate(planner.Cells(plannerRow, timeCol).Value)" not in CODE
    assert "If Not TxIsValidTimeValue(planner.Cells(plannerRow, timeCol).Value) Or _" in CODE
    assert 'Format$(TxCoerceTimeValue(planner.Cells(plannerRow, timeCol).Value), "hh:mm")' in CODE


def test_master_lookup_skips_empty_clinic_separator_before_split():
    start = CODE.index("Private Function TxFindMasterRow")
    end = CODE.index("End Function", start)
    block = CODE[start:end]

    guard = "If Len(Trim$(txMasterPatientDisplayLine)) > 0 Then"
    split = "parts = Split(txMasterPatientDisplayLine, vbLf)"

    assert guard in block
    assert block.index(guard) < block.index(split)

    assert "And StrComp(Trim$(parts(0))" not in block
    assert (
        "If StrComp(Trim$(parts(0)), patientName, vbTextCompare) = 0 Then"
        in block
    )

    assert "Duplicate patient row in MASTER" in block
    assert "Patient row missing from MASTER" in block
