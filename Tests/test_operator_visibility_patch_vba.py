import inspect

from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from rehab_excel.operator_visibility_patch_vba import (
    _normalize_vba,
    install_operator_visibility_patch,
    patch_daily_input_patient_status_visibility,
    patch_daily_input_rich_text_strike_contract,
    patch_daily_input_workload_visibility,
    patch_global_replacement_summary,
)
from tools import build_registration_menu_preview



def test_workload_visibility_patch_is_idempotent_for_current_canonical_source():
    first = patch_daily_input_workload_visibility(DAILY_INPUT_MODULE_CODE)
    second = patch_daily_input_workload_visibility(first)
    assert first == second
    assert "RenderTherapistWorkloadStrip" not in second
    assert "ApplyMasterView" in second


def test_workload_visibility_patch_rejects_missing_refresh_procedure():
    import pytest
    with pytest.raises(RuntimeError, match="workload refresh marker"):
        patch_daily_input_workload_visibility("Option Explicit\\n")


def test_daily_input_refresh_stops_auto_rendering_workload_badges():
    patched = patch_daily_input_workload_visibility(DAILY_INPUT_MODULE_CODE)
    refresh_start = patched.index("Private Function RefreshOperationalViews() As Boolean")
    refresh_end = patched.index("Private Sub ValidatePatchTarget", refresh_start)
    refresh = patched[refresh_start:refresh_end]
    assert "ApplyMasterView" in refresh
    assert "RenderTherapistWorkloadStrip" not in refresh
    assert "therapist card" in refresh


def test_master_rich_text_strike_contract_is_character_safe_for_apply_and_readback():
    patched = patch_daily_input_rich_text_strike_contract(DAILY_INPUT_MODULE_CODE)
    assert 'If PayloadValue(parts(5)) = "1" Then ApplyCharacterStrike cell, True' in patched
    assert "If Not VerifyCharacterStrike(cell, True) Then" in patched
    assert 'If PayloadValue(parts(11)) <> "master_daily_non_active_overlay" Then Exit Function' in patched
    assert "strikeValue = cell.Font.Strikethrough" in patched
    assert "If Not IsNull(strikeValue) Then Exit Function" in patched
    assert 'Case "master_daily_non_active_overlay"' in patched
    assert "ApplyCharacterStrike cell, True" in patched
    assert "If IsNull(strikeValue) Then" in patched
    assert "VerifySourceTagPresentation = (CLng(cell.Font.Color) = CLng(RGB(255, 0, 0)))" in patched
    assert 'Case "master_daily_patient_status_overlay"' in patched
    assert "ApplyCharacterStrike cell, False" in patched
    assert "VerifyCharacterStrike(cell, False)" in patched
    assert "Private Sub ApplyCharacterStrike(ByVal cell As Range, ByVal enabled As Boolean)" in patched
    assert "cell.Characters(1, textLength).Font.Strikethrough = enabled" in patched
    assert "For charIndex = 1 To textLength" in patched
    assert "cell.Characters(charIndex, 1).Font.Strikethrough" in patched


def test_master_patient_status_reason_is_red_but_never_struck_through():
    rich = patch_daily_input_rich_text_strike_contract(DAILY_INPUT_MODULE_CODE)
    patched = patch_daily_input_patient_status_visibility(rich)
    assert "ApplyCharacterStrike cell, False" in patched
    assert "VerifyCharacterStrike(cell, False)" in patched
    assert "ApplyMasterView\n    NormalizeMasterPatientStatusPresentation master" in patched
    assert "Private Sub NormalizeMasterPatientStatusPresentation(ByVal master As Worksheet)" in patched
    assert 'roomText = LCase$(Trim$(CStr(master.Cells(row, 2).Value)))' in patched
    assert 'patientText = LCase$(Trim$(CStr(master.Cells(row, 3).Value)))' in patched
    assert 'roomText = LCase$("Θάλαμος") And patientText = LCase$("Ασθενής")' in patched
    assert 'If headerText = LCase$("Κατάσταση") Then' in patched
    assert "If headerRow = 0 Then Exit Sub" in patched
    assert "If statusCol = 0 Then Exit Sub" in patched
    assert "MASTER status column not found" not in patched
    assert "ApplyCharacterStrike master.Cells(row, statusCol), False" in patched


def test_vba_normalization_handles_excel_com_crlf_without_changing_semantics():
    sample = 'Case "master_daily_patient_status_overlay"\r\n    cell.Font.Color = RGB(255, 0, 0)\r\n    ApplyCharacterStrike cell, False\r\n'
    normalized = _normalize_vba(sample)
    assert "\r" not in normalized
    assert normalized == 'Case "master_daily_patient_status_overlay"\n    cell.Font.Color = RGB(255, 0, 0)\n    ApplyCharacterStrike cell, False\n'


def test_global_replacement_success_shows_new_assignment_details():
    patched = patch_global_replacement_summary(GLOBAL_REPLACEMENT_MODULE_CODE)
    assert "previousLastFactRow = LastReplacementFactRow()" in patched
    assert "BuildReplacementSummarySince(previousLastFactRow)" in patched
    assert "PatientDisplayName(patientId)" in patched
    assert 'replacementTherapist = Trim$(CStr(ws.Cells(row, 5).Value))' in patched
    assert 'replacementTime = Trim$(CStr(ws.Cells(row, 7).Text))' in patched
    assert '"Οι αναπληρώσεις εφαρμόστηκαν:"' in patched
    assert '" -> " & replacementTherapist & " -> " & replacementTime' in patched


def test_global_replacement_summary_only_reads_rows_appended_by_current_action():
    patched = patch_global_replacement_summary(GLOBAL_REPLACEMENT_MODULE_CODE)
    assert "For row = previousLastRow + 1 To lastRow" in patched
    assert 'statusText = UCase$(Trim$(CStr(ws.Cells(row, 10).Value)))' in patched
    assert 'If statusText = "ACTIVE" Then' in patched


def test_global_automatic_prompt_no_longer_claims_manual_routing():
    patched = patch_global_replacement_summary(GLOBAL_REPLACEMENT_MODULE_CODE)
    assert "Επιλέξτε Όχι για επιστροφή χωρίς εφαρμογή της πρότασης." in patched
    assert "Επιλέξτε Όχι αν θέλετε να κάνετε χειροκίνητες επιλογές" not in patched


def test_canonical_registration_build_installs_operator_visibility_patch():
    source = inspect.getsource(build_registration_menu_preview)
    assert "install_operator_visibility_patch" in source
    assert 'stage = "patching operator visibility"' in source
    assert source.index("install_therapist_workload_strip(vbproject, workbook)") < source.index(
        "install_operator_visibility_patch(vbproject)"
    )


def test_patch_installer_verifies_visibility_and_operator_contracts_semantically():
    source = inspect.getsource(install_operator_visibility_patch)
    assert "patch_daily_input_rich_text_strike_contract" in source
    assert "_normalize_vba(_code(daily))" in source
    assert "_normalize_vba(_code(global_replacement))" in source
    assert "DAILY_INPUT still auto-renders workload badges" in source
    assert "DAILY_INPUT was not routed through the replacement operator" in source
    assert "MASTER patient status still permits character-level strike-through" in source
    assert "MASTER treatment strike read-back is not character-safe" in source
    assert "MASTER status normalization was not installed after ApplyMasterView" in source
    assert "MASTER status normalization is not character-safe" in source
    assert "Replacement summary patch was not installed" in source
    assert "Replacement summary procedure was not installed" in source
    assert '"PatientDisplayName(patientId)"' in source
    assert '"replacementTherapist"' in source
    assert '"replacementTime"' in source
    assert "install_replacement_operator(vbproject)" in source
    assert "→" not in source
