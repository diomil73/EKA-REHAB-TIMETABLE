import inspect

from rehab_excel import replacement_operator_vba
from rehab_excel.operator_visibility_patch_vba import install_operator_visibility_patch
from tools import prepare_replacement_operator_decision, validate_replacement_operator_choice


def test_operator_restores_three_way_global_entry():
    code = replacement_operator_vba.MODULE_CODE
    assert "vbYesNoCancel" in code
    assert "καλύτερη αυτόματη συνολική λύση για όλους" in code
    assert "χειροκίνητη τακτοποίηση ασθενή-ασθενή" in code
    assert "ResolveDailyReplacementsInPlace()" in code
    assert "RunManualReplacementWorkflow()" in code


def test_manual_form_exposes_three_patient_outcomes_and_navigation():
    code = replacement_operator_vba.FORM_CODE
    assert 'cmdConfirm.Caption = "Αναπλήρωση"' in code
    assert 'cmdPostpone.Caption = "Αναβολή για σήμερα"' in code
    assert 'cmdNext.Caption = "Επόμενος"' in code
    assert 'cmdPrevious.Caption = "Προηγούμενος"' in code
    assert 'cmdAuto.Caption = "Αυτόματη τακτοποίηση υπολοίπων"' in code
    assert "PostponeReplacementOperatorTarget" in code
    assert "DeferReplacementOperatorTarget" in code
    assert "UndoPreviousReplacementOperatorDecision" in code


def test_manual_form_shows_therapist_absence_reason():
    assert '"absence_reason"' in replacement_operator_vba.FORM_CODE
    source = inspect.getsource(prepare_replacement_operator_decision.prepare_decision)
    assert '"absence_reason": _absence_reason' in source


def test_manual_choice_is_revalidated_and_auto_remainder_reuses_global_solver():
    code = replacement_operator_vba.MODULE_CODE
    assert 'ResolveProjectTool("validate_replacement_operator_choice.py")' in code
    assert "AutoResolveReplacementRemainder" in code
    assert "ResolveDailyReplacementsInPlace()" in code
    assert "mManualActions.Add" in code


def test_deferred_targets_are_not_marked_complete():
    source = inspect.getsource(prepare_replacement_operator_decision.prepare_decision)
    assert "skip_target_session_ids" in source
    assert "all_targets" in source
    assert "targets = tuple(target for target in all_targets if target.session_id not in skipped)" in source
    assert "if not targets:" in source
    assert "targets = all_targets" in source


def test_operator_refresh_stays_in_session_and_does_not_render_master_workload_ui():
    code = replacement_operator_vba.MODULE_CODE
    refresh_start = code.index("Private Function ApplyOperatorProjectionRefresh")
    refresh_end = code.index("Private Sub RollbackOperatorReplacement", refresh_start)
    refresh = code[refresh_start:refresh_end]
    assert "ApplyValidatedDailyInputPayload" in refresh
    assert "ApplyMasterView" in refresh
    assert "KeepApplicationShell" in refresh
    assert "RenderTherapistWorkloadStrip" not in refresh
    assert "ThisWorkbook.Close" not in code
    assert "Application.OnTime" not in code


def test_operator_installer_routes_daily_input_through_operator():
    from types import SimpleNamespace
    from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE

    class CodeModule:
        def __init__(self, source):
            self.source = source
            self.writes = 0

        @property
        def CountOfLines(self):
            return len(self.source.splitlines())

        def Lines(self, start, count):
            return self.source

        def DeleteLines(self, start, count):
            self.source = ""

        def AddFromString(self, source):
            self.source = source
            self.writes += 1

    for raw, old, new in (
        (DAILY_INPUT_MODULE_CODE,
         "If Not ResolveDailyReplacementsInPlace() Then GoTo IncompleteApply",
         "If Not ResolveReplacementWorkflow() Then GoTo IncompleteApply"),
        ("    If ResolveDailyReplacementsInPlace() Then\n        GoToMaster\n    End If\n",
         "If ResolveDailyReplacementsInPlace() Then",
         "If ResolveReplacementWorkflow() Then"),
    ):
        module = CodeModule(raw)
        project = SimpleNamespace(VBComponents=lambda name: SimpleNamespace(CodeModule=module))
        replacement_operator_vba._patch_daily_input_route(project)
        assert module.source == raw.replace(old, new, 1)
        assert module.writes == 1
        replacement_operator_vba._patch_daily_input_route(project)
        assert module.writes == 1

    patch_source = inspect.getsource(install_operator_visibility_patch)
    assert "install_replacement_operator(vbproject)" in patch_source


def test_operator_installer_uses_valid_python_control_assignments():
    source = inspect.getsource(replacement_operator_vba.install_replacement_operator)
    assert "control.Left = left\n" in source
    assert "control.Top = top\n" in source
    assert "control.Width = width\n" in source
    assert "control.Height = height\n" in source
    assert "control.Left = left: control.Top" not in source


def test_operator_support_tools_are_read_only():
    prep = inspect.getsource(prepare_replacement_operator_decision)
    validate = inspect.getsource(validate_replacement_operator_choice)
    for source in (prep, validate):
        assert "Workbooks.Open" not in source
        assert "shutil.copy" not in source
        assert "save(" not in source
        assert "file_sha256(source)" in source


def _vba_function_block(code: str, signature: str) -> str:
    start = code.index(signature)
    end = code.index("End Function", start)
    return code[start:end]


def test_manual_replacement_persistent_write_paths_share_closed_transaction_gate():
    code = replacement_operator_vba.MODULE_CODE
    guard = "If Not DailyInputJournalApplyEnabled() Then"

    cases = [
        (
            "Public Function ConfirmReplacementOperatorChoice",
            "ResolveProjectTool(",
        ),
        (
            "Public Function PostponeReplacementOperatorTarget",
            "RevalidateCurrentTarget(",
        ),
        (
            "Public Function UndoPreviousReplacementOperatorDecision",
            "Set ws = ThisWorkbook.Worksheets(",
        ),
    ]
    for signature, first_side_effect_or_external_call in cases:
        block = _vba_function_block(code, signature)
        assert guard in block
        assert block.index(guard) < block.index(first_side_effect_or_external_call)

    persist = _vba_function_block(
        code, "Private Function PersistValidatedOperatorReplacement"
    )
    assert guard in persist
    assert persist.index(guard) < persist.index("ws.Unprotect")
    assert persist.index(guard) < persist.index("ws.Cells(")
    assert persist.index(guard) < persist.index("ThisWorkbook.Save")

    refresh = _vba_function_block(
        code, "Private Function ApplyOperatorProjectionRefresh"
    )
    assert guard in refresh
    assert refresh.index(guard) < refresh.index("ResolveProjectTool(")
    assert refresh.index(guard) < refresh.index("RunHidden(")
    assert refresh.index(guard) < refresh.index("ApplyValidatedDailyInputPayload")
    assert refresh.index(guard) < refresh.index("ThisWorkbook.Save")


def test_manual_replacement_decision_ui_remains_read_only_while_transaction_gate_is_closed():
    code = replacement_operator_vba.MODULE_CODE
    entry = _vba_function_block(code, "Public Function ResolveReplacementWorkflow")
    assert "RunManualReplacementWorkflow()" in entry
    assert "PersistValidatedOperatorReplacement" not in entry

    from rehab_excel.daily_input_journal_vba import JOURNAL_MODULE_CODE

    gate = _vba_function_block(
        JOURNAL_MODULE_CODE, "Public Function DailyInputJournalApplyEnabled()"
    )
    assert "DailyInputJournalApplyEnabled = False" in gate
