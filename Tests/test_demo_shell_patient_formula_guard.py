"""Focused contract for the clean-shell PATIENTS template-formula guard."""
from __future__ import annotations

from inspect import getsource

from rehab_excel.trial_demo_native_seed import assert_clean_native_demo_shell
from tools.audit_pilot_source_readiness import _is_real_patient_registry_row


def test_demo_preflight_uses_shared_fail_closed_registry_classifier():
    code = getsource(assert_clean_native_demo_shell)
    assert "if _is_real_patient_registry_row(values):" in code
    assert "min_col=1, max_col=5, values_only=True" in code
    assert 'raise TrialDemoNativeSeedError("Demo shell PATIENTS not empty")' in code
    patients_block = code.split('patients = wb["PATIENTS"]', 1)[1].split('planner = wb["PATIENT_PLANNER"]', 1)[0]
    assert "if _nonempty(values):" not in patients_block


def test_template_id_formulas_are_allowed_only_when_other_fields_empty():
    for i in range(2, 551):
        assert not _is_real_patient_registry_row((f'=IF(C{i}="", "", ROW())', None, None, None, None))
    assert not _is_real_patient_registry_row((None, None, None, None, None))


def test_patient_registry_any_actual_or_partial_data_is_rejected():
    assert _is_real_patient_registry_row(("P-101", None, None, None, None))
    assert _is_real_patient_registry_row(('=IF(C2="", "", ROW())', "A1", None, None, None))
    assert _is_real_patient_registry_row(('=IF(C2="", "", ROW())', None, "TEST_PATIENT", None, None))
    assert _is_real_patient_registry_row(('=IF(C2="", "", ROW())', None, None, "ΝΑΙ", None))
    assert _is_real_patient_registry_row((None, None, None, None, "ACTIVE"))
