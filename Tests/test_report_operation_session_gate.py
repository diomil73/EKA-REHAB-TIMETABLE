"""Fictional report operation request eligibility; no VBA/Excel."""
from __future__ import annotations

import pytest

from rehab_core.application_access_policy import AccessRole
from rehab_core.pin_credential_primitives import enroll_pin
from rehab_core.pin_session_prototype import PinSessionPrototype, SessionDenied
from rehab_core.report_operation_session_gate import ReportOperationSessionGate
from rehab_core.report_effect_operation_contract import REPORT_OPERATIONS
from rehab_core.session_request_gate_prototype import SessionRequestGate


def harness():
    now = [100.0]
    sessions = PinSessionPrototype({
        AccessRole.SUPERUSER: enroll_pin(AccessRole.SUPERUSER, "synthetic-superuser"),
        AccessRole.PHYSIOTHERAPIST: enroll_pin(AccessRole.PHYSIOTHERAPIST, "1234"),
        AccessRole.ADMINISTRATOR_OBSERVER: enroll_pin(
            AccessRole.ADMINISTRATOR_OBSERVER, "synthetic-admin"
        ),
    }, clock=lambda: now[0])
    return sessions, ReportOperationSessionGate(SessionRequestGate(sessions)), now


def test_superuser_eligible_for_every_known_report_operation_but_cannot_execute():
    sessions, gate, _ = harness()
    token = sessions.login(AccessRole.SUPERUSER, "synthetic-superuser")
    assert REPORT_OPERATIONS
    for name in REPORT_OPERATIONS:
        result = gate.inspect(token, name)
        assert result.eligible_to_request is True
        assert result.executable is False
        assert result.reason == "EXECUTION_DISABLED"


def test_observers_and_specialty_cannot_request_private_statistics():
    sessions, gate, _ = harness()
    for role, pin in (
        (AccessRole.OBSERVER, ""),
        (AccessRole.PHYSIOTHERAPIST, "1234"),
    ):
        token = sessions.login(role, pin)
        for name in REPORT_OPERATIONS:
            result = gate.inspect(token, name)
            assert result.eligible_to_request is False
            assert result.executable is False
            assert result.reason == "READ_ENTITLEMENT_DENIED"


def test_admin_observer_progress_read_does_not_grant_statistics():
    sessions, gate, _ = harness()
    token = sessions.login(AccessRole.OBSERVER, "synthetic-admin")
    for macro in (
        "OpenPatientHistoryReport",
        "ShowSelectedPatientChart",
        "ExportManagementOnlyWorkbook",
    ):
        assert gate.inspect(token, macro).reason == "READ_ENTITLEMENT_DENIED"


def test_no_session_or_crafted_macro_never_eligible():
    sessions, gate, _ = harness()
    token = sessions.login(AccessRole.SUPERUSER, "synthetic-superuser")
    for bad in ("", "superuser", None):
        result = gate.inspect(bad, "ExportManagementOnlyWorkbook")
        assert not result.eligible_to_request and not result.executable
    for macro in ("", "OtherMacro", "GoToMaster", 
                  "'Other.xlsm'!ExportManagementOnlyWorkbook", None):
        result = gate.inspect(token, macro)
        assert not result.eligible_to_request and not result.executable


def test_failed_role_switch_revokes_report_eligibility():
    sessions, gate, _ = harness()
    old = sessions.login(AccessRole.SUPERUSER, "synthetic-superuser")
    assert gate.inspect(old, "OpenManagementSummary").eligible_to_request
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PHYSIOTHERAPIST, "wrong")
    assert not gate.inspect(old, "OpenManagementSummary").eligible_to_request


def test_expiry_and_workstation_lock_revoke_report_eligibility():
    sessions, gate, now = harness()
    token = sessions.login(AccessRole.SUPERUSER, "synthetic-superuser")
    now[0] += 300
    assert not gate.inspect(token, "OpenTherapistHistoryReport").eligible_to_request
    again = sessions.login(AccessRole.SUPERUSER, "synthetic-superuser")
    sessions.workstation_locked()
    assert not gate.inspect(again, "OpenTherapistHistoryReport").eligible_to_request


def test_invalid_gate_constructor_denies_untrusted_input():
    with pytest.raises(TypeError):
        ReportOperationSessionGate(None)
    with pytest.raises(TypeError):
        ReportOperationSessionGate(object())
