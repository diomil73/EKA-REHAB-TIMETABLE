"""Fictional request gate: no service deployment, Excel, PHI or macros."""
from __future__ import annotations

import pytest

from rehab_core.application_access_policy import AccessRole, ReadResource, WriteScope
from rehab_core.pin_credential_primitives import enroll_pin
from rehab_core.pin_session_prototype import PinSessionPrototype, SessionDenied
from rehab_core.session_request_gate_prototype import (
    Request, RequestKind, SessionRequestGate, check_request,
)


def harness():
    now = [100.0]
    sessions = PinSessionPrototype({
        AccessRole.PHYSIOTHERAPIST: enroll_pin(AccessRole.PHYSIOTHERAPIST, "1234"),
        AccessRole.PSYCHOLOGIST: enroll_pin(AccessRole.PSYCHOLOGIST, "5678"),
        AccessRole.SUPERUSER: enroll_pin(AccessRole.SUPERUSER, "fictional superuser"),
        AccessRole.ADMINISTRATOR_OBSERVER: enroll_pin(
            AccessRole.ADMINISTRATOR_OBSERVER, "fictional admin"
        ),
    }, clock=lambda: now[0])
    return sessions, SessionRequestGate(sessions), now


def read(resource):
    return Request(RequestKind.READ, resource)


def write(scope):
    return Request(RequestKind.WRITE, scope)


def printing(resource):
    return Request(RequestKind.PRINT, resource)


def test_anonymous_or_ui_role_cannot_authorize_any_request():
    sessions, gate, _ = harness()
    for fake in ("", "physiotherapist", "superuser", "arbitrary-token", None):
        assert not gate.permits(fake, read(ReadResource.MASTER))
        assert not gate.permits(fake, write(WriteScope.PHYSIOTHERAPY))
        assert not gate.permits(fake, printing(ReadResource.MASTER))


def test_observer_master_print_only_and_admin_progress_read_only():
    sessions, gate, _ = harness()
    obs = sessions.login(AccessRole.OBSERVER, "")
    assert gate.permits(obs, read(ReadResource.MASTER))
    assert gate.permits(obs, printing(ReadResource.MASTER))
    assert not gate.permits(obs, read(ReadResource.PATIENT_PROGRESS))
    assert not gate.permits(obs, printing(ReadResource.PATIENT_PROGRESS))
    assert not gate.permits(obs, write(WriteScope.SPECIAL_PE))
    admin = sessions.login(AccessRole.OBSERVER, "fictional admin")
    assert not gate.permits(obs, read(ReadResource.MASTER))
    assert gate.permits(admin, read(ReadResource.PATIENT_PROGRESS))
    assert not gate.permits(admin, printing(ReadResource.PATIENT_PROGRESS))
    assert not gate.permits(admin, write(WriteScope.PSYCHOLOGY))


def test_specialty_enforces_independent_read_write_print_scopes():
    sessions, gate, _ = harness()
    token = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert gate.permits(token, write(WriteScope.ROBOTICS))
    assert gate.permits(token, read(ReadResource.DAILY_THERAPIST))
    assert gate.permits(token, printing(ReadResource.MASTER))
    assert not gate.permits(token, write(WriteScope.PSYCHOLOGY))
    assert not gate.permits(token, read(ReadResource.PATIENT_STATISTICS))
    assert not gate.permits(token, printing(ReadResource.DAILY_THERAPIST))


def test_superuser_can_use_defined_scopes_not_arbitrary_user_supplied_names():
    sessions, gate, _ = harness()
    token = sessions.login(AccessRole.SUPERUSER, "fictional superuser")
    for resource in ReadResource:
        assert gate.permits(token, read(resource))
    for scope in WriteScope:
        assert gate.permits(token, write(scope))
    assert gate.permits(token, printing(ReadResource.MASTER))
    assert not gate.permits(token, printing(ReadResource.THERAPIST_STATISTICS))
    for forged in (
        "read", "write", "print", AccessRole.SUPERUSER,
        {"kind": "read", "resource": "master"},
    ):
        assert not gate.permits(token, forged)
    assert not gate.permits(token, object())


def test_mixed_or_unknown_request_categories_are_rejected_fail_closed():
    with pytest.raises(ValueError):
        Request(RequestKind.READ, WriteScope.PHYSIOTHERAPY)
    with pytest.raises(ValueError):
        Request(RequestKind.WRITE, ReadResource.MASTER)
    with pytest.raises(ValueError):
        Request("write", WriteScope.PHYSIOTHERAPY)
    with pytest.raises(ValueError):
        Request(RequestKind.READ, "master")
    with pytest.raises(ValueError):
        Request(RequestKind.WRITE, "physiotherapy")


def test_expiry_failed_staff_switch_and_lock_prevent_replay():
    sessions, gate, now = harness()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert check_request(sessions, old, write(WriteScope.POOL))
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PSYCHOLOGIST, "wrong")
    assert not gate.permits(old, write(WriteScope.POOL))
    next_token = sessions.login(AccessRole.PSYCHOLOGIST, "5678")
    assert gate.permits(next_token, write(WriteScope.PSYCHOLOGY))
    now[0] += 300
    assert not gate.permits(next_token, write(WriteScope.PSYCHOLOGY))
    recent = sessions.login(AccessRole.OBSERVER, "")
    sessions.workstation_locked()
    assert not gate.permits(recent, printing(ReadResource.MASTER))


def test_pin_rotation_revokes_previous_request_capabilities():
    sessions, gate, _ = harness()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert gate.permits(old, write(WriteScope.PHYSIOTHERAPY))
    assert sessions.rotate_specialty(
        AccessRole.PHYSIOTHERAPIST, old_pin="fictional superuser",
        new_pin="4321", confirmation="4321",
    )
    assert not gate.permits(old, write(WriteScope.PHYSIOTHERAPY))
    new = sessions.login(AccessRole.PHYSIOTHERAPIST, "4321")
    assert gate.permits(new, write(WriteScope.PHYSIOTHERAPY))
    assert not gate.permits(new, write(WriteScope.SPEECH_THERAPY))


def test_invalid_coordinator_is_rejected():
    with pytest.raises(TypeError):
        SessionRequestGate(None)
    with pytest.raises(TypeError):
        SessionRequestGate(object())
