"""Fictional isolated PIN session transitions, no Excel or Windows service."""
from __future__ import annotations

import pytest

from rehab_core.application_access_policy import AccessRole, ReadResource, WriteScope
from rehab_core.pin_credential_primitives import enroll_pin
from rehab_core.pin_session_prototype import PinSessionPrototype, SessionDenied


def fixture():
    ticks = [100.0]
    credentials = {
        AccessRole.PHYSIOTHERAPIST: enroll_pin(AccessRole.PHYSIOTHERAPIST, "1234"),
        AccessRole.PSYCHOLOGIST: enroll_pin(AccessRole.PSYCHOLOGIST, "5678"),
        AccessRole.ADMINISTRATOR_OBSERVER: enroll_pin(
            AccessRole.ADMINISTRATOR_OBSERVER, "admin-fictional"
        ),
        AccessRole.SUPERUSER: enroll_pin(
            AccessRole.SUPERUSER, "superuser-fictional"
        ),
    }
    return PinSessionPrototype(credentials, clock=lambda: ticks[0]), ticks


def test_observer_empty_pin_grants_master_read_only():
    sessions, _ = fixture()
    token = sessions.login(AccessRole.OBSERVER, "")
    assert sessions.role_for(token) is AccessRole.OBSERVER
    assert sessions.can_read(token, ReadResource.MASTER)
    assert not sessions.can_read(token, ReadResource.PATIENT_PROGRESS)
    assert not sessions.can_write(token, WriteScope.PHYSIOTHERAPY)


def test_administrator_observer_must_use_observer_field_and_stays_read_only():
    sessions, _ = fixture()
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.ADMINISTRATOR_OBSERVER, "admin-fictional")
    token = sessions.login(AccessRole.OBSERVER, "admin-fictional")
    assert sessions.role_for(token) is AccessRole.ADMINISTRATOR_OBSERVER
    assert sessions.can_read(token, ReadResource.PATIENT_PROGRESS)
    assert not sessions.can_write(token, WriteScope.PHYSIOTHERAPY)


def test_role_switch_revokes_previous_session_and_never_uses_ui_role():
    sessions, _ = fixture()
    a = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert sessions.can_write(a, WriteScope.ROBOTICS)
    assert not sessions.can_write(a, WriteScope.PSYCHOLOGY)
    b = sessions.login(AccessRole.OBSERVER, "")
    assert sessions.role_for(a) is None
    assert not sessions.can_write(a, WriteScope.ROBOTICS)
    assert sessions.role_for(b) is AccessRole.OBSERVER
    assert sessions.role_for("physiotherapist") is None


def test_session_expiration_and_workstation_lock_fail_closed():
    sessions, ticks = fixture()
    token = sessions.login(AccessRole.PSYCHOLOGIST, "5678")
    ticks[0] += 300
    assert sessions.role_for(token) is None
    next_token = sessions.login(AccessRole.OBSERVER, "")
    sessions.workstation_locked()
    assert sessions.role_for(next_token) is None


def test_bad_pin_throttles_and_cannot_use_superuser_as_specialty_login():
    sessions, ticks = fixture()
    for _ in range(3):
        with pytest.raises(SessionDenied):
            sessions.login(AccessRole.PHYSIOTHERAPIST, "superuser-fictional")
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    ticks[0] += 60
    token = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert sessions.can_write(token, WriteScope.POOL)


def test_superuser_recovery_rotates_specialty_and_revokes_old_capabilities():
    sessions, _ = fixture()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert sessions.rotate_specialty(
        AccessRole.PHYSIOTHERAPIST, old_pin="superuser-fictional",
        new_pin="4321", confirmation="4321",
    ) is True
    assert sessions.role_for(old) is None
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    newer = sessions.login(AccessRole.PHYSIOTHERAPIST, "4321")
    assert sessions.can_write(newer, WriteScope.RECLINING)
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PHYSIOTHERAPIST, "superuser-fictional")


def test_failed_rotation_does_not_invalidate_active_capability():
    sessions, _ = fixture()
    current = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    with pytest.raises(SessionDenied):
        sessions.rotate_specialty(
            AccessRole.PHYSIOTHERAPIST, old_pin="wrong",
            new_pin="4321", confirmation="4321",
        )
    assert sessions.role_for(current) is AccessRole.PHYSIOTHERAPIST
    assert sessions.can_write(current, WriteScope.PHYSIOTHERAPY)


def test_no_credentials_or_missing_privileged_role_fail_closed():
    sessions = PinSessionPrototype({})
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.OBSERVER, "admin-fictional")
    assert sessions.role_for("anything") is None


def test_failed_staff_switch_revokes_previously_authenticated_writer():
    sessions, _ = fixture()
    prior = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    assert sessions.can_write(prior, WriteScope.ROBOTICS)
    with pytest.raises(SessionDenied, match="authentication_denied"):
        sessions.login(AccessRole.PSYCHOLOGIST, "invalid")
    assert sessions.role_for(prior) is None
    assert not sessions.can_write(prior, WriteScope.ROBOTICS)
    new = sessions.login(AccessRole.PSYCHOLOGIST, "5678")
    assert sessions.role_for(new) is AccessRole.PSYCHOLOGIST
    assert not sessions.can_write(new, WriteScope.ROBOTICS)


def test_failed_admin_observer_switch_revokes_old_writer():
    sessions, _ = fixture()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.OBSERVER, "wrong-administrator-pin")
    assert sessions.role_for(old) is None
    assert not sessions.can_write(old, WriteScope.PHYSIOTHERAPY)


def test_invalid_role_selection_revokes_old_writer():
    sessions, _ = fixture()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    with pytest.raises(SessionDenied):
        sessions.login("physiotherapist", "1234")
    assert sessions.role_for(old) is None
    assert not sessions.can_write(old, WriteScope.PHYSIOTHERAPY)


def test_throttled_switch_never_retains_an_existing_role():
    sessions, ticks = fixture()
    old = sessions.login(AccessRole.PHYSIOTHERAPIST, "1234")
    for _ in range(3):
        with pytest.raises(SessionDenied):
            sessions.login(AccessRole.PSYCHOLOGIST, "wrong")
    assert sessions.role_for(old) is None
    fallback = sessions.login(AccessRole.OBSERVER, "")
    with pytest.raises(SessionDenied):
        sessions.login(AccessRole.PSYCHOLOGIST, "5678")
    assert sessions.role_for(fallback) is None
    ticks[0] += 60
    next_token = sessions.login(AccessRole.PSYCHOLOGIST, "5678")
    assert sessions.can_write(next_token, WriteScope.PSYCHOLOGY)
