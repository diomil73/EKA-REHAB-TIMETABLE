"""Fictional PINs only. No Excel, Windows service, secrets or accounts."""
from __future__ import annotations

import pytest

from rehab_core.application_access_policy import AccessRole
from rehab_core.pin_credential_primitives import (
    PBKDF2_ITERATIONS, SALT_BYTES, DIGEST_BYTES,
    SPECIALTY_ROLES, PinCredential, PinCredentialError,
    enroll_pin, rotate_specialty_pin,
)


def test_specialty_enrollment_uses_independent_salts_and_slow_hash():
    a = enroll_pin(AccessRole.PHYSIOTHERAPIST, "1234")
    b = enroll_pin(AccessRole.PHYSIOTHERAPIST, "1234")
    assert a.salt != b.salt
    assert a.verifier != b.verifier
    assert len(a.salt) == SALT_BYTES
    assert len(a.verifier) == DIGEST_BYTES
    assert a.iterations >= PBKDF2_ITERATIONS >= 600_000
    assert a.verify("1234")
    assert not a.verify("0000")
    assert "1234" not in repr(a)


@pytest.mark.parametrize("role", list(SPECIALTY_ROLES))
def test_specialty_requires_exact_ascii_four_digits(role):
    for pin in ("", "123", "12345", "１２３４", "123x", "12 4"):
        with pytest.raises(PinCredentialError, match="invalid_pin_format_or_role"):
            enroll_pin(role, pin)
    assert enroll_pin(role, "0123").verify("0123")


def test_observer_has_no_enrollable_pin_and_privileged_formats_are_distinct():
    for role in (AccessRole.OBSERVER,):
        with pytest.raises(PinCredentialError):
            enroll_pin(role, "1234")
    assert enroll_pin(AccessRole.SUPERUSER, "a long secret passphrase").verify(
        "a long secret passphrase"
    )
    assert enroll_pin(AccessRole.ADMINISTRATOR_OBSERVER, "67890").verify("67890")


def test_specialty_rotation_with_own_old_pin_changes_only_credential():
    before = enroll_pin(AccessRole.PSYCHOLOGIST, "1234")
    after, recovered = rotate_specialty_pin(
        before, old_pin="1234", new_pin="4321", confirmation="4321",
    )
    assert recovered is False
    assert before.verify("1234")
    assert not after.verify("1234")
    assert after.verify("4321")
    assert after.role is before.role


def test_superuser_pin_is_allowed_for_recovery_only_not_specialty_login():
    specialty = enroll_pin(AccessRole.SPEECH_THERAPIST, "1234")
    superuser = enroll_pin(AccessRole.SUPERUSER, "superuser recovery test")
    assert not specialty.verify("superuser recovery test")
    updated, recovered = rotate_specialty_pin(
        specialty, old_pin="superuser recovery test",
        new_pin="5678", confirmation="5678", superuser=superuser,
    )
    assert recovered is True
    assert updated.verify("5678")
    assert not specialty.verify("superuser recovery test")
    assert superuser.verify("superuser recovery test")


def test_recovery_rejects_bad_old_pin_and_mismatched_confirmation_without_mutation():
    specialty = enroll_pin(AccessRole.OCCUPATIONAL_THERAPIST, "1234")
    superuser = enroll_pin(AccessRole.SUPERUSER, "superuser recovery test")
    for old, new, confirm in (
        ("wrong", "5678", "5678"), ("1234", "5678", "9999"),
        ("1234", "1234", "1234"), ("1234", "abc4", "abc4"),
    ):
        with pytest.raises(PinCredentialError):
            rotate_specialty_pin(
                specialty, old_pin=old, new_pin=new,
                confirmation=confirm, superuser=superuser,
            )
    assert specialty.verify("1234")


def test_privileged_pin_cannot_be_rotated_through_specialty_override():
    superuser = enroll_pin(AccessRole.SUPERUSER, "superuser recovery test")
    with pytest.raises(PinCredentialError, match="specialty_rotation_only"):
        rotate_specialty_pin(
            superuser, old_pin="superuser recovery test",
            new_pin="4321", confirmation="4321",
            superuser=superuser,
        )


def test_stored_verifier_fails_closed_for_weak_iterations_or_corrupt_digest():
    with pytest.raises(PinCredentialError, match="invalid_pin_credential"):
        PinCredential(AccessRole.PSYCHOLOGIST, b"x" * 16, b"x" * 32, 1)
    with pytest.raises(PinCredentialError, match="invalid_pin_credential"):
        PinCredential(AccessRole.PSYCHOLOGIST, b"x", b"x" * 32, PBKDF2_ITERATIONS)
