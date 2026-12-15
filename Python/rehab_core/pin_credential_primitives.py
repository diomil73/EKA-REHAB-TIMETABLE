"""DIOMIL service-side PIN credential *primitives*, not an auth service.

No built-in PINs, storage, Excel/VBA access, login sessions, or network API.
The future trusted Windows service must provide persistent protected storage,
strict online attempt limits, audit, secure enrollment, and session revocation.
Never call these primitives from untrusted workbook code as an authorization
decision. The Superuser override is exposed only for specialty PIN rotation.
"""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import pbkdf2_hmac
from hmac import compare_digest
from secrets import token_bytes

from rehab_core.application_access_policy import AccessRole

# OWASP-style deliberately slow PBKDF2-HMAC-SHA256 policy. The 4-digit
# specialty PIN is inherently low entropy; online throttling is mandatory.
PBKDF2_ITERATIONS = 600_000
SALT_BYTES = 16
DIGEST_BYTES = 32
SPECIALTY_ROLES = frozenset({
    AccessRole.PHYSIOTHERAPIST,
    AccessRole.OCCUPATIONAL_THERAPIST,
    AccessRole.SPEECH_THERAPIST,
    AccessRole.PSYCHOLOGIST,
    AccessRole.SPECIAL_PE_INSTRUCTOR,
})
PRIVILEGED_ROLES = frozenset({
    AccessRole.SUPERUSER,
    AccessRole.ADMINISTRATOR_OBSERVER,
})


class PinCredentialError(ValueError):
    """Fixed, non-sensitive failure that never includes an entered PIN."""


def _valid_pin(role: AccessRole, pin: str) -> bool:
    if type(role) is not AccessRole or not isinstance(pin, str):
        return False
    if role in SPECIALTY_ROLES:
        return len(pin) == 4 and pin.isascii() and pin.isdecimal()
    if role in PRIVILEGED_ROLES:
        # Privileged PIN length was not finalized. Do not prohibit a
        # deliberately chosen longer passphrase (limit resource use).
        return 4 <= len(pin) <= 128 and all(32 <= ord(ch) <= 126 for ch in pin)
    return False  # Passwordless Observer must not acquire a PIN by accident.


def _derive(pin: str, salt: bytes, iterations: int) -> bytes:
    return pbkdf2_hmac("sha256", pin.encode("utf-8"), salt, iterations, DIGEST_BYTES)


@dataclass(frozen=True)
class PinCredential:
    """Immutable salted verifier; do not log, serialize into XLSM or expose."""
    role: AccessRole
    salt: bytes
    verifier: bytes
    iterations: int

    def __post_init__(self) -> None:
        if (
            type(self.role) is not AccessRole
            or self.role not in SPECIALTY_ROLES | PRIVILEGED_ROLES
            or type(self.salt) is not bytes or len(self.salt) != SALT_BYTES
            or type(self.verifier) is not bytes or len(self.verifier) != DIGEST_BYTES
            or type(self.iterations) is not int
            or self.iterations < PBKDF2_ITERATIONS
        ):
            raise PinCredentialError("invalid_pin_credential")

    def verify(self, candidate: str) -> bool:
        """For trusted service use only, *after* enforced rate-limit decision."""
        if not _valid_pin(self.role, candidate):
            return False
        return compare_digest(
            self.verifier, _derive(candidate, self.salt, self.iterations),
        )


def enroll_pin(role: AccessRole, pin: str) -> PinCredential:
    """Create an independent salted credential for an approved PIN-bearing role."""
    if not _valid_pin(role, pin):
        raise PinCredentialError("invalid_pin_format_or_role")
    salt = token_bytes(SALT_BYTES)
    return PinCredential(
        role=role, salt=salt,
        verifier=_derive(pin, salt, PBKDF2_ITERATIONS),
        iterations=PBKDF2_ITERATIONS,
    )


def rotate_specialty_pin(
    current: PinCredential,
    *,
    old_pin: str,
    new_pin: str,
    confirmation: str,
    superuser: PinCredential | None = None,
) -> tuple[PinCredential, bool]:
    """Rotate one specialty verifier, optionally using Superuser recovery.

    The return flag signals *recovery method only*. It MUST NOT be
    converted to an authenticated specialty or Superuser session.
    The trusted service must enforce request throttling, audit, uniqueness
    across other PINs, persistent atomic replacement, and invalidate
    preexisting role sessions. No state is mutated here.
    """
    if not isinstance(current, PinCredential) or current.role not in SPECIALTY_ROLES:
        raise PinCredentialError("specialty_rotation_only")
    if not _valid_pin(current.role, new_pin) or new_pin != confirmation:
        raise PinCredentialError("new_pin_invalid_or_unconfirmed")
    own_verified = current.verify(old_pin)
    override_verified = (
        not own_verified
        and isinstance(superuser, PinCredential)
        and superuser.role is AccessRole.SUPERUSER
        and superuser.verify(old_pin)
    )
    if not own_verified and not override_verified:
        raise PinCredentialError("pin_authorization_denied")
    if current.verify(new_pin):
        raise PinCredentialError("new_pin_must_differ")
    return enroll_pin(current.role, new_pin), override_verified
