"""Isolated in-memory DIOMIL PIN/session lifecycle prototype.

NOT a Windows service, authentication boundary for Excel, persistent credential
store or clinical authorization. Never expose a coordinator or its capability
tokens to VBA/workbooks. A trusted service must own this logic, durable attempt
limits, storage, auditing and session invalidation before any real integration.
"""
from __future__ import annotations

from dataclasses import dataclass
from secrets import token_urlsafe
from time import monotonic
from typing import Callable

from rehab_core.application_access_policy import (
    AccessRole, ReadResource, WriteScope, can_view_resource, can_edit_scope,
)
from rehab_core.pin_credential_primitives import (
    PinCredential, PinCredentialError, SPECIALTY_ROLES, PRIVILEGED_ROLES,
    rotate_specialty_pin,
)


class SessionDenied(Exception):
    """Fixed error: never include credentials, tokens, or private content."""


@dataclass(frozen=True)
class _Lease:
    role: AccessRole
    issued: float
    deadline: float
    generation: int


class PinSessionPrototype:
    """Disposable single-process model for tested authentication transitions.

    This object MUST NOT become callable directly by Excel/VBA. It has no
    durable rate limits, secure storage, audit, IPC peer authentication or
    cross-process locking. A real Windows service must provide those first.
    """

    def __init__(
        self,
        credentials: dict[AccessRole, PinCredential],
        *,
        clock: Callable[[], float] = monotonic,
        ttl_seconds: float = 300.0,
        max_attempts: int = 3,
        lock_seconds: float = 60.0,
    ) -> None:
        if (
            not 0 < ttl_seconds <= 3600
            or not 1 <= max_attempts <= 10
            or not 1 <= lock_seconds <= 3600
        ):
            raise SessionDenied("invalid_session_configuration")
        if (
            type(credentials) is not dict
            or any(
                type(role) is not AccessRole
                or role not in SPECIALTY_ROLES | PRIVILEGED_ROLES
                or not isinstance(credential, PinCredential)
                or credential.role is not role
                for role, credential in credentials.items()
            )
        ):
            raise SessionDenied("invalid_credential_inventory")
        self._credentials = dict(credentials)
        self._clock = clock
        self._ttl = ttl_seconds
        self._limit = max_attempts
        self._lock = lock_seconds
        self._failures: dict[AccessRole, int] = {}
        self._blocked_until: dict[AccessRole, float] = {}
        self._sessions: dict[str, _Lease] = {}
        self._generation: dict[AccessRole, int] = {}
        self._active_token: str | None = None

    def _time(self) -> float:
        now = float(self._clock())
        if not (0 <= now < float("inf")):
            raise SessionDenied("invalid_monotonic_clock")
        return now

    def _check_throttle(self, role: AccessRole, now: float) -> None:
        until = self._blocked_until.get(role, 0)
        if now < until:
            raise SessionDenied("authentication_denied")
        if until:
            self._blocked_until.pop(role, None)
            self._failures.pop(role, None)

    def _failed(self, role: AccessRole, now: float) -> None:
        count = self._failures.get(role, 0) + 1
        self._failures[role] = count
        if count >= self._limit:
            self._blocked_until[role] = now + self._lock
        raise SessionDenied("authentication_denied")

    def login(self, selected: AccessRole, pin: str) -> str:
        """Issue role capability only after verifying its *own* credential.

        Observer with empty PIN gets Observer only. Administrator credential
        entered through Observer selection yields administrator Observer,
        never a Superuser or clinical-writing specialty role.
        """
        # The role picker is a log-out boundary, even if the new
        # credential is invalid, throttled or the clock is unavailable.
        # Never leave previous staff permissions active after an attempted
        # staff switch on the shared Windows workstation.
        self.logout()
        now = self._time()
        if type(selected) is not AccessRole or not isinstance(pin, str):
            raise SessionDenied("authentication_denied")
        role = selected
        if selected is AccessRole.OBSERVER:
            if pin == "":
                role = AccessRole.OBSERVER
            else:
                role = AccessRole.ADMINISTRATOR_OBSERVER
        elif selected is AccessRole.ADMINISTRATOR_OBSERVER:
            # No separate direct role selector: Admin uses Observer PIN field.
            raise SessionDenied("authentication_denied")

        if role is not AccessRole.OBSERVER:
            self._check_throttle(role, now)
            credential = self._credentials.get(role)
            if credential is None or not credential.verify(pin):
                self._failed(role, now)
            self._failures.pop(role, None)

        token = token_urlsafe(32)
        self._sessions[token] = _Lease(
            role=role, issued=now, deadline=now + self._ttl,
            generation=self._generation.get(role, 0),
        )
        self._active_token = token
        return token

    def role_for(self, token: str) -> AccessRole | None:
        """Never trust a UI-supplied role string as a session."""
        if not isinstance(token, str) or not token or token != self._active_token:
            return None
        lease = self._sessions.get(token)
        if lease is None or self._time() >= lease.deadline or (
            lease.generation != self._generation.get(lease.role, 0)
        ):
            self.logout()
            return None
        return lease.role

    def can_read(self, token: str, resource: ReadResource) -> bool:
        role = self.role_for(token)
        return role is not None and can_view_resource(role, resource)

    def can_write(self, token: str, scope: WriteScope) -> bool:
        role = self.role_for(token)
        return role is not None and can_edit_scope(role, scope)

    def logout(self) -> None:
        self._sessions.clear()
        self._active_token = None

    def workstation_locked(self) -> None:
        self.logout()

    def rotate_specialty(
        self, role: AccessRole, *,
        old_pin: str, new_pin: str, confirmation: str,
    ) -> bool:
        """Demonstrate recovery transition, never privileged login.

        No credentials or sessions are changed unless verification succeeds.
        A real service needs rate-limit/audit/durable replacement and a
        transaction boundary before using any analogous API.
        """
        if type(role) is not AccessRole or role not in SPECIALTY_ROLES:
            raise SessionDenied("rotation_denied")
        now = self._time()
        self._check_throttle(role, now)
        current = self._credentials.get(role)
        if current is None:
            self._failed(role, now)
        try:
            updated, recovery = rotate_specialty_pin(
                current, old_pin=old_pin, new_pin=new_pin,
                confirmation=confirmation,
                superuser=self._credentials.get(AccessRole.SUPERUSER),
            )
        except PinCredentialError:
            self._failed(role, now)
        self._credentials[role] = updated
        self._generation[role] = self._generation.get(role, 0) + 1
        self._failures.pop(role, None)
        self.logout()  # Shared PC: all previously issued capabilities revoked.
        return recovery
