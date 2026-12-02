"""Fail-closed trust boundary for recurring shared-slot approval actions.

This module defines an adapter contract only. It does not authenticate a user,
load an authorization registry, access Windows APIs, or persist approvals.
Until a trusted provider is configured, approval actions remain unavailable.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Literal, Protocol, runtime_checkable


SharedSlotApprovalAction = Literal["APPROVE", "REVOKE"]


class SharedSlotApprovalTrustError(RuntimeError):
    """The identity or authorization boundary could not be satisfied."""


class SharedSlotApprovalTrustUnavailable(SharedSlotApprovalTrustError):
    """No independently trusted identity/authorization provider is configured."""


@dataclass(frozen=True)
class AuthenticatedApprover:
    """Immutable principal assertion returned by a trusted provider.

    subject_id must be an immutable provider-native identifier (for example,
    a Windows SID), never a display name, workbook value or environment string.
    """

    issuer: str
    subject_id: str
    authentication_method: str
    authenticated_at: datetime

    def __post_init__(self) -> None:
        for value in (self.issuer, self.subject_id, self.authentication_method):
            if (
                not isinstance(value, str)
                or not value.strip()
                or value != value.strip()
            ):
                raise SharedSlotApprovalTrustError("Invalid authenticated principal")
        if (
            not isinstance(self.authenticated_at, datetime)
            or self.authenticated_at.tzinfo is None
            or self.authenticated_at.utcoffset() is None
        ):
            raise SharedSlotApprovalTrustError(
                "Authenticated principal timestamp must include a timezone"
            )


@dataclass(frozen=True)
class ApprovalAuthorizationDecision:
    """Provider-issued authorization result bound to one principal and action."""

    issuer: str
    subject_id: str
    action: str
    allowed: bool
    policy_version: str
    evaluated_at: datetime

    def __post_init__(self) -> None:
        if self.action not in ("APPROVE", "REVOKE"):
            raise SharedSlotApprovalTrustError("Unknown approval action")
        if type(self.allowed) is not bool:
            raise SharedSlotApprovalTrustError("Authorization allowed must be Boolean")
        for value in (
            self.issuer,
            self.subject_id,
            self.policy_version,
        ):
            if (
                not isinstance(value, str)
                or not value.strip()
                or value != value.strip()
            ):
                raise SharedSlotApprovalTrustError("Invalid authorization decision")
        if (
            not isinstance(self.evaluated_at, datetime)
            or self.evaluated_at.tzinfo is None
            or self.evaluated_at.utcoffset() is None
        ):
            raise SharedSlotApprovalTrustError(
                "Authorization timestamp must include a timezone"
            )


@runtime_checkable
class SharedSlotApprovalTrustProvider(Protocol):
    """Trusted composition-root adapter, not an object supplied by the UI."""

    def authenticate_current(self) -> AuthenticatedApprover:
        """Return the OS/provider-authenticated current principal."""

    def authorize(
        self,
        principal: AuthenticatedApprover,
        action: SharedSlotApprovalAction,
    ) -> ApprovalAuthorizationDecision:
        """Evaluate the current protected policy for this action."""


class UnavailableSharedSlotApprovalTrustProvider:
    """Default fail-closed provider used until a real trust root is installed."""

    def authenticate_current(self) -> AuthenticatedApprover:
        raise SharedSlotApprovalTrustUnavailable(
            "No trusted shared-slot approver identity provider is configured"
        )

    def authorize(
        self,
        principal: AuthenticatedApprover,
        action: SharedSlotApprovalAction,
    ) -> ApprovalAuthorizationDecision:
        raise SharedSlotApprovalTrustUnavailable(
            "No trusted shared-slot authorization provider is configured"
        )


def require_authorized_shared_slot_approver(
    provider: SharedSlotApprovalTrustProvider,
    action: SharedSlotApprovalAction,
) -> AuthenticatedApprover:
    """Obtain and verify an authenticated, currently authorized principal.

    The provider must be installed by trusted application composition, never
    passed through workbook/UI data. Any missing, malformed, mismatched,
    denied or unavailable result fails closed.
    """
    if action not in ("APPROVE", "REVOKE"):
        raise SharedSlotApprovalTrustError("Unknown shared-slot approval action")
    if not isinstance(provider, SharedSlotApprovalTrustProvider):
        raise SharedSlotApprovalTrustUnavailable(
            "Trusted shared-slot approval provider is not configured"
        )
    try:
        principal = provider.authenticate_current()
        if type(principal) is not AuthenticatedApprover:
            raise SharedSlotApprovalTrustError(
                "Identity provider returned an invalid principal"
            )
        decision = provider.authorize(principal, action)
        if type(decision) is not ApprovalAuthorizationDecision:
            raise SharedSlotApprovalTrustError(
                "Authorization provider returned an invalid decision"
            )
        if (
            decision.issuer != principal.issuer
            or decision.subject_id != principal.subject_id
            or decision.action != action
        ):
            raise SharedSlotApprovalTrustError(
                "Authorization decision is not bound to the authenticated principal/action"
            )
        if not decision.allowed:
            raise SharedSlotApprovalTrustError(
                "Authenticated principal is not authorized for this action"
            )
        return principal
    except SharedSlotApprovalTrustError:
        raise
    except Exception as exc:
        raise SharedSlotApprovalTrustUnavailable(
            "Trusted shared-slot identity/authorization provider failed"
        ) from exc
