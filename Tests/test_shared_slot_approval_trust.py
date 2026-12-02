from datetime import datetime, timezone

import pytest

from rehab_core.shared_slot_approval_trust import (
    ApprovalAuthorizationDecision,
    AuthenticatedApprover,
    SharedSlotApprovalTrustError,
    SharedSlotApprovalTrustUnavailable,
    UnavailableSharedSlotApprovalTrustProvider,
    require_authorized_shared_slot_approver,
)


NOW = datetime(2026, 12, 2, 12, 0, tzinfo=timezone.utc)


class FakeTrustedProvider:
    def __init__(self, *, allowed=True, decision_overrides=None):
        self.allowed = allowed
        self.decision_overrides = decision_overrides or {}
        self.auth_calls = 0
        self.authorization_calls = []

    def authenticate_current(self):
        self.auth_calls += 1
        return AuthenticatedApprover(
            issuer="test-idp",
            subject_id="S-1-5-21-1001",
            authentication_method="test-token",
            authenticated_at=NOW,
        )

    def authorize(self, principal, action):
        self.authorization_calls.append((principal, action))
        values = {
            "issuer": principal.issuer,
            "subject_id": principal.subject_id,
            "action": action,
            "allowed": self.allowed,
            "policy_version": "test-policy-v1",
            "evaluated_at": NOW,
        }
        values.update(self.decision_overrides)
        return ApprovalAuthorizationDecision(**values)


def test_default_unavailable_provider_fails_closed_for_approve():
    with pytest.raises(SharedSlotApprovalTrustUnavailable):
        require_authorized_shared_slot_approver(
            UnavailableSharedSlotApprovalTrustProvider(), "APPROVE"
        )


def test_default_unavailable_provider_fails_closed_for_revoke():
    with pytest.raises(SharedSlotApprovalTrustUnavailable):
        require_authorized_shared_slot_approver(
            UnavailableSharedSlotApprovalTrustProvider(), "REVOKE"
        )


def test_missing_provider_fails_closed():
    with pytest.raises(SharedSlotApprovalTrustUnavailable):
        require_authorized_shared_slot_approver(None, "APPROVE")


@pytest.mark.parametrize("action", ["APPROVE", "REVOKE"])
def test_authorized_provider_returns_immutable_authenticated_principal(action):
    provider = FakeTrustedProvider()

    principal = require_authorized_shared_slot_approver(provider, action)

    assert principal.subject_id == "S-1-5-21-1001"
    assert principal.issuer == "test-idp"
    assert provider.auth_calls == 1
    assert provider.authorization_calls == [(principal, action)]


def test_denied_authorization_fails_closed():
    with pytest.raises(SharedSlotApprovalTrustError, match="not authorized"):
        require_authorized_shared_slot_approver(
            FakeTrustedProvider(allowed=False), "APPROVE"
        )


@pytest.mark.parametrize(
    "overrides",
    [
        {"issuer": "other-idp"},
        {"subject_id": "S-1-5-21-9999"},
        {"action": "REVOKE"},
    ],
)
def test_authorization_decision_must_match_principal_and_action(overrides):
    with pytest.raises(SharedSlotApprovalTrustError, match="not bound"):
        require_authorized_shared_slot_approver(
            FakeTrustedProvider(decision_overrides=overrides), "APPROVE"
        )


def test_provider_cannot_return_untyped_principal():
    class InvalidProvider:
        def authenticate_current(self):
            return {"subject_id": "forged"}

        def authorize(self, principal, action):
            raise AssertionError("must not authorize malformed principal")

    with pytest.raises(SharedSlotApprovalTrustError, match="invalid principal"):
        require_authorized_shared_slot_approver(InvalidProvider(), "APPROVE")


def test_provider_runtime_failure_becomes_trust_unavailable():
    class BrokenProvider:
        def authenticate_current(self):
            raise OSError("identity subsystem unavailable")

        def authorize(self, principal, action):
            raise AssertionError("must not authorize")

    with pytest.raises(SharedSlotApprovalTrustUnavailable):
        require_authorized_shared_slot_approver(BrokenProvider(), "APPROVE")


def test_invalid_action_fails_closed():
    with pytest.raises(SharedSlotApprovalTrustError, match="Unknown"):
        require_authorized_shared_slot_approver(FakeTrustedProvider(), "DELETE")


def test_principal_rejects_naive_timestamp_and_blank_identity():
    with pytest.raises(SharedSlotApprovalTrustError):
        AuthenticatedApprover("idp", "subject", "token", datetime(2026, 12, 2))
    with pytest.raises(SharedSlotApprovalTrustError):
        AuthenticatedApprover("idp", " ", "token", NOW)


def test_decision_rejects_non_boolean_authorization():
    with pytest.raises(SharedSlotApprovalTrustError):
        ApprovalAuthorizationDecision(
            issuer="idp",
            subject_id="subject",
            action="APPROVE",
            allowed=1,
            policy_version="v1",
            evaluated_at=NOW,
        )
