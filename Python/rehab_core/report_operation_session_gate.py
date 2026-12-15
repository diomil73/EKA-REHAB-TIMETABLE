"""Session-bound *eligibility* for classified report effects, execution hard-OFF.

A report read entitlement is necessary but NEVER sufficient for invoking
effectful VBA. This pure model does not execute, render, save, export,
authorize an IPC caller, or touch Excel. It must not be used by VBA.
"""
from __future__ import annotations

from dataclasses import dataclass

from rehab_core.report_effect_operation_contract import (
    ReportEffect, inspect_report_operation, effectful_report_execution_enabled,
)
from rehab_core.session_request_gate_prototype import (
    Request, RequestKind, SessionRequestGate,
)


@dataclass(frozen=True)
class ReportDecision:
    # Necessary role eligibility only, not a capability to run a macro.
    eligible_to_request: bool
    executable: bool
    reason: str


class ReportOperationSessionGate:
    """Fail-closed pure authorization design for effectful report requests."""

    def __init__(self, request_gate: SessionRequestGate) -> None:
        if type(request_gate) is not SessionRequestGate:
            raise TypeError("session_request_gate_required")
        self.__requests = request_gate

    def inspect(self, token: str, macro_name: str) -> ReportDecision:
        if type(token) is not str or not token or type(macro_name) is not str:
            return ReportDecision(False, False, "INVALID_REQUEST")
        operation = inspect_report_operation(macro_name)
        if operation is None or type(operation.effect) is not ReportEffect:
            return ReportDecision(False, False, "UNKNOWN_OPERATION")
        if not self.__requests.permits(
            token, Request(RequestKind.READ, operation.scope),
        ):
            return ReportDecision(False, False, "READ_ENTITLEMENT_DENIED")
        # No privileged dispatch exists. Never mistake an entitled Superuser
        # for proof of effect safety, export privacy, storage rollback, or audit.
        if not effectful_report_execution_enabled(macro_name):
            return ReportDecision(True, False, "EXECUTION_DISABLED")
        # Deliberately still closed even if future metadata is accidentally
        # set executable: this class cannot become a VBA dispatcher.
        return ReportDecision(True, False, "TRUSTED_DISPATCHER_REQUIRED")
