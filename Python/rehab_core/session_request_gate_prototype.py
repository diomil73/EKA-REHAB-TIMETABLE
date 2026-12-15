"""Typed, deny-by-default request authorization model for the *future* service.

No Excel integration, command dispatcher, IPC endpoint or side effects.
Only a trusted service may own the PinSessionPrototype and call this gate.
Do not expose tokens or a directly callable authorization object to VBA.
"""
from __future__ import annotations

from dataclasses import dataclass
from enum import Enum

from rehab_core.application_access_policy import (
    AccessRole,
    ReadResource,
    WriteScope,
    can_print_resource,
)
from rehab_core.pin_session_prototype import PinSessionPrototype


class RequestKind(str, Enum):
    READ = "read"
    WRITE = "write"
    PRINT = "print"


@dataclass(frozen=True)
class Request:
    """A typed logical scope, never an executable workbook operation."""
    kind: RequestKind
    resource: ReadResource | WriteScope

    def __post_init__(self) -> None:
        if type(self.kind) is not RequestKind:
            raise ValueError("invalid_request_kind")
        if self.kind is RequestKind.WRITE:
            valid = type(self.resource) is WriteScope
        else:
            valid = type(self.resource) is ReadResource
        if not valid:
            raise ValueError("invalid_request_resource")


class SessionRequestGate:
    """Pure authorization predicate, *not* a trustworthy exposed endpoint."""

    def __init__(self, sessions: PinSessionPrototype) -> None:
        if type(sessions) is not PinSessionPrototype:
            raise TypeError("trusted_session_coordinator_required")
        self.__sessions = sessions

    def permits(self, token: str, request: Request) -> bool:
        # Fail before touching session state for malformed or untyped requests.
        # UI-selected roles, arbitrary strings and crafted request objects
        # can never create a new scope even for Superuser.
        if (
            not isinstance(token, str)
            or not token
            or type(request) is not Request
            or type(request.kind) is not RequestKind
        ):
            return False
        if request.kind is RequestKind.WRITE:
            if type(request.resource) is not WriteScope:
                return False
            return self.__sessions.can_write(token, request.resource)
        if type(request.resource) is not ReadResource:
            return False
        if request.kind is RequestKind.READ:
            return self.__sessions.can_read(token, request.resource)
        if request.kind is RequestKind.PRINT:
            role = self.__sessions.role_for(token)
            return role is not None and can_print_resource(role, request.resource)
        return False


def check_request(
    sessions: PinSessionPrototype, token: str, request: Request,
) -> bool:
    """One pure service-design exercise with no workbook transaction."""
    return SessionRequestGate(sessions).permits(token, request)
