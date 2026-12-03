"""Pure, deny-by-default DIOMIL role access policy contract.

This module does NOT authenticate PINs, create sessions, enforce Excel
worksheet protection, or authorize a write by itself. A future trusted
composition root may call these predicates only after the local service has
verified the selected role/PIN. Never pass a UI-selected category as an
authenticated role.
"""
from __future__ import annotations

from enum import Enum


class AccessRole(str, Enum):
    SUPERUSER = "superuser"
    PHYSIOTHERAPIST = "physiotherapist"
    OCCUPATIONAL_THERAPIST = "occupational_therapist"
    SPEECH_THERAPIST = "speech_therapist"
    PSYCHOLOGIST = "psychologist"
    SPECIAL_PE_INSTRUCTOR = "special_pe_instructor"
    OBSERVER = "observer"
    ADMINISTRATOR_OBSERVER = "administrator_observer"


class ReadResource(str, Enum):
    MASTER = "master"
    THERAPY_REPLACEMENT = "therapy_replacement"
    DAILY_THERAPIST = "daily_therapist"
    PATIENT_PROGRESS = "patient_progress"
    THERAPIST_STATISTICS = "therapist_statistics"
    PATIENT_STATISTICS = "patient_statistics"
    MANAGEMENT_SUMMARY = "management_summary"
    DAILY_INPUT = "daily_input"
    REGISTRY_MANAGEMENT = "registry_management"


class WriteScope(str, Enum):
    PHYSIOTHERAPY = "physiotherapy"
    RECLINING = "reclining"
    POOL = "pool"
    ROBOTICS = "robotics"
    AFTERNOON_PROGRAM = "afternoon_program"
    OCCUPATIONAL_THERAPY = "occupational_therapy"
    SPEECH_THERAPY = "speech_therapy"
    PSYCHOLOGY = "psychology"
    SPECIAL_PE = "special_pe"


_ROLE_READ_RESOURCES: dict[AccessRole, frozenset[ReadResource]] = {
    AccessRole.SUPERUSER: frozenset(ReadResource),
    AccessRole.PHYSIOTHERAPIST: frozenset(
        {
            ReadResource.MASTER,
            ReadResource.THERAPY_REPLACEMENT,
            ReadResource.DAILY_THERAPIST,
        }
    ),
    AccessRole.OCCUPATIONAL_THERAPIST: frozenset({ReadResource.MASTER}),
    AccessRole.SPEECH_THERAPIST: frozenset({ReadResource.MASTER}),
    AccessRole.PSYCHOLOGIST: frozenset({ReadResource.MASTER}),
    AccessRole.SPECIAL_PE_INSTRUCTOR: frozenset({ReadResource.MASTER}),
    AccessRole.OBSERVER: frozenset({ReadResource.MASTER}),
    AccessRole.ADMINISTRATOR_OBSERVER: frozenset(
        {ReadResource.MASTER, ReadResource.PATIENT_PROGRESS}
    ),
}

_ROLE_WRITE_SCOPES: dict[AccessRole, frozenset[WriteScope]] = {
    AccessRole.SUPERUSER: frozenset(WriteScope),
    AccessRole.PHYSIOTHERAPIST: frozenset(
        {
            WriteScope.PHYSIOTHERAPY,
            WriteScope.RECLINING,
            WriteScope.POOL,
            WriteScope.ROBOTICS,
            WriteScope.AFTERNOON_PROGRAM,
        }
    ),
    AccessRole.OCCUPATIONAL_THERAPIST: frozenset(
        {WriteScope.OCCUPATIONAL_THERAPY}
    ),
    AccessRole.SPEECH_THERAPIST: frozenset({WriteScope.SPEECH_THERAPY}),
    AccessRole.PSYCHOLOGIST: frozenset({WriteScope.PSYCHOLOGY}),
    AccessRole.SPECIAL_PE_INSTRUCTOR: frozenset({WriteScope.SPECIAL_PE}),
    AccessRole.OBSERVER: frozenset(),
    AccessRole.ADMINISTRATOR_OBSERVER: frozenset(),
}


def can_view_resource(role: AccessRole, resource: ReadResource | str) -> bool:
    """Return whether an authenticated role may view a workbook resource.

    Superuser has unrestricted read visibility. Every other role is limited
    to its explicit enum-backed allowlist; unknown resources fail closed.
    """
    if type(role) is not AccessRole:
        return False
    if role is AccessRole.SUPERUSER:
        return isinstance(resource, str) and bool(resource.strip())
    if type(resource) is not ReadResource:
        return False
    return resource in _ROLE_READ_RESOURCES[role]


def can_print_master(role: AccessRole) -> bool:
    """Every authenticated category may print the common Master."""
    return type(role) is AccessRole


def can_print_resource(role: AccessRole, resource: ReadResource) -> bool:
    """Printing is explicitly limited to the common Master in this contract."""
    return can_print_master(role) and resource is ReadResource.MASTER


def can_edit_scope(role: AccessRole, scope: WriteScope | str) -> bool:
    """Return whether an authenticated role may edit one logical write scope.

    Superuser has unrestricted write access. Every other role is limited to
    its explicit enum-backed allowlist; unknown scopes fail closed.
    """
    if type(role) is not AccessRole:
        return False
    if role is AccessRole.SUPERUSER:
        return isinstance(scope, str) and bool(scope.strip())
    if type(scope) is not WriteScope:
        return False
    return scope in _ROLE_WRITE_SCOPES[role]


def read_resources_for(role: AccessRole) -> frozenset[ReadResource]:
    """Return the immutable declared read scope; invalid role yields no access."""
    if type(role) is not AccessRole:
        return frozenset()
    return _ROLE_READ_RESOURCES[role]


def write_scopes_for(role: AccessRole) -> frozenset[WriteScope]:
    """Return the immutable declared write scope; invalid role yields no access."""
    if type(role) is not AccessRole:
        return frozenset()
    return _ROLE_WRITE_SCOPES[role]
