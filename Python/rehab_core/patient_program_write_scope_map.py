"""Map canonical patient-program treatments and Master columns to role write scopes.

The mapping is logical and source-derived. It does not authenticate users or
authorize a live workbook write; callers must use a verified role/session and
enforce the scope at every persistence boundary.
"""
from __future__ import annotations

from rehab_core.application_access_policy import (
    AccessRole,
    WriteScope,
    can_edit_scope,
)


TREATMENT_WRITE_SCOPES: dict[str, WriteScope] = {
    "ΦΘ": WriteScope.PHYSIOTHERAPY,
    "Ρομποτικό": WriteScope.ROBOTICS,
    "Πισίνα": WriteScope.POOL,
    "Ανακλινόμενο": WriteScope.RECLINING,
    "Εργο": WriteScope.OCCUPATIONAL_THERAPY,
    "Λογο": WriteScope.SPEECH_THERAPY,
    "ΕΦΑ": WriteScope.SPECIAL_PE,
    "Ψυχ": WriteScope.PSYCHOLOGY,
}


# TxMasterColumn in PatientProgramTransaction uses D:K (4:11).
# Master toolbar schema adds the afternoon-program column at L (12).
MASTER_COLUMN_WRITE_SCOPES: dict[int, WriteScope] = {
    4: WriteScope.PHYSIOTHERAPY,
    5: WriteScope.ROBOTICS,
    6: WriteScope.POOL,
    7: WriteScope.RECLINING,
    8: WriteScope.OCCUPATIONAL_THERAPY,
    9: WriteScope.SPEECH_THERAPY,
    10: WriteScope.SPECIAL_PE,
    11: WriteScope.PSYCHOLOGY,
    12: WriteScope.AFTERNOON_PROGRAM,
}


def scope_for_treatment(treatment: str) -> WriteScope | None:
    if not isinstance(treatment, str):
        return None
    token = treatment.strip().casefold()
    return next(
        (scope for label, scope in TREATMENT_WRITE_SCOPES.items()
         if label.casefold() == token),
        None,
    )


def scope_for_master_column(column: int) -> WriteScope | None:
    if isinstance(column, bool) or not isinstance(column, int):
        return None
    return MASTER_COLUMN_WRITE_SCOPES.get(column)


def can_edit_treatment(role: AccessRole, treatment: str) -> bool:
    scope = scope_for_treatment(treatment)
    if scope is None:
        return role is AccessRole.SUPERUSER and isinstance(treatment, str) and bool(treatment.strip())
    return can_edit_scope(role, scope)


def can_edit_master_column(role: AccessRole, column: int) -> bool:
    scope = scope_for_master_column(column)
    if scope is None:
        return role is AccessRole.SUPERUSER and isinstance(column, int) and not isinstance(column, bool)
    return can_edit_scope(role, scope)
