"""Detached H10 VBA source candidate combining parent-owned mutation stages.

This module only builds two strings in memory for review/testing and makes NO
changes to a workbook, COM project, or shipped production module. Legacy
inner Save/Restore writers intentionally remain present, so the existing
single-owner migration gate must still reject this source. This bundle is
NOT installable or an authorization to run Apply.
"""
from __future__ import annotations

from dataclasses import dataclass

from .daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from .global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from .daily_input_owned_patch_stage_vba import (
    OWNED_PATCH_STAGE_PROCEDURE, OWNED_PATCH_STAGE_VBA,
)
from .daily_input_owned_replacement_stage_vba import (
    OWNED_REPLACEMENT_STAGE_PROCEDURE, OWNED_REPLACEMENT_STAGE_VBA,
)
from .daily_input_single_owner_contract import (
    SingleOwnerContractError, require_single_owner_sources,
    inspect_single_owner_sources, inspect_operation_call_edges,
)


class OwnedVbaCandidateError(RuntimeError):
    """Unsafe source candidate must not be used by a workbook installer."""


@dataclass(frozen=True)
class DetachedOwnedVbaSourceCandidate:
    action_module_source: str
    replacement_module_source: str
    # Deliberately no installer, trusted marker, or active Apply flag.


def build_detached_owned_vba_candidate() -> DetachedOwnedVbaSourceCandidate:
    """Append non-durable stages only; retain deliberate failing legacy guard."""
    if (OWNED_PATCH_STAGE_PROCEDURE in DAILY_INPUT_MODULE_CODE
            or OWNED_REPLACEMENT_STAGE_PROCEDURE in GLOBAL_REPLACEMENT_MODULE_CODE):
        raise OwnedVbaCandidateError("Owned stage already deployed into active source")
    if (DAILY_INPUT_MODULE_CODE.count("End Function") < 1
            or GLOBAL_REPLACEMENT_MODULE_CODE.count("End Function") < 1):
        raise OwnedVbaCandidateError("Missing canonical active VBA source")
    # These are VBA CODE strings, not Python module source strings.
    # Append directly to the strings so they can be independently inspected.
    action = DAILY_INPUT_MODULE_CODE.rstrip() + "\n\n" + OWNED_PATCH_STAGE_VBA
    replacement = (
        GLOBAL_REPLACEMENT_MODULE_CODE.rstrip()
        + "\n\n" + OWNED_REPLACEMENT_STAGE_VBA
    )
    if (action.count("Private Function " + OWNED_PATCH_STAGE_PROCEDURE) != 1
            or replacement.count(
                "Private Function " + OWNED_REPLACEMENT_STAGE_PROCEDURE
            ) != 1):
        raise OwnedVbaCandidateError("Owned stages duplicated")
    owners = inspect_single_owner_sources(action, replacement)
    if not any(item.has_competing_owner for item in owners):
        raise OwnedVbaCandidateError("Detached source lost its legacy unsafe-owner evidence")
    inspect_operation_call_edges(action, replacement)
    try:
        # Legacy production writers remain deliberately unsafe: do not let an
        # accidental refactor make this detached source appear deployable.
        require_single_owner_sources(action, replacement)
    except SingleOwnerContractError:
        pass
    else:
        raise OwnedVbaCandidateError(
            "Detached source unexpectedly satisfies single-owner deployment gate"
        )
    return DetachedOwnedVbaSourceCandidate(action, replacement)
