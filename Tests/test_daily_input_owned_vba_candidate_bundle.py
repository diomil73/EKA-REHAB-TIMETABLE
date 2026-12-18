"""Detached combined VBA candidate is never a route to H10 installation."""
import inspect

import pytest

from rehab_excel.daily_input_action_vba import (
    DAILY_INPUT_MODULE_CODE, install_daily_input_action,
)
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from rehab_excel.daily_input_owned_patch_stage_vba import OWNED_PATCH_STAGE_PROCEDURE
from rehab_excel.daily_input_owned_replacement_stage_vba import OWNED_REPLACEMENT_STAGE_PROCEDURE
from rehab_excel.daily_input_owned_vba_candidate_bundle import (
    DetachedOwnedVbaSourceCandidate,
    OwnedVbaCandidateError,
    build_detached_owned_vba_candidate,
)
from rehab_excel.daily_input_single_owner_contract import (
    SingleOwnerContractError,
    inspect_operation_call_edges,
    inspect_single_owner_sources,
    require_single_owner_sources,
)


def test_builds_canonical_detached_candidate_with_both_owned_stage_fragments():
    before_action = DAILY_INPUT_MODULE_CODE
    before_replacement = GLOBAL_REPLACEMENT_MODULE_CODE
    bundle = build_detached_owned_vba_candidate()
    assert type(bundle) is DetachedOwnedVbaSourceCandidate
    assert bundle.action_module_source.startswith(before_action)
    assert bundle.replacement_module_source.startswith(before_replacement)
    assert bundle.action_module_source.count(
        "Private Function " + OWNED_PATCH_STAGE_PROCEDURE
    ) == 1
    assert bundle.replacement_module_source.count(
        "Private Function " + OWNED_REPLACEMENT_STAGE_PROCEDURE
    ) == 1
    assert before_action == DAILY_INPUT_MODULE_CODE
    assert before_replacement == GLOBAL_REPLACEMENT_MODULE_CODE


def test_detached_candidate_does_not_disable_existing_guard_or_deploy():
    bundle = build_detached_owned_vba_candidate()
    assert OWNED_PATCH_STAGE_PROCEDURE not in DAILY_INPUT_MODULE_CODE
    assert OWNED_REPLACEMENT_STAGE_PROCEDURE not in GLOBAL_REPLACEMENT_MODULE_CODE
    assert "DailyInputJournalApplyEnabled" in bundle.action_module_source
    assert "DailyInputJournalApplyEnabled" in bundle.replacement_module_source
    assert OWNED_PATCH_STAGE_PROCEDURE not in inspect.getsource(install_daily_input_action)
    # This candidate still contains the old writers; it must never be treated
    # as a successful single-owner migration.
    with pytest.raises(SingleOwnerContractError):
        require_single_owner_sources(
            bundle.action_module_source, bundle.replacement_module_source,
        )


def test_detached_bundle_still_exposes_actual_four_call_edges_and_inner_owners():
    bundle = build_detached_owned_vba_candidate()
    edges = inspect_operation_call_edges(
        bundle.action_module_source, bundle.replacement_module_source,
    )
    owners = inspect_single_owner_sources(
        bundle.action_module_source, bundle.replacement_module_source,
    )
    assert len(edges) == 4
    assert len(owners) == 3
    assert all(owner.has_competing_owner for owner in owners)


def test_candidate_has_no_implicit_workbook_or_file_side_effect():
    source = inspect.getsource(build_detached_owned_vba_candidate)
    assert "Workbooks.Open(" not in source
    assert "SaveCopyAs" not in source
    assert "vbproject" not in source
    assert ".Save(" not in source
    assert ".write_text(" not in source
    assert ".write_bytes(" not in source
