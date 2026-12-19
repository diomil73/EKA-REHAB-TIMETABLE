"""Source contract for the new noninstalled parent-owned H10 routing."""
import re

import pytest

from rehab_excel.daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from rehab_excel.daily_input_owned_routing_candidate import (
    OwnedRoutingError, _replace_procedure, build_detached_h10_owned_routing,
)
from rehab_excel.daily_input_single_owner_contract import (
    _procedure_lines, _without_vba_comments_and_strings, inspect_single_owner_sources,
    require_single_owner_sources, SingleOwnerContractError,
)


def body(source, name):
    return "\n".join(_without_vba_comments_and_strings(line)
                     for _, line in _procedure_lines(source, name))


def test_detached_route_removes_competing_owners_without_changing_production():
    original = inspect_single_owner_sources(DAILY_INPUT_MODULE_CODE, GLOBAL_REPLACEMENT_MODULE_CODE)
    assert all(item.has_competing_owner for item in original)
    routed = build_detached_h10_owned_routing()
    assert not any(item.has_competing_owner for item in inspect_single_owner_sources(
        routed.action_module_source, routed.replacement_module_source))
    # Legacy gate must still reject this intentionally different, locked graph.
    with pytest.raises(SingleOwnerContractError):
        require_single_owner_sources(routed.action_module_source, routed.replacement_module_source)
    assert "StageH10InitialPayload" not in DAILY_INPUT_MODULE_CODE
    assert "StageReplacementsFromParent" not in GLOBAL_REPLACEMENT_MODULE_CODE


def test_actual_parent_routes_through_two_in_memory_stages():
    routed = build_detached_h10_owned_routing()
    action, repl = routed.action_module_source, routed.replacement_module_source
    initial = body(action, "StageH10InitialPayload")
    second = body(action, "StageH10OwnedReplacements")
    patch = body(action, "ApplyValidatedDailyInputPayload")
    resolver = body(repl, "StageReplacementsFromParent")
    persist = body(repl, "PersistReplacementPayload")
    assert "StageDailyInputAndLedgerOwned(payloadPath)" in initial
    assert "StageReplacementsFromParent(" in second
    assert "StageDailyInputPayloadOwned(payloadPath)" in patch
    assert "PersistReplacementPayload(payloadAbsolute, True)" in resolver
    assert "StageReplacementPayloadOwned(" in persist
    assert "ApplyValidatedDailyInputPayload(patchPath)" in persist
    for part in (initial, second):
        assert part.index("If Not H10VerifiedCoordinatorInstalled()") < part.index("ownedH10StageActive = True")
        assert "Finish:\n    ownedH10StageActive = False" in part
    for part in (patch, resolver, persist):
        assert "If Not H10OwnedStageIsActive() Then Exit Function" in part
    assert "H10VerifiedCoordinatorInstalled = False" in body(action, "H10VerifiedCoordinatorInstalled")
    for part in (initial, second, patch, resolver, persist,
                 body(action, "StageDailyInputPayloadOwned"), body(action, "StageDailyInputAndLedgerOwned"),
                 body(repl, "StageReplacementPayloadOwned")):
        assert not re.search(r"\.Save\b|\bSaveCopyAs\b|\bSaveAs\b|\bKill\b|\bApplication\.Run\b", part, re.I)


def test_replacement_planner_uses_distinct_snapshot_and_keeps_review_pending():
    routed = build_detached_h10_owned_routing()
    resolver = "\n".join(line for _, line in _procedure_lines(
        routed.replacement_module_source, "StageReplacementsFromParent"))
    assert 'ResolveReplacementPreparationScript()' not in resolver
    assert 'WScript.Shell' not in resolver
    assert 'parent_plan_only' in resolver
    assert 'JsonStringValue(responseText, "operation_id")' in resolver
    assert 'JsonStringValue(responseText, "date")' in resolver
    assert 'JsonStringValue(responseText, "checkpoint_sha256")' in resolver
    assert 'JsonStringValue(responseText, "payload_sha256")' in resolver
    assert 'expectedCheckpointSha' in resolver
    assert 'expectedPayloadSha' in resolver
    assert resolver.count('H10OwnedServiceDateMatches(expectedServiceDate)') == 2
    assert 'OwnedLedgerDateKey(' in body(routed.action_module_source, "H10OwnedServiceDateMatches")
    assert 'StrComp(snapshotAbsolute, liveAbsolute, vbTextCompare) = 0' in resolver
    assert 'If Not fso.FileExists(payloadAbsolute) Or Not fso.FileExists(responseAbsolute)' in resolver
    assert 'fso.GetParentFolderName(snapshotAbsolute)' in resolver
    review = resolver.split('Case "review_required"')[1].split('Case "resolved"')[0]
    assert 'StageReplacementsFromParent = "PENDING_REVIEW"' in review
    assert 'PersistReplacementPayload' not in review
    assert 'ShowDoubleBookingReview' not in resolver
    assert 'If Not ConfirmAutomaticReplacementProposal(mode) Then' in resolver
    assert 'Case "already_resolved"' in resolver


def test_legacy_entry_points_do_not_call_mutations_or_save():
    routed = build_detached_h10_owned_routing()
    assert "ApplyValidatedDailyInputPayload" not in body(routed.action_module_source, "ApplyDailyInputPreview")
    assert "ResolveDailyReplacementsInPlace = False" in body(
        routed.replacement_module_source, "ResolveDailyReplacementsInPlace")
    assert "PersistReplacementPayload" not in body(
        routed.replacement_module_source, "ResolveDailyReplacementsInPlace")


def test_procedure_replacement_fails_on_source_drift():
    with pytest.raises(OwnedRoutingError):
        _replace_procedure("Option Explicit", "Missing", "")
    duplicate = "Public Function A() As Boolean\nEnd Function\n" * 2
    with pytest.raises(OwnedRoutingError):
        _replace_procedure(duplicate, "A", "")


def test_initial_route_consumes_real_mixed_change_and_patch_format():
    routed = build_detached_h10_owned_routing()
    initial = "\n".join(line for _, line in _procedure_lines(
        routed.action_module_source, "StageDailyInputAndLedgerOwned"))
    preflight, writes = initial.split("    Application.EnableEvents = False", 1)
    assert 'Case "CHANGE"' in preflight
    assert 'Case "PATCH"' in preflight
    assert "ValidateDailyChangePayload parts" in preflight
    assert "ValidatePatchTarget parts" in preflight
    assert "seenChanges.Exists(recordId)" in preflight
    assert 'If Not seenChanges.Exists(CStr(ws.Cells(row, 1).Value2)) Then GoTo Failed' in preflight
    assert "If target.CountLarge <> 1 Then GoTo Failed" in preflight
    assert "If seenPatches.Exists(targetKey) Then GoTo Failed" in preflight
    assert "ws.Unprotect" not in preflight
    assert 'If CStr(parts(0)) = "CHANGE" Then' in writes
    assert 'If CStr(parts(0)) = "PATCH" Then' in writes
    assert "ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True" in writes
    assert "If Not VerifyPatch(parts) Then GoTo Failed" in writes
    assert "StageDailyInputAndLedgerOwned = True" in writes
    assert "If unlocked Then ws.Protect" in writes
