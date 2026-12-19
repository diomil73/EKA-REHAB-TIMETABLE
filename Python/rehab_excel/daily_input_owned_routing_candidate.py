"""Detached H10 routing candidate: move real nested writers under one owner.

No installer, no gate change, no native or business-phase authorization.
The parent routes only in-memory mutation. A separate verified journal owner
must eventually enable and invoke these stages, own all durable boundaries,
and reconcile the resulting business state. Legacy entry points stay blocked.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from .daily_input_action_vba import DAILY_INPUT_MODULE_CODE
from .global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from .daily_input_owned_patch_stage_vba import OWNED_PATCH_STAGE_VBA
from .daily_input_owned_initial_stage_vba import OWNED_INITIAL_STAGE_VBA
from .daily_input_owned_replacement_stage_vba import OWNED_REPLACEMENT_STAGE_VBA


class OwnedRoutingError(RuntimeError):
    """Unexpected source drift; never produce a partially routed candidate."""


@dataclass(frozen=True)
class DetachedH10OwnedRouting:
    action_module_source: str
    replacement_module_source: str


def _replace_procedure(source: str, name: str, replacement: str) -> str:
    pattern = (
        rf"(?mi)^(?:Public|Private) (Sub|Function) {re.escape(name)}\b"
        r"[^\n]*\n[\s\S]*?^End \1[ \t]*$"
    )
    result, count = re.subn(pattern, lambda _: replacement.strip(), source)
    if count != 1:
        raise OwnedRoutingError("Canonical procedure missing or ambiguous: " + name)
    return result


_BLOCKED_APPLY = r'''Public Sub ApplyDailyInputPreview()
    MsgBox "Η εφαρμογή παραμένει κλειδωμένη μέχρι να επαληθευτεί ο μηχανισμός συναλλαγών.", _
           vbExclamation, "Ημερήσια κατάσταση"
End Sub'''

_PATCH_ROUTE = r'''Public Function ApplyValidatedDailyInputPayload(ByVal payloadPath As String) As Boolean
    If Not H10OwnedStageIsActive() Then Exit Function
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    ApplyValidatedDailyInputPayload = StageDailyInputPayloadOwned(payloadPath)
End Function'''

_PARENT_STAGES = r'''Private Function H10VerifiedCoordinatorInstalled() As Boolean
    ' Explicit second lock: no production transaction owner or trusted receipt yet.
    H10VerifiedCoordinatorInstalled = False
End Function

Public Function H10OwnedStageIsActive() As Boolean
    H10OwnedStageIsActive = ownedH10StageActive
End Function

Public Function H10OwnedServiceDateMatches(ByVal expectedServiceDate As String) As Boolean
    On Error GoTo Finish
    If Len(expectedServiceDate) <> 10 Then Exit Function
    H10OwnedServiceDateMatches = (OwnedLedgerDateKey( _
        ThisWorkbook.Worksheets("DAILY_INPUT").Range("B2").Value) = expectedServiceDate)
Finish:
End Function

Public Function StageH10InitialPayload(ByVal payloadPath As String) As Boolean
    If ownedH10StageActive Then Exit Function
    If Not H10VerifiedCoordinatorInstalled() Then Exit Function
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If ThisWorkbook.ReadOnly Then Exit Function
    On Error GoTo Finish
    ownedH10StageActive = True
    StageH10InitialPayload = StageDailyInputAndLedgerOwned(payloadPath)
Finish:
    ownedH10StageActive = False
End Function

Public Function StageH10OwnedReplacements( _
    ByVal stagedSnapshotPath As String, _
    ByVal payloadPath As String, ByVal responsePath As String, _
    ByVal expectedOperationId As String, ByVal expectedServiceDate As String, _
    ByVal expectedCheckpointSha As String, ByVal expectedPayloadSha As String) As String

    StageH10OwnedReplacements = "FAILED"
    If ownedH10StageActive Then Exit Function
    If Not H10VerifiedCoordinatorInstalled() Then Exit Function
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If ThisWorkbook.ReadOnly Then Exit Function
    On Error GoTo Finish
    ' Parent supplies a separately saved, verified projection snapshot.
    ' It must represent the initial phase and must not be the live workbook.
    If Not H10OwnedServiceDateMatches(expectedServiceDate) Then Exit Function
    ownedH10StageActive = True
    StageH10OwnedReplacements = StageReplacementsFromParent( _
        stagedSnapshotPath, payloadPath, responsePath, expectedOperationId, _
        expectedServiceDate, expectedCheckpointSha, expectedPayloadSha)
Finish:
    ownedH10StageActive = False
End Function'''

_BLOCKED_REPLACEMENTS = r'''Public Function ResolveDailyReplacementsInPlace() As Boolean
    ' The old standalone entry must never acquire a second transaction.
    ResolveDailyReplacementsInPlace = False
End Function'''

_REPLACEMENT_ROUTE = r'''Private Function PersistReplacementPayload(ByVal payloadPath As String, ByVal applyFinalPatches As Boolean) As Boolean
    Dim patchPath As String
    If Not H10OwnedStageIsActive() Then Exit Function
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If Not applyFinalPatches Then Exit Function
    If Not StageReplacementPayloadOwned(payloadPath, applyFinalPatches, patchPath) Then Exit Function
    If Len(patchPath) = 0 Then Exit Function
    If Not ApplyValidatedDailyInputPayload(patchPath) Then Exit Function
    ' Keep payload artifacts for the parent; no Save or local compensation.
    PersistReplacementPayload = True
End Function'''

_PARENT_REPLACEMENT_PREPARATION = r'''Public Function StageReplacementsFromParent( _
    ByVal stagedSnapshotPath As String, _
    ByVal payloadPath As String, ByVal responsePath As String, _
    ByVal expectedOperationId As String, ByVal expectedServiceDate As String, _
    ByVal expectedCheckpointSha As String, ByVal expectedPayloadSha As String) As String

    Dim responseText As String, mode As String
    Dim previousStatus As Variant

    StageReplacementsFromParent = "FAILED"
    If Not H10OwnedStageIsActive() Then Exit Function
    If Not DailyInputJournalApplyEnabled() Then Exit Function
    If ThisWorkbook.ReadOnly Then Exit Function
    previousStatus = Application.StatusBar
    On Error GoTo Finish

    ' The parent must have independently verified the CURRENT checkpoint and
    ' payload bytes, and authenticated the transition before invoking this
    ' locked route. JSON matching below is only a defensive identity check,
    ' not independent digest verification or an authorization source.
    ' Never invoke the legacy planner on a supplied file here.
    If Len(stagedSnapshotPath) = 0 Or Len(payloadPath) = 0 Or Len(responsePath) = 0 Then Exit Function
    Dim fso As Object, snapshotAbsolute As String, liveAbsolute As String
    Dim payloadAbsolute As String, responseAbsolute As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    snapshotAbsolute = fso.GetAbsolutePathName(stagedSnapshotPath)
    liveAbsolute = fso.GetAbsolutePathName(ThisWorkbook.FullName)
    payloadAbsolute = fso.GetAbsolutePathName(payloadPath)
    responseAbsolute = fso.GetAbsolutePathName(responsePath)
    If StrComp(snapshotAbsolute, liveAbsolute, vbTextCompare) = 0 Then Exit Function
    If StrComp(payloadAbsolute, responseAbsolute, vbTextCompare) = 0 Then Exit Function
    If LCase$(fso.GetExtensionName(snapshotAbsolute)) <> "xlsm" Then Exit Function
    If Not fso.FileExists(snapshotAbsolute) Then Exit Function
    If Not fso.FileExists(payloadAbsolute) Or Not fso.FileExists(responseAbsolute) Then Exit Function
    If StrComp(fso.GetParentFolderName(snapshotAbsolute), fso.GetParentFolderName(payloadAbsolute), vbTextCompare) <> 0 Then Exit Function
    If StrComp(fso.GetParentFolderName(snapshotAbsolute), fso.GetParentFolderName(responseAbsolute), vbTextCompare) <> 0 Then Exit Function
    If StrComp(snapshotAbsolute, payloadAbsolute, vbTextCompare) = 0 Then Exit Function
    If StrComp(snapshotAbsolute, responseAbsolute, vbTextCompare) = 0 Then Exit Function
    If Len(expectedOperationId) = 0 Or Len(expectedServiceDate) = 0 Then Exit Function
    If Len(expectedCheckpointSha) <> 64 Or Len(expectedPayloadSha) <> 64 Then Exit Function

    Application.StatusBar = "Έλεγχος αναπληρώσεων..."
    responseText = ReadUtf8Text(responseAbsolute)
    If InStr(1, responseText, Chr$(34) & "ok" & Chr$(34) & ": true", vbTextCompare) = 0 Then GoTo Finish
    If InStr(1, responseText, Chr$(34) & "parent_plan_only" & Chr$(34) & ": true", vbTextCompare) = 0 Then GoTo Finish
    If StrComp(JsonStringValue(responseText, "operation_id"), expectedOperationId, vbBinaryCompare) <> 0 Then GoTo Finish
    If StrComp(JsonStringValue(responseText, "date"), expectedServiceDate, vbBinaryCompare) <> 0 Then GoTo Finish
    If StrComp(JsonStringValue(responseText, "checkpoint_sha256"), expectedCheckpointSha, vbBinaryCompare) <> 0 Then GoTo Finish
    If StrComp(JsonStringValue(responseText, "payload_sha256"), expectedPayloadSha, vbBinaryCompare) <> 0 Then GoTo Finish

    If Not H10OwnedServiceDateMatches(expectedServiceDate) Then GoTo Finish
    mode = JsonStringValue(responseText, "mode")
    Select Case mode
        Case "already_resolved"
            StageReplacementsFromParent = "NO_REPLACEMENT_MUTATION"
        Case "review_required"
            ' Never open the legacy dialog which can persist a second operation.
            StageReplacementsFromParent = "PENDING_REVIEW"
        Case "resolved"
            If Not ConfirmAutomaticReplacementProposal(mode) Then
                StageReplacementsFromParent = "PENDING_REVIEW"
            ElseIf H10OwnedServiceDateMatches(expectedServiceDate) Then
                If PersistReplacementPayload(payloadAbsolute, True) Then _
                    StageReplacementsFromParent = "STAGED"
            End If
    End Select

Finish:
    Application.StatusBar = previousStatus
End Function'''


def build_detached_h10_owned_routing() -> DetachedH10OwnedRouting:
    """Replace legacy route bodies rather than leave competing writers reachable."""
    action = _replace_procedure(DAILY_INPUT_MODULE_CODE, "ApplyDailyInputPreview", _BLOCKED_APPLY)
    action = _replace_procedure(action, "ApplyValidatedDailyInputPayload", _PATCH_ROUTE)
    if action.count("Option Explicit") != 1 or "ownedH10StageActive" in DAILY_INPUT_MODULE_CODE:
        raise OwnedRoutingError("Unexpected action module declarations")
    action = action.replace("Option Explicit", "Option Explicit\n\nPrivate ownedH10StageActive As Boolean", 1)
    action = action.rstrip() + "\n\n" + OWNED_PATCH_STAGE_VBA + "\n" + OWNED_INITIAL_STAGE_VBA + "\n" + _PARENT_STAGES + "\n"
    replacement = _replace_procedure(GLOBAL_REPLACEMENT_MODULE_CODE, "ResolveDailyReplacementsInPlace", _BLOCKED_REPLACEMENTS)
    replacement = _replace_procedure(replacement, "PersistReplacementPayload", _REPLACEMENT_ROUTE)
    replacement = replacement.rstrip() + "\n\n" + OWNED_REPLACEMENT_STAGE_VBA + "\n" + _PARENT_REPLACEMENT_PREPARATION + "\n"
    return DetachedH10OwnedRouting(action, replacement)
