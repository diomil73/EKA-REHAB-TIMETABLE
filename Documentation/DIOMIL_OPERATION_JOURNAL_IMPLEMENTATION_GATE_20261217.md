# DIOMIL | Contract εφαρμογής Operation-Level & Journal (17-12-2026)

## Verified baseline

- Branch `work/afternoon-medical-scope-20261115`; user-reported Git HEAD `22f22ea184ba4c0781f95e5b407336a7ff5996ee`, push GREEN.
- Four code fixes consolidated with 36 focused tests; native replacement rollback GREEN on disposable workbook.
- `DailyInputJournalApplyEnabled()` remains `False`; production Apply remains locked.
- Full-operation rollback and full Journal lifecycle have **not** passed native acceptance.

## Evidence from uploaded active source (81,234 bytes)

1. `daily_input_operation.py` defines PREPARED -> INPUT_AND_LEDGER_COMMITTED -> PROJECTIONS_VERIFIED -> [PENDING_OPERATOR_DECISION] -> REPLACEMENTS_RESOLVED -> APPLIED_ARCHIVE_VERIFIED -> COMPLETE, plus FAILED -> ROLLED_BACK. Only COMPLETE permits success.
2. `daily_input_journal_vba.py` currently persists **only PREPARED**, with independent native readback. It does not persist the remaining transitions.
3. `daily_input_action_vba.py` has nested patch saves and an outer whole-workbook SaveCopyAs snapshot. Its outer incomplete path preserves evidence but does not independently verify rollback.
4. `global_replacement_action_vba.py` has a separately nested save/recovery boundary. Native replacement rollback was confirmed GREEN for the tested synthetic case, not for the outer operation.
5. The workbooks and VBA running on a real hospital installation were not read or opened for this document.

## Non-negotiable contract before enabling Apply

**Commit phases**

- Before any mutation, persist PREPARED with unique operation ID, original source hash, service date, expected payload hash, and source fingerprint. Reject duplicate or conflicting operation IDs.
- Verify original source and existing journal prefix before each durable transition; every transition has a strictly increasing revision and must be append-only.
- INPUT_AND_LEDGER_COMMITTED requires post-save independent evidence for BOTH input and ledger; not merely VBA return True.
- PROJECTIONS_VERIFIED requires independent readback of MASTER, therapist views, and any relevant specialty projections after save/close/reopen, not only UI refresh.
- PENDING_OPERATOR_DECISION must never be treated as completed or trigger recursive Apply. Decline/close/cancel remains pending or transitions to FAILED with retained evidence.
- REPLACEMENTS_RESOLVED requires independently verified replacement facts, suspension rows, decisions and projections; include explicit zero-replacement path.
- APPLIED_ARCHIVE_VERIFIED requires native post-save independent verification of archive or finalization state, with source consistency and no unverified late writes.
- COMPLETE may be recorded only after all required phases and independent verifiers succeed. The UI can display success only after durable COMPLETE readback.

**Recovery**

- Keep full-operation snapshot, payload, response, operation ID and all diagnostic/verifier receipts until verified COMPLETE or ROLLED_BACK.
- On error, append FAILED with concrete failure code and evidence. Never claim restored state from a copy-back or a successful Save alone.
- Recover affected workbook state from the full-operation snapshot under explicit ownership; do not allow nested rollback to destroy outer recovery evidence.
- Verify recovery after independent read-only reopen: data, formulas, rich text/styles, ledger, replacement facts, suspensions, projections, journal consistency and archive markers.
- Append ROLLED_BACK only when independent verifier attests full rollback and consistency; else keep FAILED and block further operations for administrative recovery.
- Handle hard failures between any two steps (after save, before journal append; after journal append, before verifier; pending operator dialog; after finalization) via deterministic replay or fail-closed unresolved state.

## Suggested implementation sequence (source-first, no production workbook)

1. Implement pure phase receipt and verifier contracts using the existing immutable state machine. Add negative tests for skipped phases, stale source, altered receipt, duplicate replay, failed partial rollback, and incomplete operator decision.
2. Add append-only phase journal persistence beyond PREPARED on disposable synthetic workbook; verify exact row shape, revisions, digest chain, protection, veryHidden state, independent saved bytes and native readback.
3. Make ONE outer operation orchestrator own durable saves and full recovery. Inner patch and replacement adapters must expose preflight/apply/readback results without independently proclaiming overall success or discarding outer recovery evidence.
4. Implement independent readback verifiers for input+ledger, projections, replacement facts, archive and full rollback. The verifier must not be a self-attestation by the code that performed the write.
5. Run one consolidated synthetic native acceptance suite with injected failures at each phase, plus interrupted/replayed and no-replacement/pending-decision paths. Keep all failure artifacts.
6. Only after every acceptance is GREEN, separately review production-demo integration and authorization for enablement. Do not flip the gate as part of this phase.

## Explicit acceptance gates

| Gate | Current status | Acceptance criterion |
| --- | --- | --- |
| Source fixes & Git sync | GREEN (user output) | Commit `22f22ea...`, pushed |
| Replacement-only native rollback | GREEN (user output) | Original formulas, facts and suspensions after reopen |
| Full operation rollback | NOT_TESTED | Independent full-workbook recovery proof after injected failures |
| Journal transitions | NOT_IMPLEMENTED in inspected five-module snapshot | All phases persisted and independently read back |
| Full lifecycle native acceptance | NOT_TESTED | Complete/pending/failed/replay cases, no false success |
| Apply enablement | LOCKED | Never changed by a diagnostics/implementation script |

## Boundaries

This is a technical implementation contract, **not** an acceptance certificate. It uses uploaded source snapshot and the latest user-reported Git/native results; it does not assert inspection of commit `22f22ea...` from remote. No workbooks were accessed and no Git files were changed to create this document.
