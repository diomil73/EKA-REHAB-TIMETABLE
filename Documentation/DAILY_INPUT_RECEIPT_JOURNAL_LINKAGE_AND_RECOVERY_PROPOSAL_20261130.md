# DAILY_INPUT Receipt-to-Journal Linkage and Crash-Recovery Proposal
Date: 2026-11-30
Status: DESIGN PROPOSAL ONLY — NOT IMPLEMENTED, NOT AUTHORIZING

## 1. Purpose and decision boundary

This proposal closes the design gap between a structurally validated receipt bundle and the durable DAILY_INPUT operation journal. It defines how one exact complete evidence bundle should be bound to one exact journal revision, and how recovery should classify interrupted publication without guessing.

No journal schema, VBA, workbook, receipt writer, storage service, signer, or Apply/Restore path is changed by this proposal. No production trust decision is made. The existing `DailyInputJournalApplyEnabled() = False` remains mandatory.

## 2. Verified current repository state

Inspected at branch code/test baseline `b57d36f04e30579cc7464d3490eea7a56f10e7af` and documentation/current branch HEAD `b15c5cc037005f365e791756eacaa688dac81e10`:

- `daily_input_transaction_receipt.py::validate_transition_receipt_bundle()` derives the exact required evidence tuple from `required_evidence_for_transition(previous, candidate)`. It requires one receipt per kind in policy order, unique receipt IDs and artifact locators, exact operation/revision binding, predecessor-digest chaining and exact evidence-artifact byte hashes.
- For `PENDING_OPERATOR_DECISION -> REPLACEMENTS_RESOLVED`, the bundle order is `OPERATOR_RESOLUTION` then `REPLACEMENTS_REOPEN`.
- Receipt bundle validation is structural only. The caller-supplied verifier registry is not authenticated. The phase attestation boundary still denies every claim; no verifier kind is IMPLEMENTED for positive authorization.
- `daily_input_journal.py` has a five-column row: OperationID, Revision, Phase, PayloadSHA256, Payload. Its canonical payload contains operation/source/date/phase/revision/failure/operator-resolution/rollback fields, but no receipt-bundle locator or digest.
- `daily_input_journal_sheet.py::append_native_operation_revision()` stages one validated row in memory and deliberately does not save. Its contract expects a larger rollback-aware transaction and independent Save/Close/Reopen verification.
- `daily_input_journal_vba.py` currently persists only PREPARED and independently reopens it. `DailyInputJournalApplyEnabled()` remains False.
- `prepare_daily_input_journal_transition.py` emits `TRANSITION_PROPOSAL_ONLY`, the required evidence kinds and a proposed five-field row. It does not accept receipts or write a phase.
- No durable receipt-bundle store, bundle-to-journal pointer, phase receipt orchestrator, or crash-recovery executor was found in the inspected repository path.

The receipt bundle validator therefore proves structural completeness of an input bundle, not that the journal committed that exact bundle.

## 3. Required invariants

1. A journal revision is not considered evidence-complete unless it identifies exactly one immutable receipt bundle.
2. The bundle identifies the exact operation ID, original source hash, service date, target revision and target phase.
3. The bundle contains exactly the ordered EvidenceKinds derived from the legal transition. No caller-supplied reduced list is accepted.
4. Every receipt is bound to the exact report/artifact bytes and the previous receipt digest. Every bundle is bound to the previous committed bundle/receipt-chain tip.
5. The journal pointer identifies both the bundle's relative locator and its SHA-256 digest. A locator without a digest, or a digest without a durable retrievable locator, is insufficient for recovery.
6. Evidence, reports, receipts, bundle manifests and journal history are append-only. No overwrite or deletion of prior committed evidence.
7. Save success is not commit proof. Commit proof requires a separate close/reopen readback of the complete journal prefix, exact new row, bundle manifest, all receipts, attestations and evidence bytes.
8. An ambiguous state blocks all later phases and all new operations. Never infer success from a partial artifact pair.
9. SHA-256 and a journal checksum establish consistency/integrity only. They do not authenticate the operator, verifier, signer, or workbook writer.
10. No receipt or journal pointer can make an untrusted `INDETERMINATE` report into `VERIFIED`.

## 4. Proposed bundle manifest

Introduce a canonical immutable bundle manifest, separate from the individual receipt files. Proposed fields:

| Field | Purpose |
|---|---|
| schema | Fixed version, e.g. `diomil-receipt-bundle-v1` |
| bundle_id | Unique immutable identifier |
| operation_id | Exact operation identity |
| operation_source_sha256 | Original operation source identity |
| service_date | Exact service date |
| journal_revision | Candidate revision |
| journal_phase | Candidate phase |
| previous_bundle_sha256 | Exact prior committed bundle digest; null only for first PREPARED bundle |
| first_previous_receipt_sha256 | Receipt-chain tip from previous bundle; null only for first receipt ever |
| receipts | Ordered entries containing evidence kind, receipt ID, relative receipt locator and receipt SHA-256 |
| bundle_sha256 | SHA-256 of canonical manifest excluding this field |

**Required receipt-v2 linkage (not present in the current receipt codec):** each success receipt must additionally bind the exact phase-report locator and `report_sha256`, plus the exact attestation-claim locator and attestation-file SHA-256. The phase report already binds evidence locator/hash, operation/revision, verifier contract and inspected scope; the attestation claim binds the exact report digest and verifier-build claim. The receipt validator must reopen and cross-check report -> evidence and attestation -> report, not trust free-standing verifier labels. This may be represented as new strict receipt-v2 fields or a manifest entry, but it must be covered by the immutable receipt/bundle digest and cannot be optional for positive authorization. Current `DailyInputTransactionReceipt` v1 has no phase-report or attestation locator/digest fields.

The manifest must not copy mutable display data or patient names. Receipt entries remain ordered exactly as derived from the transition contract. Each receipt continues to bind its own evidence artifact and predecessor receipt digest, and the new report/attestation references must be exact and root-confined.

The bundle digest is computed over canonical UTF-8 JSON with deterministic key order and separators. The exact canonical bytes are stored and re-read. Bundle locator is relative to a configured evidence root and must reject traversal, symlink escape and path collision.


## 4.1 Genesis bundle for PREPARED revision 0

The first PREPARED revision is a special genesis case, not an ordinary phase transition. The existing `validate_transition_receipt_bundle()` requires both a previous operation and a legal non-PREPARED transition, so it cannot validate the initial PREPARED_SNAPSHOT receipt bundle. The phase-report validator already has a distinct PREPARED rule: revision 0 requires exactly PREPARED_SNAPSHOT and no previous operation.

Before any future write path, define a dedicated `validate_prepared_receipt_bundle()` (or an explicitly typed genesis mode) that:
- accepts only PREPARED revision 0 with no previous operation;
- requires exactly one PREPARED_SNAPSHOT receipt and its exact report/attestation references;
- requires `previous_receipt_sha256 = null` and `previous_bundle_sha256 = null`;
- verifies the exact saved workbook snapshot, PREPARED report, trusted attestation, receipt and bundle manifest bytes;
- ensures the journal's initial PREPARED row points to this exact bundle before any business mutation.

Do not fake a previous operation or pass PREPARED through the ordinary transition validator. The current PREPARED VBA bridge does not create or link this bundle, and the current trust boundary would deny the attestation. Therefore the operational sequence remains blocked before first business mutation.

## 5. Journal linkage options

### Option A — extend the journal payload (recommended for design review; not approved)

Keep the physical five-column worksheet layout, but version the canonical payload schema and add:
- `receipt_bundle_locator`
- `receipt_bundle_sha256`
- `previous_bundle_sha256` (or derive and verify it against the previous journal row's bundle pointer)

The existing PayloadSHA256 then covers the bundle pointer as part of the complete operation row. This avoids a separate index being the sole authority and gives each journal revision a direct, independently read-back pointer to one exact bundle.

This still requires coordinated updates to the Python journal codec, row decoder, worksheet reader/stager, PREPARED VBA bridge, proposal tool, native readback diagnostics and all tests. It is a journal schema change, even if the worksheet header count remains five.

### Option B — separate protected append-only receipt index

A separate store may hold bundle records, but the journal must still point to the exact index record/bundle digest, or a separately authenticated append-only index must provide an equally strong and independently verified pointer. A sidecar whose only relationship is matching operation ID/revision is insufficient: it can be orphaned, duplicated or substituted without the journal identifying the committed bytes.

This option adds a second persistence system, protection/ACL, retention, recovery and consistency rules. It should not be selected merely to avoid updating the journal codec.

### Decision

No option is selected in this checkpoint. Option A is the simpler candidate for a future design review because the journal itself would identify the bundle. Before implementation, confirm whether the physical five-column layout is a fixed compatibility requirement and define how old payloads are read.

## 6. Legacy-history and migration boundary

Do not rewrite or retroactively bless existing journal rows. Existing five-field payloads without bundle pointers remain legacy history and can be structurally decoded under an explicit legacy schema.

A new bundle-linked schema must have an explicit version marker. Unknown versions fail closed. No decoder may silently treat a legacy row as if it had a verified receipt bundle.

Safest migration boundary for review: preserve all existing history read-only and begin bundle-linked revisions only at a separately identified new operation boundary after the previous operation is terminal and all applicable recovery checks pass. An incomplete legacy operation cannot be bypassed by starting a new operation. If a business requirement demands continuing an in-flight legacy operation, that requires a separately designed, independently verified migration/bridge record; do not improvise one.

PREPARED revision 0 is not exempt. It must bind the exact PREPARED_SNAPSHOT bundle before any business mutation. The current PREPARED VBA writer does not create or bind such a bundle, so the complete v2 lifecycle cannot be enabled by implementing only later phase rows.

## 7. Proposed persistence protocol

All steps below are future design requirements, not an enabled workflow:

1. Read-only preflight captures the exact current workbook hash, complete journal prefix, previous operation and previous bundle pointer.
2. Derive the legal next operation and the full ordered evidence obligations internally.
3. Produce and retain immutable evidence artifacts. Recheck exact bytes and root containment.
4. Run each required independent verifier over the exact saved bytes. Reopen/close requirements are phase-specific.
5. Validate every phase report with `validate_phase_verifier_report()` and then authenticate its exact report digest using `require_trusted_verifier_attestation()` backed by a future independent trust provider. The trust provider must authenticate verifier build, report digest, evidence digest, operation/revision and signer authority. The current function always denies, so the current workflow stops here.
6. Only after both report-contract validation and trusted attestation succeed may a receipt-v2 be created. It must bind the report locator/digest and attestation-claim locator/digest, and cross-check that report evidence locator/hash equals the receipt evidence locator/hash. Preserve the existing success-only receipt invariant.
7. Create the canonical ordered bundle manifest, bind its previous-bundle/receipt-chain predecessor, write it exclusively, flush, close, reopen and verify its exact digest and every referenced receipt/artifact.
8. Construct the candidate journal payload containing the bundle locator and digest. Validate the entire prior journal plus the exact candidate transition in memory.
9. VBA remains the only operational XLSM journal writer. It stages exactly one row, saves once, closes the writer and does not report success merely because Save returned.
10. An independent second Excel instance opens the saved XLSM read-only. It verifies the complete journal prefix, exact appended row, bundle pointer, manifest digest, ordered receipts, trusted attestations, evidence bytes and source identity.
11. Only after every check succeeds may a future transaction controller consider the revision committed. The current repository has no such controller and no Apply authorization.

Evidence and bundle publication must be exclusive and immutable. A failed or partial output is retained for diagnosis; never overwrite it to make a retry pass. A retry may reuse only a complete, exact, revalidated immutable bundle that is not already linked to a different journal row.

## 8. Crash-state transition table

| Crash/observed state | Recovery classification | Safe response |
|---|---|---|
| Evidence artifact exists; no phase report | PRE-RECEIPT / INCOMPLETE | Keep operation at previous journal revision. Preserve artifact. Re-run only the missing verifier after confirming exact source, operation, and artifact bytes. No receipt or journal append. |
| Report exists; no trusted attestation | UNTRUSTED REPORT | Preserve report. Do not create a success receipt. Current attestation function always denies. Stop before journal mutation. |
| Attestation/report exists; one or more receipts absent | INCOMPLETE RECEIPT SET | Preserve all existing files. Complete only after trusted verifier acceptance is actually available; require exact ordered obligation set. |
| All receipts exist; bundle manifest absent | ORPHAN RECEIPTS | Validate every receipt and predecessor. Do not assume committed. A manifest may be constructed only if the entire bundle is exact, unique and trusted; otherwise stop. |
| Bundle manifest exists; journal still equals exact prior prefix | PREPARED BUNDLE / NOT COMMITTED | Reopen and revalidate the bundle, its predecessor and all artifacts. It may be reused for an idempotent retry only if no competing bundle exists and the prior prefix is byte-identical. Do not create a different bundle for the same revision. |
| Bundle file is partial, malformed or digest-mismatched; journal still at prior prefix | CORRUPT ORPHAN | Preserve it. Do not overwrite or delete. A new uniquely named candidate is permissible only after confirming no valid competing bundle and documenting the orphan; otherwise manual review. |
| Save returned; readback not completed | COMMIT STATUS UNKNOWN | Close writer. Reopen the exact workbook read-only. If exact prior prefix remains, classify as not committed. If exactly one new row exists and its bundle pointer and full evidence chain validate, classify as committed. Any partial, duplicate or divergent history is SAFETY STOP. |
| Journal row exists and pointer resolves to a valid exact bundle | LINKED CANDIDATE | Verify full journal history, bundle chain, receipts, attestations and evidence. Only a complete independent readback can classify the revision committed. |
| Journal row exists but bundle/receipt/report/evidence is missing or changed | BROKEN COMMITTED POINTER | Block all later phases and new operations. Never delete or rewrite the journal row. Recover only the exact original bytes from a trusted retained copy matching the committed digest; otherwise escalate to controlled manual incident recovery. |
| Two bundles claim the same operation/revision, but journal points to one exact digest | ONE LINKED, ONE ORPHAN | Treat only the journal-linked digest as candidate; preserve the other as an orphan and audit it. No silent substitution. |
| Two competing bundles exist and journal has no pointer or pointer is ambiguous | AMBIGUOUS | SAFETY STOP. No automatic choice, append or cleanup. |
| Journal prefix checksum/history fails or a revision is partial/duplicated | JOURNAL CORRUPTION | SAFETY STOP. Do not append, clear rows or infer last good phase without a separate recovery audit. |
| Bundle is structurally valid but attestation is missing, expired, revoked or untrusted | NOT AUTHENTICATED | No success receipt / no journal commit. Structural integrity is not authorization. |
| Terminal COMPLETE/ROLLED_BACK row points to missing evidence | TERMINAL AUDIT FAILURE | Do not start a new operation or report success. Preserve history and evidence; require controlled recovery review. |

## 9. Idempotency and uniqueness rules

- Operation ID is never reused.
- One operation revision/phase can have at most one committed bundle digest.
- A retry after a confirmed no-append state must use the exact same complete bundle if it already exists and validates. It must not mint a different receipt chain for the same candidate revision.
- Receipt IDs, artifact locators and bundle IDs are unique. Content-addressed names are preferable for immutable bundle manifests, but file publication must still be exclusive and must never overwrite.
- A journal row with a bundle pointer is the sole commit reference. Unlinked files are orphans, not committed phases.
- The previous bundle pointer and previous receipt-chain tip must agree. Any disagreement fails closed.
- Do not use filesystem modification time as proof of order or commit.

## 10. Required implementation/test sequence after approval

1. Freeze a versioned journal payload schema and strict legacy decoder; add pure codec tests only.
2. Define receipt-v2 report/attestation pointers and a dedicated PREPARED genesis-bundle validator; add tests for exact PREPARED_SNAPSHOT-only evidence, null predecessor and no fake prior operation.
3. Add bundle-manifest codec and tests for canonical digest, schema, path confinement, ordered receipt/report/attestation references and predecessor binding.
4. Add a pure journal-to-bundle validator. It must read the entire journal and prove exactly one valid bundle pointer per new-schema revision.
5. Add synthetic crash-state classification tests for every row in §8. Tests must prove no automatic delete/overwrite and no false success.
6. Add a disposable-only persistence simulator for evidence/receipt/manifest/journal ordering and interrupted writes. No real XLSM.
7. Update PREPARED revision 0 design and VBA bridge so the initial snapshot bundle is durably linked before business mutation. This requires a separate VBA review and PC/native test plan.
8. Only after the trust-provider administrator decisions are resolved, design the actual receipt publisher and verifier-attestation integration.
9. Only after pure tests, synthetic persistence tests, native Excel disposable Save/Close/ReadOnly-Reopen tests and explicit operational review may a future Apply controller be considered. Gate 2 remains separately controlled.

## 11. Explicit blockers and decisions

Administrator/deployment decisions remain separate from this storage design:
- trust root and key custody;
- verifier build/release approval and external pinning;
- separation of operator, verifier and signer roles;
- trusted clock, expiry, revocation, rotation, replay and offline policy;
- Windows deployment permissions, audit and evidence retention;
- patient-data minimization and retention period.

Additional journal design approval is required for:
- whether Option A's journal payload extension is acceptable while retaining the five physical columns;
- the explicit legacy-history and new-operation migration boundary;
- the evidence-root storage location, ACLs, backup and recovery owner;
- retention and manual incident-recovery authority.

No keys have been generated, no trust provider selected, no journal schema changed, no receipt store created, no VBA changed, and no transaction writer enabled.

## 12. Current acceptance statement

This proposal is a read-only architecture deliverable. It does not implement receipt persistence, journal linkage, crash recovery, trusted verifier attestation, native Excel positive verification, Apply/Restore, or Gate 2. Current code remains non-authorizing. The current exact branch HEAD and CI must be checked separately after this documentation commit.


## 13. Review addendum — genesis and report/attestation binding gaps

A second source-level review found two items that must be explicit before implementation:

1. **PREPARED genesis is not covered by the ordinary bundle validator.** The current bundle function requires a previous operation and calls the non-PREPARED transition policy. The report contract separately permits PREPARED revision 0 with no previous operation and exactly PREPARED_SNAPSHOT. A dedicated genesis bundle validator is therefore required; do not emulate a previous operation.
2. **Receipt v1 does not bind the phase report or attestation artifact.** Current receipt fields include verifier labels and the evidence artifact digest, but no phase-report digest/locator or attestation digest/locator. The phase report contains the inspected scope and evidence digest; the attestation claim is intended to authenticate the exact report digest. Future success receipt v2 must bind both and cross-check the full chain: receipt -> report -> evidence, and attestation -> exact report. The current `validate_transition_receipt_bundle()` does not call `validate_phase_verifier_report()` or `require_trusted_verifier_attestation()`; this is intentional structural-only behavior, not a positive acceptance path.
3. **No positive receipt can be produced today.** `validate_phase_verifier_report()` rejects REPORT_ADAPTER_ONLY and NOT_IMPLEMENTED contracts; `require_trusted_verifier_attestation()` always denies. OPERATOR_RESOLUTION report remains INDETERMINATE. This proposal must not be used to bypass either boundary.

These findings are design clarifications only. No code/schema/tests/VBA/workbook were changed. They are added to the implementation sequence and acceptance criteria above.
