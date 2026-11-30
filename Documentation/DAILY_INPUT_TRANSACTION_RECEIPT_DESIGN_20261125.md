# DAILY_INPUT Transaction Receipt System — Design Contract
Date: 2026-11-25
Status: DESIGN ONLY — NOT IMPLEMENTED, NOT AUTHORIZING, NOT OPERATIONAL

## 1. Purpose

Define the durable evidence envelope needed to bind one DAILY_INPUT journal revision to the exact operation and source workbook; exact phase and journal revision; saved workbook/evidence artifact actually reopened; independent verifier; verifier result and evidence digest; and prior receipt in the same operation chain.

This document does not enable Apply, Restore, Replacement, Amendment, CloseDay or Gate 2. It does not claim that any receipt exists.

## 2. Existing source contracts to preserve

- Journal remains append-only: OperationID, Revision, Phase, PayloadSHA256, Payload.
- Journal payload binds operation_id, source_sha256, service_date, phase, revision, failure_code, failure_detail, operator_resolution and rollback_verified.
- Pure operation state machine remains authority for legal phase transitions.
- PREPARED native VBA bridge is diagnostic-only. DailyInputJournalApplyEnabled() remains False.
- Phase evidence policy is a list of obligations, not evidence or authorization.
- Full rollback auditor is read-only and requires prepared-snapshot digest to be bound by a separately verified durable receipt.
- SHA-256 detects changes; it does not prove who created evidence or that a verifier was trustworthy.

## 3. Proposed v1 receipt envelope

Canonical UTF-8 JSON with exactly these fields:

| Field | Requirement |
|---|---|
| schema | Fixed: diomil-transaction-receipt-v1 |
| receipt_id | Unique, non-empty identifier |
| operation_id | Exact DAILY_INPUT operation ID |
| source_workbook_sha256 | 64 lowercase hex; equals journal source_sha256 |
| service_date | Exact operation service date |
| journal_revision | Non-negative integer matching target journal revision |
| journal_phase | Exact phase enum value for that revision |
| evidence_kind | Exact EvidenceKind required for the phase |
| evidence_artifact | Relative operation-scoped locator; absolute paths and traversal forbidden |
| evidence_sha256 | SHA-256 of exact saved evidence artifact bytes |
| verifier_id | Stable independent verifier implementation identifier |
| verifier_version | Immutable verifier build/version |
| verification_method | Enumerated method; native Excel reopen for workbook evidence |
| verification_result | Fixed VERIFIED; failures produce diagnostic, never success receipt |
| verified_at_utc | RFC3339 UTC timestamp |
| previous_receipt_sha256 | Previous receipt digest; null only for PREPARED |
| receipt_sha256 | SHA-256 of canonical JSON excluding this field |

No caller-supplied Boolean can satisfy a proof obligation. No receipt may refer to a workbook path alone: exact bytes must be hashed. No absolute local path is stored; locator is relative to a controlled evidence root.

## 4. Binding and validation rules

1. Receipt operation_id, source hash, service date, journal revision and phase must match the independently decoded append-only journal row.
2. evidence_kind must be one of required_evidence_for_transition(previous, candidate).
3. Evidence artifact must exist under configured evidence root, resolve without path traversal or symlink escape, and hash to evidence_sha256.
4. Workbook evidence must be produced by an independent native Excel read-only reopen verifier over saved bytes. A Python model, in-memory workbook object, VBA return value or caller assertion is insufficient.
5. Verifier identity/version must be pinned by application build manifest. A caller-supplied string is not verifier authentication.
6. Receipt chain ordering must match journal revision ordering. No phase skips or cross-operation/source links.
7. PREPARED snapshot evidence must be captured before first business mutation and bound to PREPARED revision.
8. COMPLETE requires full-workbook final native reopen evidence. ROLLED_BACK requires strict full-workbook rollback audit plus independent native reopen and a receipt binding exact PREPARED snapshot digest.
9. Receipt digest is an integrity checksum, not a signature. It cannot independently prove origin or authenticity.
10. No phase may be appended as verified until receipt and all required evidence artifacts have been independently checked and durably retained.

## 5. Trust boundary — unresolved technical prerequisite

The repository has no demonstrated trusted signing/attestation mechanism for receipts. JSON plus SHA-256 chain is tamper-evident only if storage is trusted; a party able to rewrite both receipt and digest can forge it.

Therefore v1 must remain non-authorizing until a protected local signing key, OS-backed signing/attestation facility, or independently controlled receipt service is designed and tested. Do not invent a secret, embed a key in VBA/Python source, or treat Git commit identity as a runtime transaction signer. User/administrator decision is required only when choosing production trust root and key custody. Until then, implement and test structural receipt validation only.

## 6. Required independent verifier registry

A verifier registry must map each EvidenceKind to one pinned verifier and strict output schema:
- INPUT_AND_LEDGER_REOPEN: native reopen of DAILY_INPUT and authoritative ledger.
- PROJECTIONS_REOPEN: native reopen of MASTER_SCHEDULE and all affected therapist projections.
- PENDING_DECISION_INVENTORY: native reopen of pending replacement inventory.
- REPLACEMENTS_REOPEN: native reopen of replacement facts and suspensions.
- OPERATOR_RESOLUTION: independent verification of operator decision and operation linkage.
- APPLIED_ARCHIVE_REOPEN: native reopen of applied archive.
- FINAL_WORKBOOK_REOPEN: native reopen of final saved workbook and required invariants.
- FAILURE_DIAGNOSTIC: durable operation-bound failure diagnostic.
- FULL_WORKBOOK_ROLLBACK: strict package audit plus native reopen of restored workbook and PREPARED snapshot identity.

A verifier must return a structured report derived from inspected bytes. It must not accept caller-provided verified=true.

## 7. Persistence order and crash recovery

For each phase:
1. Capture and retain required immutable evidence artifacts.
2. Close writer and reopen exact saved bytes using designated independent verifier.
3. Validate verifier output, operation/source identity, artifact hashes and phase requirements.
4. Create canonical receipt and validate schema, digest and chain.
5. Persist receipt durably.
6. Append journal phase revision.
7. Reopen and verify full append-only journal history.
8. Retain artifacts until COMPLETE or verified ROLLED_BACK, plus configured audit-retention period.

Crash recovery must distinguish: evidence exists but receipt absent; receipt exists but journal append absent; journal append exists but readback incomplete; journal points to phase but evidence is missing/changed. Every ambiguous state fails closed. Recovery must be idempotent and never infer success from an incomplete pair.

## 8. Rollback receipt specifics

Rollback chain must bind PREPARED snapshot relative locator and exact SHA-256; source hash and operation ID; failure diagnostic and failed journal revision; restored workbook exact SHA-256; strict non-journal package comparison; journal prefix and terminal ROLLED_BACK revision; independent native Excel reopen report; verifier build identity and verification time.

Existing full rollback auditor remains read-only. A separate rollback executor restores bytes; auditor independently verifies them. Executor cannot self-certify success.

## 9. Minimum tests before any native positive transaction

- Canonical JSON determinism and digest verification.
- Reject missing, extra, mistyped and malformed fields.
- Reject invalid hashes, timestamps, phase/evidence mismatch and path traversal.
- Reject operation/source/service-date/revision drift against journal.
- Reject chain gaps, duplicate IDs, reordered receipts and changed prior digest.
- Reject evidence artifact byte changes after receipt creation.
- Reject caller-supplied success flags and unknown verifier IDs/versions.
- Reject unsigned receipts at any authorization boundary.
- Simulate every crash window in section 7 and verify fail-closed idempotent recovery.
- Verify receipt module changes no workbook and enables no Gate 2.

Initial tests use fictional synthetic artifacts. Native Excel tests use disposable synthetic XLSM copies. Original CC remains untouched.

## 10. Explicit non-goals

The new Python module implements only structural receipt encoding/decoding, operation/evidence/verifier-label binding, and evidence-file byte/path verification. It does not authenticate receipt origin. This receipt design does not implement transaction orchestrator, native phase verifiers, rollback executor, VBA hooks, UI controls or operational Apply/Restore. It does not prove positive transactions. Statistics, dashboards and management analytics remain outside first practice DEMO critical path.

## 11. Current readiness

- Journal codec: implemented as pure append-only codec.
- Lifecycle state model: implemented as pure model.
- PREPARED native bridge and report adapter: implemented as a read-only diagnostic/report producer; not a trusted attestation and not authorizing.
- Independent phase verifiers: PREPARED has a report-producing adapter but remains REPORT_ADAPTER_ONLY pending trusted attestation; the other nine evidence kinds remain NOT_IMPLEMENTED.
- Structural receipt codec/validator: implemented in daily_input_transaction_receipt.py with synthetic tests added; tests not yet executed in this session.
- Trusted receipt writer/authenticator: not implemented.
- Trusted signing/attestation root: not selected or implemented.
- Phase orchestrator: not implemented.
- Full rollback executor: not proven.
- Gate 2: remains closed.
## Addendum — PREPARED snapshot evidence is distinct

The initial PREPARED revision (revision 0) must carry EvidenceKind.PREPARED_SNAPSHOT = prepared_snapshot_native_readback. FAILURE_DIAGNOSTIC is reserved for the FAILED phase and is not valid PREPARED evidence. PREPARED_SNAPSHOT is not valid for any later revision. The structural receipt codec enforces this phase/revision distinction. An existing PREPARED native readback diagnostic is documented in the continuity guide §4.144, but it is not yet adapted to emit this phase-verifier report and receipt chain. Trusted attestation remains unimplemented.

## 10. Phase-verifier contract registry and report envelope — contract only, no verifier implementation — 25/11/2026

Added:
- Python/rehab_excel/daily_input_phase_verifier_contract.py
- Tests/test_daily_input_phase_verifier_contract.py

The new module defines one immutable contract for each EvidenceKind and a strict canonical JSON report envelope. Contracts name the verifier ID, contract version, verification method, exact inspection scope, and whether native Excel reopen, package audit, and PREPARED snapshot binding are required. The report binds operation ID, source workbook SHA-256, service date, journal revision/phase, evidence kind, verifier contract identity, method, result, relative artifact locator/hash, inspected scope, native Excel version where applicable, package audit digest where required, PREPARED snapshot digest where required, UTC timestamp and report digest. For PREPARED_SNAPSHOT, the report must include prepared_snapshot_sha256 and it must equal the exact evidence artifact SHA-256; FULL_WORKBOOK_ROLLBACK must separately bind the original PREPARED snapshot digest and the restored-workbook/package-audit evidence.

Evidence mapping follows this document's §6:
- PREPARED_SNAPSHOT: saved workbook bytes, PREPARED snapshot identity and PREPARED journal revision.
- INPUT_AND_LEDGER_REOPEN: DAILY_INPUT plus authoritative ledger.
- PROJECTIONS_REOPEN: MASTER_SCHEDULE plus affected therapist projections and source linkage.
- PENDING_DECISION_INVENTORY: pending replacement inventory.
- REPLACEMENTS_REOPEN: replacement facts and suspensions.
- OPERATOR_RESOLUTION: independent operation-bound decision-record audit.
- APPLIED_ARCHIVE_REOPEN: applied archive.
- FINAL_WORKBOOK_REOPEN: full workbook and required invariants.
- FAILURE_DIAGNOSTIC: retained operation-bound failure artifact.
- FULL_WORKBOOK_ROLLBACK: restored workbook, non-journal package comparison, journal prefix and exact PREPARED snapshot identity.

Historical status at initial registry creation: PREPARED_SNAPSHOT was EXISTING_DIAGNOSTIC_ONLY. This was superseded by §13: the existing readback is now connected to a report-producing adapter, so its current status is REPORT_ADAPTER_ONLY. The remaining nine contracts are NOT_IMPLEMENTED, and none is IMPLEMENTED for positive phase authorization. The registry is immutable metadata, not an executable verifier registry or trust root. The report codec validates schema, canonical digest, operation/phase binding and contract scope; it does not execute Excel, authenticate a report, or prove that the claimed inspection occurred. A synthetic report marked VERIFIED is still rejected for positive phase use while its contract is NOT_IMPLEMENTED or only EXISTING_DIAGNOSTIC_ONLY. No caller-supplied verified Boolean is accepted. The required evidence list is derived internally from required_evidence_for_transition(previous, candidate), not passed by the caller.

The module remains non-authorizing. SHA-256 is not a signature. No journal append, Apply enablement, VBA write, workbook mutation or positive transaction path is exposed. The PREPARED diagnostic now has a report-producing adapter, but still awaits trusted attestation. The next phase is the independent INPUT_AND_LEDGER_REOPEN native Excel read-only verifier. Reuse the existing `daily_input_applied_state.py::verify_input_ledger_saved_readback()` OOXML comparison as a distinct check; do not duplicate it or mistake it for native Excel proof. Add a separate COM reopen/readback adapter and report, keep its status REPORT_ADAPTER_ONLY until trusted attestation is available, and then proceed to the non-Excel decision/failure artifact auditors. Trusted build-manifest/attestation provenance remains unresolved. Tests have been added but NOT YET EXECUTED locally.

## 12. Test execution update — 25/11/2026

The focused Windows suite covering the phase-verifier contract/report codec, transaction receipts, operation lifecycle, journal, phase-evidence policy and rollback audit has now been executed locally by the user:

```
110 passed, 1 skipped in 4.79s
SKIPPED [1] Tests\\test_daily_input_transaction_receipt.py:208: Symlinks unavailable on this platform
```

This is a confirmed green test run. The sole skip is the symlink-specific receipt artifact test, unavailable on this Windows platform. It is not a failed assertion. The run does not implement or authenticate any native phase verifier, does not authorize journal append/Apply/Restore and does not change Gate 2. PREPARED is still diagnostic-only pending report/receipt integration; other phase verifiers remain unimplemented.

## 13. PREPARED phase-report adapter — report production only, no trusted acceptance — 25/11/2026

Added Python/rehab_excel/daily_input_prepared_phase_adapter.py and Tests/test_daily_input_prepared_phase_adapter.py. The adapter calls the existing verify_prepared_reopen(..., native_excel=True) diagnostic, captures the native Excel COM Version, requires the XLSM evidence artifact to be contained within an explicit evidence root, hashes the exact saved workbook bytes, sets prepared_snapshot_sha256 equal to that same evidence_sha256, and writes a canonical report exclusively without overwriting existing output. The PREPARED verifier contract status is REPORT_ADAPTER_ONLY.

This is not a trusted verifier attestation. The adapter can create a report after successful native readback, but validate_phase_verifier_report() still rejects it until a trusted attestation/provenance mechanism is implemented. It does not append a transaction receipt or journal row and does not enable Apply/Restore. No operational workbook or VBA change.

The new adapter tests are NOT YET RUN locally. The confirmed prior focused baseline remains 110 passed, 1 skipped in 4.79s, before this adapter commit. Re-run adapter + PREPARED readback + phase-verifier contract tests before relying on this addition.

## 14. Full regression evidence after PREPARED adapter — 25/11/2026

GitHub Actions full regression for adapter-bearing commit `a559a35c9a618b0d83764349d3aaa48e0e9cd211` succeeded on both Windows and Ubuntu:
- Windows: 2734 passed, 71 warnings, 34.45s.
- Ubuntu: 2734 passed, 69 warnings, 30.31s.
Both synthetic safety jobs succeeded. The workflow suppresses warning detail with `--disable-warnings`; warnings are not claimed to be zero. This is CI regression evidence, not proof of real native Excel COM execution on a user's workbook. Latest code/test head `a8b1c59d5ec7faabfb8cbbce41bd80cc09582930` also completed successfully: Windows 2734 passed / 71 warnings / 35.24s; Ubuntu 2734 passed / 69 warnings / 18.87s. Both synthetic safety jobs succeeded. Later commits are documentation-only. PREPARED remains REPORT_ADAPTER_ONLY and no phase/receipt/Apply/Restore authorization is granted.


## 15. Attestation trust boundary preflight — 25/11/2026

Added `daily_input_verifier_attestation.py`, `test_daily_input_verifier_attestation.py` and the dedicated threat model `DAILY_INPUT_TRUSTED_VERIFIER_ATTESTATION_DESIGN_20261125.md`. The new schema validates **untrusted claims only**, not signatures or trust. It explicitly denies every claim at `require_trusted_verifier_attestation()` even if all reported fields match. This protects against treating self-signed metadata as authentication while allowing schema/mismatch tests in GitHub CI.

The production trust root, signer custody, externally pinned verifier build manifest, signature verification, revocation and key rotation are **not implemented**. No caller Boolean may stand in for verification. Gate 2 remains closed; all code remains non-authorizing. CI status requires separate confirmation.

## 2026-11-25 — INPUT_AND_LEDGER phase report adapter, non-authorizing

Added `Python/rehab_excel/daily_input_input_ledger_phase_adapter.py` and `Tests/test_daily_input_input_ledger_phase_adapter.py`. The adapter requires an exact legal PREPARED -> INPUT_AND_LEDGER_COMMITTED transition, non-empty prior validated preflight facts, a saved XLSM confined within a controlled evidence root, and an exclusive new report path in that root. It executes the existing combined OOXML/native COM read-only input-and-ledger verifier and verifies the source file SHA-256 before and after diagnostic execution. It binds the generated canonical phase report to operation, service date, revision, phase, pinned verifier contract, exact workbook evidence bytes, and native Excel version. Existing report outputs are never overwritten. Invalid phase, inconsistent result, changed workbook, outside-root path and diagnostic failure are rejected before publication.

The INPUT_AND_LEDGER contract status is now **REPORT_ADAPTER_ONLY**, like PREPARED. Eight remaining evidence kinds stay **NOT_IMPLEMENTED**. `validate_phase_verifier_report()` continues to reject INPUT_AND_LEDGER positive authorization while trusted attestation is not integrated; `require_trusted_verifier_attestation()` remains reject-only. Adapter output is neither signed nor a receipt, journal append, actual operational COM proof or Apply/Restore authorization.

Synthetic negative/positive publication tests were added. The adapter tests use an injected fake native diagnostic; they do not execute the user's Excel. GitHub CI results for the current code/test head must be recorded after completion. The prior 2770-pass cross-platform CI belongs to the preceding diagnostic-only commit and must not be misrepresented as coverage of this new adapter. No business workbook, VBA, UI, journal writer or Gate 2 change. Zero-change policy and real disposable native Excel smoke test remain open.


## 16. PREPARED_SNAPSHOT exact artifact digest equality regression — 26/11/2026

The PREPARED report contract must bind `prepared_snapshot_sha256` to the exact workbook evidence artifact digest `evidence_sha256`. Presence-only validation is insufficient: a report could otherwise name one XLSM artifact while separately claiming another PREPARED snapshot identity.

The current contract rejects both a missing digest and any non-equal digest. The PREPARED report adapter computes the two fields from the same saved workbook bytes after native read-only reopen and checks that those bytes remain unchanged across verification.

Added synthetic negative regression:
`Tests/test_daily_input_phase_verifier_contract.py::test_prepared_snapshot_report_rejects_digest_mismatch`.

Commit: `6043c5a0a4ce8052f5d4333bcfb33984fb9eee8c`.

Test execution is **PENDING**. This is a contract test, not native Excel evidence or trusted attestation. PREPARED remains REPORT_ADAPTER_ONLY; SHA-256 report integrity is not authenticity. No receipt append, journal write, Apply/Restore authorization or Gate 2 opening is introduced.

## 17. PROJECTIONS_REOPEN phase report adapter — 26/11/2026

Added `Python/rehab_excel/daily_input_projections_phase_adapter.py` and synthetic tests. The adapter requires the legal `INPUT_AND_LEDGER_COMMITTED -> PROJECTIONS_VERIFIED` transition and an exact independent `DailyInputProjectionPreflight`. It reuses `verify_daily_input_projection_preflight_native_readonly`, which runs fresh macro-disabled/read-only native source capture, INPUT_AND_LEDGER, MASTER and complete THERAPIST_DAILY grid diagnostics over the same exact saved XLSM bytes/date.

Before publishing, the adapter checks source/evidence digest binding, date, result types, MASTER projected row count, all 126 therapist cells and 18 headers, occupied cells, expected assignment count, input/ledger source and active row counts, identity-mirror row count and consistent native Excel version. It writes the canonical phase report exclusively under the evidence root and verifies the workbook remains byte-identical.

Do not equate `operation.source_sha256` (the original operation source identity) with the current post-commit workbook digest. The report binds the former in `source_workbook_sha256` and the latter in `evidence_sha256`.

The verifier contract is REPORT_ADAPTER_ONLY. This is report production over synthetic fake-COM tests, not trusted attestation, not a receipt, not a journal append and not Apply/Restore permission. Seven evidence kinds remain NOT_IMPLEMENTED; Gate 2 remains closed.

Final CI run `45875449647`, HEAD `1bc189a4903fea1890f82efee9555546bf587eac`: Windows **2946 passed / 30 warnings**, Ubuntu **2946 passed / 30 warnings**; both synthetic safety jobs passed. Initial CI attempts caught stale policy/registry test assertions and a malformed LF literal; all corrected before final GREEN.


## 18. Pending replacement decision inventory snapshot model — 28/11/2026

Added \`daily_input_pending_decision_inventory.py\` as a pure read-only preparatory component for the \`PENDING_DECISION_INVENTORY\` evidence kind.

The builder requires the legal \`PROJECTIONS_VERIFIED -> PENDING_OPERATOR_DECISION\` transition and exact \`DailyInputProjectionPreflight\`. It verifies complete immutable session/state membership and exact identity joins, then derives the pending target list only from \`DailySessionStatus.THERAPIST_ABSENT\`. Other daily states are counted separately and excluded. The canonical inventory binds the operation's original source hash separately from the current preflight evidence-workbook hash. It includes pseudonymous session/patient/provider identity, original time, treatment and robotic flag; it intentionally omits patient display names and replacement candidate options.

The artifact writer validates the inventory's own digest, confines output under the evidence root, refuses overwrite, and uses exclusive file creation. This is a local evidence-artifact model only.

**Not yet implemented:** independent native Excel read-only source capture/report adapter for this evidence kind, report/receipt integration, trusted verifier attestation, or a durable workbook inventory sheet. Therefore the registry status remains \`NOT_IMPLEMENTED\`. This component does not authorize PENDING_OPERATOR_DECISION, write workbook/VBA, create replacement assignments or enable Apply.

Synthetic CI run \`46161976361\`, exact code/test HEAD \`bf8c6e34c71c45208f8312ff857aafe698cff07c\`: Windows 2958 passed / 28 warnings; Ubuntu 2958 passed / 27 warnings; both synthetic safety jobs passed. No actual Excel/COM or patient workbook was used.


## 19. PENDING_DECISION_INVENTORY phase-report adapter — 28/11/2026

Added:
- \`Python/rehab_excel/daily_input_pending_decision_phase_adapter.py\`
- \`Tests/test_daily_input_pending_decision_phase_adapter.py\`
- Strict canonical inventory decoder and evidence-root-confined artifact reader in \`daily_input_pending_decision_inventory.py\`.

The adapter requires the legal PROJECTIONS_VERIFIED -> PENDING_OPERATOR_DECISION transition and exact preflight. It reopens the canonical inventory artifact, validates exact schema/self-digest/bytes, independently rebuilds the expected inventory from the preflight and compares the complete immutable object. It checks operation ID, original operation source hash, service date and exact evidence workbook hash. It then reuses \`verify_daily_input_projection_preflight_native_readonly\` to run the existing fresh macro-disabled native source capture, INPUT_AND_LEDGER, MASTER and complete THERAPIST_DAILY readbacks. It checks all components share the exact saved workbook digest/date, validates native Excel version consistency, required source sheets, identity-mirror count and projection/ledger counts. The phase report binds the inventory artifact locator and exact artifact byte digest, plus native Excel version; publication is exclusive and the report is reopened and digest-checked.

Registry status for PENDING_DECISION_INVENTORY is now **REPORT_ADAPTER_ONLY**. This is report generation, not trusted verifier attestation. Synthetic tests inject a fake native verifier result and do not execute actual Excel COM. No native Excel acceptance, receipt, journal append, trusted signer, Apply/Restore permission or Gate 2 opening is established. No workbook/VBA/real-data change.

Final CI run \`46162899470\`, exact code/test HEAD \`1b90e3dab9e5dc3d4bd9166e5c321ab665495cde\`: Windows 2964 passed / 30 warnings; Ubuntu 2964 passed / 28 warnings; both synthetic safety jobs passed. Earlier run \`46162810423\` exposed one outdated test expecting only three report adapters; after extending the registry test, the final exact head is GREEN.

**Next:** implement the separate REPLACEMENTS_REOPEN report adapter, reusing existing replacement facts and suspension readers. Keep it report-only and do not create a chooser, resolve operator decisions or enable transactions.


## 20. REPLACEMENTS_REOPEN phase-report adapter — 28/11/2026

Added:
- \`Python/rehab_excel/daily_input_replacements_reopen.py\`
- \`Python/rehab_excel/daily_input_replacements_reopen_phase_adapter.py\`
- \`Tests/test_daily_input_replacements_reopen_phase_adapter.py\`

The evidence builder consumes the exact preceding pending-decision inventory and final \`DailyInputProjectionPreflight\`. It validates exact base-session identity joins and the complete final daily-state set. Every pending target must resolve exactly once to either an active \`DAILY_REPLACEMENT_FACTS\` replacement or an explicit \`TREATMENT_SUSPENDED\` cancellation from \`DAILY_INPUT\`. Replacement facts are checked against their effective state, provider/time and immutable session; suspensions are checked against cancellation ID/kind/date and final cancelled state. Missing resolution, duplicate targets, overlap, mismatched state, wrong date or identity fail closed. Other already-existing replacements and non-suspension cancellations remain distinct.

The adapter reuses \`verify_daily_input_source_native_capture_readonly\`. Native Excel is opened in a fresh macro-disabled read-only instance; populated source cells in DAILY_INPUT and, when active replacements exist, DAILY_REPLACEMENT_FACTS are compared with the exact OOXML package. The capture and final preflight are bound to the same workbook SHA-256, service date and native Excel version. The canonical evidence artifact and phase report are written exclusively under the evidence root and reopened for digest/readback verification.

Registry status for REPLACEMENTS_REOPEN is **REPORT_ADAPTER_ONLY**. CI injects a synthetic native-capture result and does not execute actual Excel COM. The report is not trusted attestation and does not authenticate the separate OPERATOR_RESOLUTION obligation. No receipt, journal append, Apply/Restore permission, Gate 2 opening, workbook/VBA/real-data mutation.

Final CI run \`46165623512\`, exact code/test HEAD \`ad18f3305bd3d5f3a3caa7c1f6b55df575940f5a\`: Windows 2972 passed / 29 warnings; Ubuntu 2972 passed / 28 warnings; both synthetic safety jobs passed.

**Next:** build the separate OPERATOR_RESOLUTION evidence artifact and reader. Bind it to operation ID, prior pending inventory digest, exact resolution mode and the pending target set. Do not accept the operation enum alone as proof of an operator decision.

## 21. Workstream boundary update — patient-program grouped editor is separate

The current patient-program work is a separate workbook feature and does not alter the DAILY_INPUT receipt/phase-report contracts in this design. The latest recorded `PENDING_DECISION_INVENTORY` and `REPLACEMENTS_REOPEN` adapters remain `REPORT_ADAPTER_ONLY`; they do not provide trusted attestation, receipt/journal authorization, Apply/Restore permission or Gate 2 opening. The next work in this receipt design remains the independent OPERATOR_RESOLUTION evidence artifact/reader, bound to the exact operation and pending-target set. Do not conflate patient-program save work with daily operational transaction authorization.

## 12. Complete multi-evidence receipt bundle validation — 30/11/2026

Added `validate_transition_receipt_bundle()` to `daily_input_transaction_receipt.py`. A transition's complete evidence list is derived internally from `required_evidence_for_transition(previous, candidate)`. The validator requires exactly one receipt for every required evidence kind, in the policy-defined order, with unique receipt IDs and unique artifact locators. It validates each receipt's operation/revision/evidence/verifier label binding, requires the first receipt to link to the previous transition's last receipt digest, chains each subsequent receipt to the immediately preceding receipt, and verifies the exact evidence artifact bytes under the evidence root.

For `PENDING_OPERATOR_DECISION -> REPLACEMENTS_RESOLVED`, the required ordered bundle is `OPERATOR_RESOLUTION` followed by `REPLACEMENTS_REOPEN`. Missing, extra, duplicate, reordered, wrong-predecessor, or modified-artifact evidence is rejected. This closes a structural gap in the single-receipt validator, which previously checked only that an individual receipt's kind belonged to the required set.

Synthetic tests cover valid paired chain, missing/extra receipts, reordered/duplicate evidence, broken internal predecessor and changed artifact bytes. Exact code/test HEAD `b57d36f04e30579cc7464d3490eea7a56f10e7af`; GitHub Actions run `46461929505`, 4/4 SUCCESS: Windows **3,203 passed / 30 warnings**, Ubuntu **3,203 passed / 28 warnings**, synthetic safety **233 passed** on each OS.

Important limit: this function is structural only. It does not authenticate the supplied verifier registry, verify cryptographic attestation, call `validate_phase_verifier_report`, append journal rows or authorize Apply/Restore. The OPERATOR_RESOLUTION report remains `INDETERMINATE` and its verifier contract remains `NOT_IMPLEMENTED`; the replacement report remains `REPORT_ADAPTER_ONLY`. The success-only receipt invariant is unchanged. No operational workbook or patient data was touched.


## 13. Read-only journal-to-receipt linkage audit — 30/11/2026

Inspected the current journal codec, native worksheet adapter, VBA module and transition proposal tool.

Confirmed current state:
- `daily_input_journal.py` stores the fixed five-column row: OperationID, Revision, Phase, PayloadSHA256, Payload. Its canonical payload contains operation/source/date/phase/revision/failure/operator-resolution/rollback fields, but **no receipt ID, receipt digest or receipt-bundle digest**.
- `daily_input_journal_sheet.py::append_native_operation_revision()` stages one validated row in memory and deliberately does not save. Its docstring requires a larger rollback-aware transaction and independent Save/Close/Reopen verification.
- `daily_input_journal_vba.py` contains only the isolated PREPARED bridge. It writes PREPARED and independently reopens it; `DailyInputJournalApplyEnabled()` remains False. No receipt is created or linked.
- `prepare_daily_input_journal_transition.py` creates a read-only `TRANSITION_PROPOSAL_ONLY` artifact containing the required evidence-kind list and proposed journal row. It does not accept receipts or write a journal phase.
- The receipt codec/bundle validator remains standalone. No orchestrator, durable receipt store, receipt-to-journal pointer or crash-recovery executor was found in the inspected path.

Therefore a structurally valid receipt bundle can currently be checked against an operation/revision, but the durable journal row itself does not identify which exact bundle was committed for that revision. Do not describe the receipt chain as journal-integrated or durable operational proof.

### Design choices before any linkage implementation

A future design must choose and test one explicit journal-to-bundle binding:
1. Extend the canonical journal payload/schema with a receipt-bundle digest (and update all Python/VBA/readback contracts), or
2. Create a separately protected append-only receipt index/store and define an equally strong, independently verified binding from each journal revision to exactly one complete bundle.

A sidecar receipt file with only matching operation ID/revision is insufficient by itself: it can be orphaned, replaced or duplicated without the journal pointing to its exact digest. Any schema/store option must preserve old-history readback, migration rules, crash recovery, idempotent retries and the PREPARED-before-mutation invariant. No option is selected and no code/schema/VBA write was made.

### Crash-window status

The design already identifies four ambiguous states: evidence without receipt; receipt without journal append; journal append without completed readback; journal phase present while evidence is missing/changed. All must fail closed. A future recovery protocol must determine which exact artifacts are retained, which operation revision remains authoritative, how a retry is proven idempotent, and how a possibly durable journal append is handled without deleting or rewriting prior history. No recovery executor currently implements these rules.

Safe next step: produce a detailed, non-mutating receipt-store/journal-linkage proposal and crash-state transition table. Keep journal schema, VBA and Apply gate unchanged until the proposal is reviewed and a separate implementation boundary is agreed.
