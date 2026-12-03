# DIOMIL — Shared-slot approval trust and persistence design
Date: 2026-12-02
Branch: `work/afternoon-medical-scope-20261115`
Status: architecture proposal / source-only review
Scope: morning Patient Program recurring shared-slot approvals
No production workbook, patient data, VBA, UserForm, bridge or Grouped Save changes.

## 1. Verified starting point

The current pure-Python approval model is locally verified:
- Operator PC: `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, `Tests/test_recurring_conflicts.py`: **95 passed in 1.26s**, actual exit code 0.
- Exact full CI run `46971616709`: 4/4 jobs SUCCESS; Windows and Ubuntu each **3,325 passed / 31 warnings**.
- The event-history codec is versioned canonical JSON with strict field/schema checks, duplicate-key and duplicate-event rejection, a sequential SHA-256 chain and head hash.
- The approval resolver requires a caller-supplied approver allowlist and current schedule fingerprint. It rejects unauthorized events, stale fingerprints, duplicate active approvals, invalid revocations and non-original-approver revocation.
- `fingerprint_effective_shared_slot` requires the caller to provide the fully resolved all-patient schedule after weekly-over-legacy overlay. It binds exact current patient membership and treatment classes and fingerprints overlapping resource-owning entries. It is an invalidation token, not a conflict-free verdict.

This is a verified in-memory model and codec, not a persistent approval service.

## 2. Source audit: existing patterns and limits

### 2.1 Current approval ledger
`Python/rehab_core/shared_slot_approval_ledger.py` explicitly states that it does not authenticate users. The caller must provide the trusted approver allowlist. `approver_id` is a validated string, not an authenticated principal.

The SHA-256 event chain detects edits/reordering/truncation only when the expected head is retained independently. A person able to rewrite the complete JSON file and head can recompute the chain. It is not a signature, identity proof, authorization source or durable storage.

### 2.2 Existing workbook history store
`Python/rehab_excel/day_history_event_store.py` demonstrates append-style rows, schema/header validation, duplicate-ID checks and Excel COM readback before Save. Its `ActorOrSource` is a workbook field and is not authenticated identity. The worksheet itself is inside the workbook being modified; worksheet protection is not an independent trust root. This is not sufficient as the trusted approval store.

### 2.3 Existing transaction and attestation precedents
`day_amendment_store.py` demonstrates a multi-sheet pre-save validation/readback boundary and closes without saving on exceptions. It does not by itself prove crash-durable rollback after an interrupted Excel Save.

`daily_input_verifier_attestation.py` is an important fail-closed precedent: it distinguishes a syntactically valid claim from a trusted identity/signature verdict and continues to deny until an independent trust provider, pinned trust root, revocation/expiry policy and key custody exist. The shared-slot approval path should follow the same principle rather than treating a field or digest as authentication.

## 3. Required trust boundaries

### 3.1 Identity acquisition
- The approval UI must not submit or choose an arbitrary `approver_id`.
- A trusted adapter obtains the current authenticated principal from the operating system or a separately administered identity provider.
- If Windows identity is used, resolve the process token to the immutable Windows SID using an OS API. Do not trust environment variables, display names, Excel cell values, free text or caller-provided IDs.
- The authorization registry maps immutable principal IDs to the explicit permission to approve/revoke shared slots. It must be stored outside the workbook and writable only by a separately designated administrator.
- Every approver must have an individual authenticated account. A shared Windows login cannot distinguish people and is not acceptable as multi-person identity.
- If individual OS accounts and protected role provisioning cannot be guaranteed, the adapter must report TRUST_UNAVAILABLE and all approval writes must fail closed.
- Do not store passwords, reusable credentials or secrets in VBA, workbook cells, source code or ordinary configuration.

### 3.2 Authorization
- Authorization is evaluated at the time of each APPROVE or REVOKE event, not inferred from historical provenance text.
- The authenticated principal, granted action, policy version and authorization decision are captured in the event evidence.
- Preserve the current conservative rule: only the original approver may revoke their approval. Any administrator override must be a separate, explicit event type and policy, not a bypass flag.
- Revocation of an approver's account prevents future actions. Historical events remain attributable to the original immutable principal ID.
- Fail closed on missing identity, missing role, disabled/revoked principal, stale authorization registry, malformed identity response or unavailable trust service.

### 3.3 Durable store ownership
- Approval history must not be stored solely in a worksheet in the patient-care workbook.
- The persistent store must have one defined owner/service boundary and a documented backup/restore owner.
- Workbook, VBA and UserForm are clients of the approval service/store; they are not trust authorities.
- The store must not be writable through arbitrary workbook cell edits or by accepting a caller-supplied event object without re-authenticating the actor at the persistence boundary.

## 4. Candidate local Windows architecture (not yet selected or implemented)

A reasonable candidate for a single Windows workstation deployment is a separate SQLite database under a dedicated DIOMIL application-data directory with restrictive Windows ACLs, accessed only through a narrow Python persistence adapter. This is a proposal for evaluation, not an implementation decision.

Candidate components:
1. **Identity adapter:** obtains the Windows SID from the authenticated process token and checks it against a separately protected approver-role registry. If several humans share one Windows account, reject this design and require individual accounts or an independent identity provider.
2. **Approval service boundary:** receives the approval intent and schedule context, obtains identity itself, runs the current exact-member validator and fingerprint check, authorizes the action, then constructs the immutable event. It does not accept a trusted actor ID from the UI.
3. **SQLite event store:** stores immutable ordered events and a current sequence/head checkpoint. Use a single database transaction for event append, unique event-ID enforcement and head update; use an immediate write transaction / optimistic expected-head comparison to serialize concurrent writers. Configure and verify SQLite durability settings (including WAL/checkpoint policy and synchronous durability) rather than assuming defaults.
4. **Integrity key:** protect an HMAC or signing key outside the database using an OS-protected key facility. The trusted service, not the workbook, holds access to the key. A plain SHA-256 hash stored beside the data is not independent protection.
5. **Recovery verifier:** on open, verify schema version, event sequence, event hash chain, authenticated checkpoint, unique IDs, chronological rules and active approval reduction. Any unexplained rollback, missing event, invalid MAC/signature or checkpoint mismatch returns STORE_INTEGRITY_FAILURE and prevents approvals from being used.
6. **Backup/restore:** define a consistent database backup plus protected-key recovery process. Restoring an older database without the corresponding trusted checkpoint must not silently roll back approvals. Recovery must require explicit, auditable administrator action and produce a new recovery event/checkpoint.

### Important limitation
A local Windows ACL and OS-protected key improve protection against offline file edits and ordinary users, but they do not protect against a compromised authorized account, malicious local administrator, compromised process or an operator who can both invoke the key and rewrite the store. If the threat model includes those actors, use an independently administered service or hardware-backed signing/trust service. Do not claim absolute tamper-proofing.

## 5. Append and recovery protocol requirements

An append operation must have one atomic commit boundary:
1. Acquire authenticated principal and current authorization decision.
2. Read and verify the current store head and complete chain.
3. Rebuild the authoritative effective all-patient schedule; do not trust a stale UI snapshot.
4. Re-run the exact recurring shared-slot validator and recompute the schedule fingerprint.
5. Confirm the approval's exact provider/resource role, weekday, start, duration, patient-ID set and treatment-class set.
6. Create an immutable event with a unique ID and UTC timestamp from the trusted runtime clock.
7. In one serialized database transaction, compare the expected previous head, append the event, update the sequence/head integrity checkpoint and commit.
8. Read back the committed event and verify its integrity before reporting success.
9. If the commit outcome is uncertain (for example, process termination during commit), reopen and reconcile by event ID and authenticated head. Never blindly retry with a new event ID.
10. If any step fails or trust is unavailable, do not report approval success and do not permit the shared slot.

Required failure cases: duplicate event ID; concurrent writer; stale expected head; process termination before transaction; process termination during commit; disk full; permission denied; database locked; corrupt page; truncated/corrupt chain; missing/rotated key; stale backup; restore rollback; invalid principal; revoked role; expired/unavailable trust; schedule changed between preview and commit.

## 6. Versioning and migration

- Preserve the current JSON codec v1 as a deterministic interchange/test format; do not silently change its meaning.
- A persistent-store schema must have its own explicit version and migration tests.
- If authenticated checkpoints are added, define a new versioned envelope or store schema. Do not label the existing SHA-256-only v1 history as authenticated.
- Migrations must be deterministic, preserve original event IDs and event order, verify the entire source chain, and produce a migration receipt binding source digest, destination digest, schema versions and migration tool version.
- Never auto-migrate or rewrite the only copy of an existing history. Use a new destination and retain the original unchanged until independent verification succeeds.

## 7. Required synthetic test gates before any workbook integration

1. Identity adapter: no identity, malformed SID, shared-account policy rejection, unknown principal, disabled principal, unauthorized role, role revocation and valid authorized principal.
2. Trust separation: changing workbook/UI `approver_id` has no effect; free-text provenance cannot grant permission.
3. Authorization lifecycle: approve, original-approver revoke, other-approver revoke rejected, administrator override rejected unless separately specified and tested.
4. Storage integrity: tampered event, deleted middle event, truncated tail, changed head, changed MAC/signature, duplicate sequence and duplicate event ID.
5. Atomicity: injected failures before write, after event insert, before head update, during commit and after commit-before-response; reopen must yield either the complete old state or complete new state, never a partial accepted approval.
6. Concurrency: two writers with the same expected head; exactly one commits and the other receives a stale-head result, then re-reads and revalidates.
7. Recovery: valid backup, stale backup, missing key, rotated key and explicit administrator recovery.
8. End-to-end service tests with fictional patient IDs and schedules only; no real workbook or patient data.

## 8. Explicit non-goals and current stop line

- No approval worksheet creation or use as a trust root.
- No VBA/UserForm/bridge/Grouped Save wiring.
- No production workbook or patient data access.
- No weakening of current exact-member, exact-time, resource-role, duration or treatment-class rules.
- No claim that the approval event history is operationally persistent or authenticated.
- No enabling of Grouped Save.

## 9. Next implementation decision

Before coding an identity adapter or storage adapter, confirm the deployment trust model:
- Are all approvers using separate Windows user accounts on the same PC, or do multiple people share one Windows login?
- Is approval intended to be available only on this PC, or must it work across more than one workstation?

Until these deployment facts are established, keep the current pure model verified and disconnected. The next code change should be a synthetic adapter contract with explicit TRUST_UNAVAILABLE behaviour, not a workbook worksheet or an unprotected JSON file.


## 10. Fail-closed adapter contract implemented (provider still unavailable)

Added `Python/rehab_core/shared_slot_approval_trust.py` and `Tests/test_shared_slot_approval_trust.py`.

The new module defines immutable `AuthenticatedApprover` and `ApprovalAuthorizationDecision` records, a `SharedSlotApprovalTrustProvider` protocol, and `require_authorized_shared_slot_approver()`. It requires an authenticated principal from the provider, then a provider-issued authorization decision bound to the exact issuer, immutable subject ID and requested APPROVE/REVOKE action. Missing providers, malformed principals, mismatched decisions, denials and provider failures fail closed. The default `UnavailableSharedSlotApprovalTrustProvider` always denies.

Exact-HEAD CI run `46975472193`, commit `d6e27db6f64734fe6a14960ed63b9a1a917390fe`: **4/4 SUCCESS**. Full Python regression: **3,339 passed / 31 warnings on Windows** and **3,339 passed / 31 warnings on Ubuntu**. Both synthetic safety jobs: **233 passed** each. The prior operator-PC 95-pass result covers the ledger/codec, not this newly added trust adapter contract. Next PC gate: safely sync to the latest documentation-updated branch tip and run only `Tests/test_shared_slot_approval_trust.py`; preserve full output and actual exit code.

**Important boundary:** no real Windows SID reader, external identity provider, protected role registry, signing/HMAC key provider or persistence adapter has been implemented. The protocol is a seam and a fail-closed default, not authentication. The provider object must be installed by trusted application composition, never supplied by workbook/UI data. The module is not wired to the approval ledger, workbook, bridge, UserForm or Grouped Save.


## 11. Operator PC verification of trust adapter contract

After collision-guarded fast-forward to branch tip `c51a3c87d10fb01f398562feffc79baf4bf5e91f`, operator ran only `Tests/test_shared_slot_approval_trust.py`: **14 passed in 0.71s**, actual exit code **0**, marker `SHARED_SLOT_TRUST_CONTRACT=GREEN`. This closes the focused operator-PC gate for the fail-closed adapter contract. The 95 approval-ledger/codec tests and this 14-test trust-contract suite are separate verification scopes and should not be repeated absent relevant code changes.

The implementation is deliberately only an interface seam plus unavailable default. It does not authenticate a Windows user, consult a protected role registry, verify a cryptographic assertion, or persist an approval. It is not connected to the approval ledger or workbook.

## 12. Next source-only storage contract scope

Before choosing SQLite, a network service or another backend, define a backend-neutral append-store protocol and synthetic reference model. The contract must require an expected-head compare-and-append, unique event IDs, monotonically increasing sequence, atomic event+head commit, deterministic duplicate-event retry, serialized concurrent writers, verified readback, and fail-closed recovery for uncertain commits. The store must bind each event to the authenticated principal and authorization decision produced by the trust boundary; it must not accept actor identity from UI data.

Synthetic fault injection must cover failure before insert, after event staging, before head update, at commit, and after commit before response; reopening must yield either the complete old state or complete new state. Concurrency with the same expected head must allow exactly one writer to commit. A stale/rollback checkpoint, missing integrity key, malformed chain or unavailable trust service must deny approvals. This contract can be specified and tested without deciding a production storage backend.

The deployment questions remain unresolved: separate Windows accounts or shared login; single workstation or multiple workstations. Do not implement a real Windows identity adapter, select local SQLite as production authority, or connect to Excel until those facts and the threat model are confirmed.


## 13. Backend-neutral append-store contract added (synthetic reference only)

Added `Python/rehab_core/shared_slot_approval_store_contract.py` with:
- immutable append request, record and verified-snapshot data structures;
- a backend-neutral `SharedSlotApprovalAppendStore` protocol;
- a separate `ApprovalStoreIntegrityProvider` protocol for an independently protected sequence/head checkpoint;
- typed stale-head/identity conflict, integrity failure and uncertain-commit outcomes;
- an in-memory reference model with serialized expected-head compare-and-append, unique case-folded event IDs, idempotent retry for the same ID+payload, monotonic sequence, chained record hashes and authenticated-checkpoint verification.

Added `Tests/test_shared_slot_approval_store_contract.py` with synthetic HMAC checkpoint keys and fault injection for before insert, after staging, before head update, transaction rollback, and commit-before-response loss; it also exercises retry reconciliation, same-head concurrent writers, tampering, deletion/truncation, checkpoint/head alteration, key rotation, duplicate identities and malformed requests.

**Strict limitation:** the in-memory reference is not persistent and the test HMAC key is not production key custody. This does not prove crash durability, filesystem/database atomicity, backup/restore, Windows ACLs, a real key provider, or integration with authenticated approver evidence. It is a contract/reference model only. The new focused test file must pass CI and the operator PC before its gate is closed. No Excel/VBA/workbook/patient data changed; Grouped Save remains disabled.


## 14. SQLite durable adapter prototype added — not production-approved

Added `Python/rehab_core/shared_slot_approval_sqlite_store.py` implementing the backend-neutral append-store protocol with:
- SQLite WAL mode and FULL synchronous setting;
- one `BEGIN IMMEDIATE` transaction per append;
- sequence/head compare-and-swap and unique case-folded event identity;
- append-only record chain and independently keyed checkpoint tag;
- complete pre-commit semantic readback;
- explicit uncertain-commit result, requiring reopen and idempotent event-ID reconciliation;
- fail-closed schema, sequence, chain, checkpoint, and unknown-table validation.

Added `Tests/test_shared_slot_approval_sqlite_store.py` for close/reopen persistence, monotonic chaining, idempotency, stale-head rejection, two-connection concurrent writers, pre-commit rollback, commit-before-response loss, payload/deletion/checkpoint tampering, key rotation, malformed database and schema rejection.

### Security limitation that remains open
The current `ApprovalStoreIntegrityProvider` interface is a stateless seal/verify boundary. A valid older copy of the complete SQLite database can be restored with its older valid checkpoint tag. Therefore this prototype detects content tampering and partial truncation against the current metadata, but it does **not** prevent full-database rollback/replay. A production design still needs an independently maintained monotonic checkpoint/anti-rollback anchor, provisioned and protected outside the SQLite file, with explicit recovery and backup semantics. Production Windows key custody, ACL policy, backup/restore, operational recovery, and application composition are also absent. The synthetic HMAC key in tests is test-only.

This adapter is a durable backend prototype, not approval-service authorization and not a production approval gate. Do not connect it to Excel, VBA, UserForms, Grouped Save or real approval actions. The new SQLite test suite must pass exact-head CI and operator-PC focused tests before this implementation stage can be closed.


### Anti-rollback limitation is now explicitly demonstrated by a test

Added `test_restoring_an_older_complete_valid_database_is_not_detected_without_monotonic_anchor`. It takes a valid SQLite backup at sequence 0, commits a new event at sequence 1, restores the complete older database, and asserts that the stateless checkpoint provider accepts the restored sequence-0 state. This is an intentional passing test documenting a known security limitation, not an accepted production behavior. The monotonic external anchor remains a hard prerequisite for production approval use.

The first SQLite CI attempt exposed two test/exception-classification issues: a pre-COMMIT injected Python exception was incorrectly wrapped as an uncertain SQLite commit, and a malformed SQLite file raised before the adapter translated it into a fail-closed store error. The adapter now classifies only SQLite database exceptions at COMMIT as uncertain outcomes and maps malformed database errors to an integrity failure. The post-fix exact-head CI is pending.


### Exact-head CI closure for the SQLite prototype and service preflight

Exact branch-tip CI run `46979394794`, head `8c8f85773b71debafadc3329e09b509aed74b832`, completed **4/4 jobs SUCCESS**:
- Full Windows regression: **3,395 passed, 30 warnings**.
- Full Ubuntu regression: **3,395 passed, 32 warnings**.
- Synthetic Windows safety: **233 passed**.
- Synthetic Ubuntu safety: **233 passed**.

This closes the CI verification gate for the current SQLite adapter prototype, explicit rollback-limitation test, strict SQLite schema/WAL/quick-check guards and read-only Windows service preflight. It does **not** close the operator-PC gate, production key custody, anti-rollback service, patient-data protection, domain-event composition, or Excel integration. Do not repeat these full CI suites unless relevant code changes.


## 15. Event lifecycle and historical provenance design

See `Documentation/SHARED_SLOT_APPROVAL_EVENT_EPOCH_AND_PROVENANCE_20261202.md` before any event-schema or resolver changes. It specifies an auditable schedule-epoch transition, current-versus-historical authorization evidence, encrypted patient payloads and versioned legacy migration. This is design only; the existing fail-closed resolver and event schema are unchanged.


### Final SQLite hardening exact-head CI checkpoint

After adding the metadata-row integrity guard and its fail-closed regression, exact-head run `46980616723`, commit `834bd0930d8125bdc8904984cd6110485b4dd85f`, completed **4/4 jobs SUCCESS**:
- Windows full regression: **3,397 passed, 29 warnings**.
- Ubuntu full regression: **3,396 passed, 1 skipped, 31 warnings** (the Windows-only native preflight is skipped).
- Synthetic safety: **233 passed** on Windows and Ubuntu.

This is the current verified code checkpoint. The remaining work is not another full-suite repetition: it is the target-PC read-only preflight, then service feasibility/identity/key/ACL design and the approval-domain gates already documented. Operator-PC tests have not yet been run.


## 16. Target operator-PC service preflight result — 2026-12-03

The actual operator PC returned exit code 0 with: Windows=true; read_only=true; elevated_admin_token=false; service_create_access=false; ProgramData available=true; service-control executable available=true; pywin32 service module available=true.

This confirms the diagnostic worked and that the current process token lacks Service Control Manager create-service access. It does not establish whether approved administrator elevation is available. The candidate local Windows service cannot be installed from the current non-elevated session. Do not try an installer, modify ACLs, or substitute a user-writable background process/database as an equivalent trust boundary. First determine whether the machine owner can provide approved admin elevation for a reviewed installer. If that is unavailable, revisit deployment architecture and threat model while preserving independent identity, authorization, key custody, anti-rollback and patient-data protection. No service was installed; SQLite remains a prototype; no Excel/VBA/workbook/patient data touched; Grouped Save remains disabled.
