# DIOMIL — Shared-slot approval anti-rollback architecture
Date: 2026-12-02
Branch: `work/afternoon-medical-scope-20261115`
Status: architecture decision record / not implemented
Scope: recurring shared-slot approval persistence and identity boundary

## 1. Decision required

The SQLite adapter prototype proves a durable local transaction boundary, but it does not by itself establish an independently protected monotonic history. The current checkpoint tag is stored beside the records. A complete older valid database image can therefore be restored and accepted by a stateless seal/verify provider.

A key stored outside the database prevents an unprivileged party from manufacturing a new valid checkpoint, but it does not make an older authentic checkpoint invalid. DPAPI, encryption, hashing, a second copy of the same database, or an HMAC tag stored inside that database are not anti-rollback mechanisms by themselves.

## 2. Threat model

The design must protect approval history from:
- accidental process termination during append;
- duplicate/retried submissions and concurrent writers;
- partial row deletion, modification, reordering or truncation;
- a normal workbook/application user who can modify the workbook or user-writable files;
- restoration of an older valid local database by a user who has write access to that database.

The design does not claim to withstand a compromised Windows administrator, SYSTEM, hypervisor, or a compromised trusted service host unless a remote independent trust anchor is introduced.

## 3. Required invariants

1. The authoritative event sequence and head cannot be changed by the Excel process or ordinary interactive user.
2. Every approval/revocation is appended once under a unique event ID.
3. Retries with the same event ID and exact payload return the original committed result; a different payload under the same ID is rejected.
4. The authoritative append and its sequence/head advancement have one durable commit boundary.
5. The event identity is obtained from the authenticated Windows caller token, not a workbook cell, display name, environment variable or UI parameter.
6. Authorization is evaluated against an independently administered allowlist/policy bound to the authenticated SID and requested action.
7. An unavailable identity, authorization, integrity or persistence service fails closed. No approval action is enabled.
8. Recovery never silently resets an authoritative sequence/head to match an older workbook/database copy.

## 4. Candidate architectures

### A. SQLite owned by the interactive application process

**Rejected as the production trust boundary.** It is useful for transaction mechanics and synthetic tests, but the same user/process can generally modify, replace or restore both the database and its colocated metadata. An external key alone does not stop replay of an older valid database image.

### B. Local Windows service as authoritative approval service

**Preferred candidate for a single-PC Excel deployment, subject to feasibility review.**

- Run a dedicated Windows service under a dedicated service identity, not under the interactive Excel user's token.
- Keep the authoritative event database and its directory writable only by the service identity and administrators.
- Expose a narrow named-pipe API. The service impersonates the connecting client and obtains the caller SID from the OS token.
- The service owns the approver policy and verifies that the caller SID is authorized for APPROVE or REVOKE. The UI cannot supply an approver ID.
- The service owns the SQLite transaction, unique event IDs, chain/checkpoint verification, backups and recovery. The Excel process receives a receipt only after the service commits.
- Keep the HMAC/signing key out of the workbook, repository and user-writable directories. Use service-account-protected Windows key storage (DPAPI/CNG) with explicit key versioning and rotation.
- Apply explicit ACLs to the service executable, policy, key material, database, backups, named pipe and logs. A normal interactive user must not be able to replace the service binary, policy, database or key.
- Treat administrators/service identity compromise as outside the local-service threat boundary. If administrator-level rollback must also be detected, add a remote monotonic anchor or remote authoritative service.

This architecture makes the service, rather than the Excel process, the trusted writer. It does not claim that Windows DPAPI alone is anti-rollback; the principal protection against ordinary-user rollback is that the ordinary user cannot write or replace the authoritative store.

### C. Remote authoritative approval service

**Stronger alternative where multiple PCs, central administration or administrator-level local rollback resistance are required.**

A remote service/database owns identity mapping, authorization, event append, sequence/head, audit and backups. Excel is only a client. Network outage denies approval actions. The remote service is the independent trust boundary and can retain monotonic state outside the workstation's backup domain.

### D. Separate monotonic anchor with local SQLite

A separate anchor requires a durable protocol, not merely a `seal/verify` method. A two-phase prepare/commit can itself become ambiguous if a process crashes between anchor and database commits. The anchor must either own the authoritative event payload and support deterministic replay, or be part of a trusted service that controls the entire append transaction. Do not implement a simplistic external sequence file and call it atomic.

## 5. Recommended direction

For the current single-PC Excel workflow, evaluate **B: local Windows service** first. If installation/admin rights or service deployment are impractical, evaluate C or keep approval functionality unavailable. Do not silently downgrade to a user-process SQLite file.

The existing `SQLiteSharedSlotApprovalStore` remains a persistence prototype and a reusable transaction testbed. It is not the final trust boundary.

## 6. Required implementation and acceptance sequence

1. Confirm deployment model: one PC or multiple PCs; whether a Windows service can be installed; whether interactive users are standard users or local administrators.
2. Specify service identity, named-pipe caller impersonation and SID extraction.
3. Specify admin-owned authorization policy, policy versioning and revocation.
4. Specify service-owned key custody and key rotation.
5. Specify authoritative DB location, ACLs, backup retention and recovery procedure.
6. Implement service API with idempotent append and explicit commit receipt.
7. Add fault-injection tests for service termination before/after commit, client disconnect, duplicate retry, concurrent clients, DB corruption, backup restore, policy/key rotation and unavailable service.
8. Test on the actual Windows PC under the intended standard-user/admin accounts.
9. Only then design the Excel/VBA bridge and UI. Until then, Grouped Save and shared-slot approval actions remain disabled.

## 7. Explicit non-goals

- Do not use workbook protection as an identity or authorization boundary.
- Do not treat a therapist display name or typed initials as authentication.
- Do not store an HMAC key in source code, workbook cells, environment variables or ordinary user profile files.
- Do not let the Excel process write the authoritative approval ledger directly.
- Do not claim production durability from synthetic in-memory tests or SQLite unit tests alone.
- Do not enable Grouped Save while any trust, identity, authorization, rollback, recovery or integration gate is open.

## 8. Current implementation state

- Pure approval event model and codec: existing, separately tested.
- Trust-provider contract: existing, default fail-closed; no Windows identity provider installed.
- Backend-neutral append-store contract and synthetic reference: existing.
- SQLite persistent adapter prototype: existing; exact-head CI still being completed after schema and rollback-test additions.
- Monotonic service/anchor, Windows SID provider, protected policy, production key custody, backup/recovery and Excel bridge: not implemented.


## 9. Additional integration gates found during source review

### 9.1 Schedule-fingerprint epoch semantics

The current `resolve_active_shared_slot_approvals` rejects any APPROVE event whose fingerprint differs from the one current fingerprint supplied to the resolver. This correctly fails closed for stale approval, but it also means a historical stale event remains in the append-only history and prevents the entire history from resolving under a newer fingerprint. The current event vocabulary has no explicit schedule-epoch transition/archive/revalidation event. Before building a service coordinator, specify how schedule changes invalidate only the affected approval(s), how fresh approvals can be issued without rewriting history, and how stale approvals can be revoked or superseded. Do not silently drop old events or reset the ledger.

### 9.2 Historical authorization provenance

The trust provider returns a policy version in `ApprovalAuthorizationDecision`, but `SharedSlotApprovalEvent` currently persists only `approver_id`, not issuer, immutable subject identifier, authentication method, or policy version. The resolver's allowlist is supplied externally. The service design must distinguish current permission to perform a new action from historical evidence that the original event was authorized under the policy version active at that time. A removed approver must not make legitimate historical records unverifiable, and current authorization must not be inferred from a historical allowlist.

### 9.3 Patient-data protection

Approval payloads contain patient identifiers. The SQLite prototype stores payload bytes without encryption. All test records are synthetic. Before any real patient identifiers are persisted, specify data minimization, encryption at rest, key custody, service/database ACLs, encrypted backups, retention, access auditing and breach recovery. Do not place real patient data in GitHub tests, source fixtures, logs or diagnostic output.

### 9.4 Store-to-ledger composition

The SQLite adapter accepts opaque bytes and does not itself parse or semantically validate `SharedSlotApprovalEvent` records. A future trusted service must canonicalize each event, verify event type/identity/timestamp/fingerprint and append it under the same authoritative trust boundary. The generic store passing tests is not proof that the approval domain rules are correctly composed.


## 10. Read-only Windows deployment preflight prepared

Added `Python/tools/diagnose_shared_slot_service_prerequisites.py` and `Tests/test_diagnose_shared_slot_service_prerequisites.py`. When the operator is next at the Windows PC, the command is:

```powershell
python Python/tools/diagnose_shared_slot_service_prerequisites.py
```

The diagnostic only checks Windows platform, elevated admin token, permission to open the Service Control Manager with create-service access (query handle only), ProgramData availability, presence of `sc.exe`, and whether pywin32 service bindings are importable. It does not install or change a service, create folders, inspect workbooks, or print account names/SIDs/paths. It is a feasibility preflight only, not a service installer and not proof that the service design is secure. Its CI tests use mocked probes and do not claim to verify the operator PC's actual rights.


### Exact-head CI result

The exact branch-tip run `46979394794` at `8c8f85773b71debafadc3329e09b509aed74b832` passed 4/4 jobs: Windows and Ubuntu full regression each **3,395 passed** (30/32 warnings respectively), and synthetic safety each **233 passed**. This verifies the current prototype and mocked read-only preflight on CI only. Actual Windows-PC permissions and deployment feasibility remain unverified until the operator runs the preflight on the target PC.


### Native Windows preflight CI verification

Added a Windows-only CI test that invokes the real read-only preflight probes on the Windows runner (admin-token query, Service Control Manager create-access handle open/close, ProgramData presence, `sc.exe`, and pywin32 module availability). Exact-head run `46979777200`, head `470c366da9403ca1a19e604e6ea5b6b875a7b41f`, passed 4/4 jobs:
- Windows full regression, including native preflight: **3,396 passed, 29 warnings**.
- Ubuntu full regression: **3,395 passed, 1 skipped, 31 warnings** (the Windows-only native probe is skipped).
- Synthetic safety: **233 passed** on Windows and Ubuntu.

This confirms the diagnostic executes on a Windows CI host without modifying services. It does not reveal the operator PC's permissions. Run the same command on the target PC before deciding whether local service deployment is feasible.
