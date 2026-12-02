# DIOMIL — Shared-slot approval event epochs and historical provenance
Date: 2026-12-02
Branch: `work/afternoon-medical-scope-20261115`
Status: design proposal / no event schema changes implemented

## 1. Problem statement

The current approval event model stores APPROVE and REVOKE events. Each APPROVE stores one schedule fingerprint. The current resolver receives one current fingerprint and rejects the entire event history if any historical APPROVE has a different fingerprint.

This is fail-closed, but it creates a lifecycle problem: after a legitimate schedule change changes the fingerprint, the old approval event remains in append-only history and blocks resolution under the new fingerprint. The current event vocabulary has no explicit schedule epoch transition, revalidation or archive marker. A service coordinator cannot safely append a new approval without a defined history transition.

A second gap is historical authorization provenance. The trust provider returns issuer, immutable subject ID, authentication method, and policy version, but the persisted approval event currently retains only a single `approver_id` string. That is insufficient to reconstruct which authenticated principal and which policy decision authorized a historical event after policy changes.

## 2. Recommended schedule-epoch model

Treat a schedule fingerprint as an epoch identifier, not as a global equality condition across every historical event.

Introduce a trusted `EPOCH_START` (or equivalently named) event with:
- unique event ID;
- previous epoch fingerprint;
- new effective schedule fingerprint;
- effective schedule revision or source snapshot identifier;
- timezone-aware timestamp;
- trusted service issuer and service identity;
- reason code (schedule changed, approved revalidation, migration);
- authenticated service signature/checkpoint evidence.

The trusted approval service must append the epoch transition before it accepts any approval against the new fingerprint.

### Resolver rules

1. The event history is always validated in full: canonical schema, unique IDs, chronological order, hash chain, valid actor evidence and valid event references.
2. The first epoch is established by a trusted genesis/initialization event or a versioned migration record.
3. An `EPOCH_START` closes the prior epoch and establishes the only fingerprint accepted for subsequent APPROVE events.
4. An APPROVE event must match the active epoch fingerprint at its position in the event stream.
5. On transition to a new epoch, approvals from older epochs remain in immutable history but are no longer active. They are not deleted or rewritten.
6. A REVOKE event may reference an approval from the current or a prior epoch, but it must match the original event's epoch and original approver rule. Revoking a stale approval is an audit action; it does not reactivate or alter current-epoch approvals.
7. At resolution time, the final active epoch fingerprint must equal the fingerprint of the current fully resolved schedule. If not, fail closed and require the service to append a valid epoch transition.
8. Only approvals in the final current epoch can be active. Duplicate active approvals are checked within that epoch.

This permits new approvals after legitimate schedule changes while preserving all old events and retaining fail-closed behavior if the epoch transition is missing or forged.

## 3. Alternative rejected: silently ignore stale approvals

Simply filtering out old fingerprints without an explicit epoch event is not recommended. It would make a change in the supplied current fingerprint silently alter which historical approvals count, without a corresponding auditable event explaining who/what accepted the new schedule state.

## 4. Historical authorization evidence

A future event schema should persist structured principal and authorization evidence rather than a display string:

- `approver_issuer`: stable identity-provider issuer;
- `approver_subject_id`: immutable provider-native subject (for Windows, SID obtained from the authenticated caller token);
- `authentication_method`: provider assertion type;
- `authorization_policy_version`: exact protected policy version evaluated;
- `authorization_decision_id` or signed decision reference;
- `action`: APPROVE, REVOKE, or trusted epoch transition;
- `authorized_at`: timezone-aware provider/service timestamp.

Current authorization and historical validation are distinct:
- Current policy decides whether the principal may perform a new action now.
- Historical evidence establishes whether the original event was authorized under the policy active when it was committed.
- Removing a person from the current approver policy must block future actions but must not erase or invalidate legitimate historical events.
- The event history must not infer identity or authorization from workbook fields, display names, typed initials, or free-text provenance.

If the identity provider cannot issue a durable signed decision, the trusted approval service must persist a canonical policy snapshot/version reference and a service-authenticated decision receipt under its own trust boundary.

## 5. Patient-data protection

Approval events may contain patient IDs and treatment classes. Before production:
- minimize patient data to the exact identifiers required to bind the approved slot;
- encrypt sensitive event payloads at rest using authenticated encryption;
- keep encryption keys under the trusted service identity, not in Excel, source code, environment variables or user profile files;
- encrypt backups and test restore procedures;
- ensure the hash chain covers the exact persisted ciphertext bytes and that decryption/authentication failure denies approval resolution;
- prevent patient identifiers from appearing in logs, test fixtures, CI output or exception text;
- define retention, access auditing, key rotation and breach recovery.

The current SQLite prototype stores opaque payload bytes in plaintext and is not acceptable for real patient IDs.

## 6. Required migration plan

Do not change the existing schema in place without a versioned migration. A future migration must:
1. preserve every existing event byte-for-byte in an immutable legacy segment;
2. record a trusted migration/genesis event that binds the old ledger head and current schedule fingerprint;
3. map historical `approver_id` values only when a trusted identity registry can unambiguously resolve them;
4. mark unresolved legacy actor provenance as legacy/unverified, not silently trusted;
5. require explicit re-approval for active shared slots where historical identity/policy evidence cannot be established;
6. verify the migrated event history and store checkpoint before any new action is enabled;
7. provide rollback/recovery that never rewrites or truncates the original history.

## 7. Acceptance tests required before service integration

- schedule changes invalidate only prior-epoch approvals, not the integrity of the history;
- missing or malformed EPOCH_START prevents new approvals;
- forged epoch transition or wrong service identity fails closed;
- new approvals after a valid epoch transition resolve correctly;
- stale approvals remain visible in history and cannot become active again;
- revocation of a prior-epoch approval is auditable and cannot affect a different approval;
- current policy denial blocks a new action;
- policy-version changes do not retroactively invalidate correctly authenticated historical events;
- unknown/unverifiable historical actors are marked legacy/unverified and do not authorize actions;
- altered/deleted ciphertext, wrong key, missing key or failed AEAD tag denies resolution;
- migration preserves the legacy event bytes and verifies the old and new heads;
- backup restore and service crash recovery preserve the epoch and authorization evidence.

## 8. Current state

No code or event schema has been changed for this proposal. The existing resolver behavior remains fail-closed and unchanged. The SQLite store remains a prototype only. This design must be reviewed against the intended operational policy before implementation. Grouped Save and shared-slot approval actions remain disabled.
