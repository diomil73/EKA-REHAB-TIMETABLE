# DIOMIL — Shared-slot approval scope reconciliation
Date: 2026-12-01
Branch: `work/afternoon-medical-scope-20261115`
Reviewed executable/test HEAD: `482f50c3a0036d79b2df600d4371b7ae56e2792b`
Review type: read-only requirements/source audit.

## Existing explicit approval mechanisms

### Trial admission
`Python/rehab_excel/trial_admission_gate.py` already defines an exact-membership shared-provider approval mechanism for the isolated trial-admission workflow:
- optional local-only worksheet: `ΕΓΚΡΙΣΕΙΣ_ΚΟΙΝΩΝ_SLOTS`;
- exact headers: `Therapist | Weekday | StartTime | PatientIDs | Decision`;
- decision: `APPROVED_SHARED`;
- approval must match the exact current patient-ID member set for the same normalized provider, weekday and start time;
- missing, stale, partial, duplicated or malformed approvals block admission.

This is meaningful prior art, not a blank-page design problem. However, the source docstring and module scope make it a **trial admission gate**. It is not called by the Patient Program bridge, UserForm or native grouped transaction.

A further role caveat prevents direct reuse: the current admission gate builds shared-provider groups from every nonblank `therapist_name`, without including a provider-role/treatment-class field in its approval key. Patient Program's current source contract says optional Εργο/Λογο/Ψυχ names are display metadata and must not automatically be interpreted as exclusive physiotherapist reservations. Therefore the trial-admission worksheet and parser cannot be copied unchanged into the morning grouped-save path.

### Afternoon schedule
`Python/rehab_excel/afternoon_shared_slot_gate.py` provides another exact-member approval model, with synthetic tests. It is explicitly afternoon-only, validates ΦΘ rows, applies the established 45-minute overlap policy, requires exact member sets for simultaneous same-provider/day/start slots and rejects staggered overlaps. It performs no Excel writes and has no morning-program integration. Its policy is useful design precedent, not automatic authorization for morning slots.

## Relevant operational requirements

- `Documentation/CAPACITY_RULES.md`: physiotherapist capacity is six distinct occupied clock timeslots/day and student capacity five. Capacity counts distinct clock times, not patient rows. A shared slot can count once for capacity, but a same-provider/time/day double booking remains a separate scheduling conflict.
- `Documentation/PERMANENT_ASSIGNMENT_CAPACITY.md`: same therapist + same weekday + same time across different patients is a conflict; complementary day patterns can share the same visual therapist/time cell.
- `Documentation/DEMO_LIFECYCLE_AND_ROSTER_REQUIREMENTS_20261112.md`: intended clinical group appointments may be legitimate; exact-member shared-slot approvals were introduced for the trial-admission workflow. They do not automatically certify all source co-locations.
- Master Guide §§4.290-A and 4.294: historical approved-shared/over-capacity aggregates are not permission for a new recurring appointment; provider-resource ownership must be explicit first.

These requirements are consistent when interpreted as two independent checks:
1. **Capacity:** count a genuinely shared clock slot once.
2. **Conflict/authorization:** allow it only when the exact patient membership and provider/resource role are explicitly approved; otherwise block it.

## Safe design direction for Patient Program

Do not wire either existing gate directly into Grouped Save. A future morning recurring approval contract should preserve exact membership semantics but add enough identity to avoid conflating different provider roles. At minimum its approval key must bind:
- provider/resource identity and role (not just a display string);
- weekday and exact start time;
- exact current PatientID member set;
- treatment/resource class and applicable duration/overlap semantics;
- an explicit approval decision and source/provenance.

The validator must build the effective all-patient schedule using the weekly-over-legacy overlay, distinguish actual resource-owning treatments from optional display metadata, reject staggered interval overlaps unless a separately approved policy explicitly covers them, and reject stale/partial/duplicate approvals. The Robot persisted-provider meaning remains separately unresolved and must not be guessed.

No existing local-only approval sheet should be assumed to exist in the demo workbook. Do not create or populate a new approval worksheet in a patient-care workbook as part of this source-only review.

## Current decision boundary

This audit does not claim that a morning shared-slot policy is approved. It identifies exact, tested admission/afternoon patterns that can inform a role-aware Patient Program contract. Until the role-aware recurring policy and Robot resource semantics are explicit:
- cross-patient provider validation remains unintegrated;
- Grouped Save remains disabled;
- no shared slot is authorized merely because it appears in historical data or a different workflow's approval sheet.

No code, tests, VBA, workbook or patient data changed.


## 2026-12-02 — Operator confirms the exact morning shared-slot exception rule

The operator explicitly reconfirmed the previously documented exact-member model:
- Default rule: the same physiotherapist/resource cannot serve two different patients in an overlapping recurring interval on an overlapping weekday.
- Exception: the operator may explicitly approve **exactly two (or the explicitly named set of) patients at the exact same start time**, with the same provider/resource identity and role, on the specifically approved weekdays.
- Approval is bound to the exact current PatientID member set. Adding/removing/replacing a patient, changing provider/resource, changing role/treatment class, changing start time or changing approved weekday invalidates the approval and returns the case to the default conflict rejection.
- This is not a blanket permission for that therapist, those patients or other hours.
- Staggered starts / partial interval overlaps remain rejected even if the operator approved a same-time shared slot. The approval is for the exact shared clock slot, not a general overlap waiver.
- Capacity accounting is separate: an explicitly approved shared clock slot counts once as one occupied clock timeslot, while all involved patient rows remain represented.

This confirms the policy direction already described in this document and in the afternoon exact-member precedent. It does not mean the existing trial-admission or afternoon worksheet is already wired or can be copied unchanged into morning Patient Program. A role-aware approval record and validator must be implemented and tested independently. The operator's Robot decision A also applies: a named Robot provider reserves physiotherapist capacity, and therefore participates in this same conflict/approval model.

No shared-slot approval data was created or changed. No production workbook, patient data, UserForm or transaction wiring was changed by this policy confirmation. Grouped Save remains disabled.


## 2026-12-02 — Isolated morning recurring approval primitive added (not integrated)

Added `Python/rehab_core/recurring_shared_slots.py` and focused tests `Tests/test_recurring_shared_slots.py`.

The pure review primitive:
- considers only `ΦΘ` and `Ρομποτικό` entries with a named provider as physiotherapist-resource bookings;
- expands day patterns into exact weekdays;
- requires approval keyed by normalized provider identity, exact weekday, exact start time, resource role, and duration;
- requires the exact current patient-ID member set;
- rejects missing, stale, duplicate or mismatched approvals;
- rejects staggered/partial interval overlaps and same-start duration mismatches even if a same-time approval is supplied;
- performs no workbook I/O and is not called by UserForm, bridge or grouped transaction.

Implementation commit: `ce7a22193228a7ad89e8adcfcc4d9025170c21d9`.
Focused test commit: `7279d84e842dc2526bae9870dcc60d142e48c107`.

**Verification status:** the new tests have not yet been executed locally or confirmed by CI. Treat the primitive as unverified. It does not persist approval records, identify an approval source/provenance, or prove that capacity is counted once. It must not be wired into Grouped Save until the operator runs the focused tests and a code review confirms the exact semantics. The afternoon gate remains separate and unchanged. Production workbook, VBA, UserForm and grouped transaction were not modified.


## 2026-12-02 — Test-source review after operator reported focused-suite failure

The operator reported that the focused pytest command exited nonzero, but did not provide the pytest failure body. Source review independently identified one deterministic invalid test assumption: the original duration-mismatch test paired `ΦΘ` with `Ανακλινόμενο`, which is outside the physiotherapist resource-owning set and is therefore correctly filtered out before shared-slot comparison. The test did not exercise a duration mismatch between two resource bookings.

Corrected the test to instead verify that an approval carrying a stale/wrong duration (30 minutes against the actual slot duration) is rejected. Test correction commit: `ba8f565f7f5231ff7b460fa5352668871d06829e`.

**Important:** this correction does not establish that the full focused suite passes. The exact operator pytest failure output remains unavailable, and the corrected tests have not been run. Other failures may remain. Do not print a GREEN marker unconditionally after a failed pytest command; preserve and inspect the actual pytest exit code. Next operator run should sync the latest branch and execute the two focused files, capturing full output and exit code. No production workbook, VBA, UserForm or grouped transaction changed.


## 2026-12-02 — Focused tests pass; approval evidence contract hardened (not integrated)

The operator reports the focused command `Tests/test_recurring_conflicts.py Tests/test_recurring_shared_slots.py` completed with **29 passed in 1.59s**, actual pytest exit code **0**, on local HEAD `456eba22aa86edc2adb104cd92a007b48543a95d`. This verifies the pre-hardening isolated implementation and the Robot resource-ownership regression tests. It does not verify subsequent source changes below.

A read-only review found the initial approval object did not bind the required treatment/resource class, explicit `APPROVED_SHARED` decision, or approval provenance. The pure validator was hardened to require:
- exact treatment-class set as part of the approval match (e.g. mixed `ΦΘ` + `Ρομποτικό` requires both classes in the approval);
- explicit decision `APPROVED_SHARED`;
- nonblank provenance reference;
- strict integer duration (Boolean values are rejected).

Focused tests were added for changed treatment-class membership, non-approved/missing-provenance records, and Boolean duration rejection. The Robot mixed-class positive case now supplies the exact two-treatment set. Code/test commits: `720447bec682c38debadfceb237942334d69862e`, `00c20a1fea46006e794ed6bdb53e8f366415d5f5`, `c71956a2cd63cdff98c2c641606e7d79fe337315`.

**Verification boundary:** these hardened changes have NOT yet been run on the operator's PC, and their GitHub Actions status is not yet confirmed. The prior 29-pass result does not cover them. The primitive remains pure and isolated: no approval sheet/persistence, no UserForm, bridge or grouped transaction integration, and no capacity accounting proof. Grouped Save remains disabled. Next PC action: sync current branch tip with tracked-cleanliness and untracked-path collision checks, then rerun the same two focused files. Preserve full output and actual exit code. Only after GREEN should further integration work begin.


## 2026-12-02 — Hardened focused suite GREEN on operator PC and CI

Operator reports `HARDENED_SHARED_SLOT_TESTS=GREEN` after syncing the hardened branch and running the focused recurring-conflict/shared-slot test selection. This is the first operator confirmation covering the strengthened approval contract (exact treatment-class set, explicit decision, provenance field and strict integer duration). The earlier 29-pass count belongs to the pre-hardening code and is not reused.

Exact executable commit: `c71956a2cd63cdff98c2c641606e7d79fe337315`. Exact GitHub Actions run `46963948849`: **4/4 jobs SUCCESS**. Full Python regression: **3,263 passed** on Windows and **3,263 passed** on Ubuntu. Synthetic safety jobs also succeeded on both operating systems. This is source/test CI evidence plus operator focused-test confirmation; it is not Excel COM, approval-sheet persistence, bridge/UserForm integration or operational acceptance.

The live branch subsequently contains two documentation-only commits. No executable changes were made after the tested code/test commit. The isolated approval primitive remains unconnected to `read_base_schedule()`, bridge, UserForm and Grouped Save. The next safe development step is a read-only/source-only design and tests for a canonical approval-record parser/source contract, including duplicate/stale/unknown-field rejection and exact treatment-class/provenance semantics. Do not assume an approval worksheet already exists in any workbook or create/populate one in a patient-care workbook. Before any runtime integration, define how an authorized approval is recorded, reviewed, invalidated and audited, and how the effective all-patient schedule (weekly-over-legacy overlay) is supplied. Grouped Save remains disabled.


## 2026-12-02 — Canonical approval-record parser added; verification pending

Following operator GREEN and 4/4 CI for the isolated approval validator, added a pure parser `parse_recurring_shared_slot_approvals()` and canonical field contract `APPROVAL_RECORD_FIELDS`. Each nonblank record must contain exactly:
`Therapist | Weekday | StartTime | DurationMinutes | PatientIDs | ResourceRole | TreatmentClasses | Decision | Provenance`.

The parser:
- rejects missing or unexpected fields;
- requires exactly one weekday;
- accepts minute-precision time values only;
- requires strict integer duration (Boolean is not accepted);
- parses exact semicolon-separated PatientID and treatment-class sets, rejecting empty/duplicate tokens;
- delegates role, treatment-class, decision and provenance validation to the immutable approval contract;
- skips wholly blank rows and performs no workbook I/O.

Added focused tests for valid parsing, blank-row handling, every missing field, unexpected field, malformed member/treatment sets, multiple weekdays, non-minute time, invalid decision/provenance and role, and Boolean duration. Code commits: `4a4e1e71923fce148a9d2017288d15df33dbb0b4`, `298b6cfc4d6c288a07de169d09dc597b4a110eee`; test commit: `a4caa92bb97e4b132531aec7161bf0eb0c7cf414`.

**Verification status:** parser/tests have NOT yet been run on the operator PC or confirmed by CI. The previous `HARDENED_SHARED_SLOT_TESTS=GREEN` and 3,263-test CI belong to the earlier commit `c71956a2cd63cdff98c2c641606e7d79fe337315`, not this parser addition. Next PC action after safe fast-forward to the exact latest branch HEAD: run only `Tests/test_recurring_shared_slots.py` and `Tests/test_recurring_conflicts.py`, capture full output and actual exit code. This parser is a data-contract primitive only; it is not connected to a workbook sheet, bridge, UserForm or Grouped Save. No approval worksheet should be created/populated in a patient-care workbook. Grouped Save remains disabled.


## 2026-12-02 — Approval-record review seam and canonical identity hardening

Extended the pure parser stage with:
- `review_recurring_shared_slot_records(entries, records)`, a single entry point that parses canonical records and immediately checks them against the supplied effective recurring entries;
- rejection of patient IDs with surrounding whitespace and case-fold-equivalent duplicate patient IDs, preventing ambiguous membership sets;
- tests for the composed parser-to-review path, missing approvals, and noncanonical/duplicate patient identifiers.

Code commit: `639faab66f875e4dc7dd79dfdea67f8a6c6e2203`; test commit: `62fb6b52610cbde4adafb70d6e0a20fbd07e6591`.

The operator reports `APPROVAL_PARSER_TESTS=GREEN` for the preceding parser commit. This newer identity-hardening/composed-review change is a distinct delta and is **not yet operator-tested**. GitHub Actions run `46965601413` was queued at the time of this checkpoint; await its full completion and inspect every job plus full-regression counts before treating it as CI GREEN.

The review seam still accepts entries and approval records as inputs. It does not read or create a workbook worksheet, authenticate the approver, persist approval provenance, or connect to the bridge/UserForm/Grouped Save. A durable approval-record source and authorized approval workflow remain open design gates. No patient-care workbook was changed. Grouped Save remains disabled.


## 2026-12-02 — Operator confirms composed shared-slot review GREEN; parser canonicalization tightened

The operator reports `SHARED_SLOT_REVIEW_TESTS=GREEN` after syncing and running the focused recurring shared-slot/review test selection. This covers the composed `review_recurring_shared_slot_records(entries, records)` entry point and the identity-hardening delta at that point.

GitHub Actions run `46965601413` subsequently completed **4/4 jobs SUCCESS**. Complete Python regression: **3,286 passed** on Windows and **3,286 passed** on Ubuntu; both synthetic safety jobs succeeded.

A further source review identified fail-open canonicalization details in the parser: semicolon tokens were stripped before validation, case-fold-equivalent duplicate tokens could pass the token helper, and time/datetime objects with seconds or microseconds were silently truncated. Tightened the parser to reject surrounding whitespace in tokens, case-fold duplicates, and sub-minute time objects. Added targeted tests for patient/treatment token canonicalization and time/datetime precision.

Latest strictness commits: implementation `771153a464f02e741a21119733fd22d7110307e8`; tests `f649cba2b06cf474b6b37b55d2e45be24e586913`, cleanup `519d562395eaa9dd5258617295d1c5bb2c327320`.

**Verification boundary:** operator GREEN and 3,286-pass CI apply to the immediately preceding composed-review version, not these newest parser strictness changes. No workflow run was returned for the newest commits when checked. Next PC gate is safe fast-forward to the exact branch tip, then run only `Tests/test_recurring_shared_slots.py` and `Tests/test_recurring_conflicts.py`, recording full output and actual exit code. This remains a pure parser/review primitive: no worksheet persistence, approver authentication, Excel reader integration, bridge, UserForm or Grouped Save. No patient-care workbook changed. Grouped Save remains disabled.


## 2026-12-02 — Read-only audit of existing approval persistence precedents

Reviewed the actual source and synthetic tests for:
- `Python/rehab_excel/trial_admission_gate.py` and `Tests/test_trial_admission_gate.py`;
- `Python/rehab_excel/afternoon_shared_slot_gate.py` and `Tests/test_afternoon_shared_slot_gate.py`.

### What already exists

The trial-admission review format has an optional local-only `ΕΓΚΡΙΣΕΙΣ_ΚΟΙΝΩΝ_SLOTS` worksheet with the five-field contract:
`Therapist | Weekday | StartTime | PatientIDs | Decision`.
Its admission gate validates exact patient membership, provider, weekday and start time, and rejects stale, partial, duplicated or malformed approvals. The afternoon gate has a separate in-memory exact-membership approval model and edit-plan review. These are useful precedents and have their own distinct scopes.

### Why neither can be wired unchanged

The morning Patient Program approval contract intentionally requires more dimensions: provider/resource identity, resource role, weekday, exact start, duration, exact PatientID set, treatment/resource class, explicit `APPROVED_SHARED` decision and provenance. The trial worksheet lacks role, duration, treatment class and provenance. The afternoon model is afternoon-only and does not persist approvals. Reusing either as-is would silently weaken the morning approval contract or conflate distinct workflows.

### Persistence design decision (source-only; no workbook action)

Do not create a worksheet in a live/patient-care workbook yet. First specify a persistence adapter contract independent of Excel, with:
1. a canonical immutable approval record (the parser schema already exists);
2. a distinct approval event identity and version/revision;
3. approver identity and authorization source (the current `Provenance` text field is not authentication);
4. effective-from / recorded-at timestamp and revocation/supersession state;
5. exact schedule fingerprint or enough canonical fields to detect stale membership/provider/day/time/duration/treatment-class changes;
6. duplicate detection and append-only audit history; revocation must invalidate the approval rather than silently delete evidence;
7. a fail-closed read interface that returns current active approvals only, while retaining revoked/superseded events for audit.

The parser currently checks a canonical data shape but does not authenticate who approved, prove when approval was made, persist or revoke it, or identify a trusted source. Those capabilities must not be inferred from a nonblank `Provenance` string.

### Next safe implementation step

Build and test a pure, storage-independent approval event model and reducer:
- create/validate an approval event;
- supersede/revoke an event without erasing its history;
- resolve active approvals for a supplied effective schedule fingerprint;
- reject duplicate event IDs, duplicate active approval keys, unknown event types, malformed timestamps, unauthorized/missing approver identity, and stale schedule fingerprints.

Only after that contract is independently tested should we choose a storage adapter. Excel sheet layout and native VBA/COM integration remain later, separately gated work. This audit changed documentation only; no workbook, VBA, Patient Program, bridge, UserForm or Grouped Save was touched. Grouped Save remains disabled.


## 2026-12-02 — Approval ledger authority and identity hardening

After the first append-only ledger CI completed 4/4 SUCCESS, a further source review tightened two event-history boundaries:

- Event IDs are unique case-insensitively, and revocation targets resolve case-insensitively while reports preserve the original event-ID spelling.
- A revocation can be issued only by the same approver who created the approval event. This is the conservative default until a separately authenticated administrator/override role is designed. Merely belonging to the general authorized-approver allowlist does not grant cross-user revocation authority.
- Event type is type-checked before membership validation, so malformed unhashable values fail through the domain validation error rather than leaking a Python TypeError.

Added synthetic tests for case-insensitive duplicate event IDs, original-approver-only revocation and preservation of original event-ID spelling. Implementation commits: `1e6c681b870265f4abc000e961fdf8738acf21e1`, `aa98301b75b32104a4de417fc433b49b1d96be37`, `cadd96b7600eb47c83236eda8dd1c9ec36a8bf17`; tests commit: `c935db445d94f226dcc7b2572a04734fe85f3d63`.

**Verification boundary:** the earlier ledger CI run `46968204065` (4/4 SUCCESS) covered the initial ledger, not these newest changes. A new synthetic CI run `46969452137` was in progress when this note was written. Operator local focused tests have not yet been run against the new event-ID/revocation changes. Next PC gate: safely sync to latest branch tip, then run `Tests/test_shared_slot_approval_ledger.py` and `Tests/test_recurring_shared_slots.py`; preserve full output and actual exit code. The policy is intentionally conservative: only the original approver can revoke. Any administrator override requires a distinct trusted role contract and tests.

The ledger still accepts a caller-supplied schedule fingerprint and authorized-approver allowlist. It does not generate/verify a canonical fingerprint from the authoritative effective all-patient schedule, authenticate the allowlist source, or persist events. Those remain explicit integration gates. No Excel/VBA/workbook/bridge/UserForm/Grouped Save integration. Grouped Save remains disabled.


## 2026-12-02 — Approval ledger authority hardening CI GREEN; effective-schedule fingerprint primitive added

The authority/identity hardening test commit `c935db445d94f226dcc7b2572a04734fe85f3d63` completed GitHub Actions run `46969452137`: **4/4 jobs SUCCESS**. Full Python regression: **3,313 passed** on Windows and **3,313 passed** on Ubuntu; both synthetic safety jobs succeeded. This covers case-insensitive event-ID uniqueness and original-approver-only revocation.

Continued with a deterministic read-only fingerprint helper, `fingerprint_effective_shared_slot(entries, approval)`. It requires the caller to supply the fully resolved all-patient schedule after the weekly-over-legacy overlay; verifies that the exact approved member set and treatment classes exist at the exact provider/day/start/duration; and hashes the matching provider/day resource-owning entries whose intervals overlap the approved slot. It is explicitly an invalidation token, not proof of conflict-free scheduling or proof that the supplied entries are authoritative. Added tests for order independence, patient-membership mismatch and invalidation when a new overlapping resource booking appears.

Implementation commit: `9e9c7e0e109cfd3fc87b02df6079ddd54c64040f`; tests commit: `1b702abdc946b157964d8de3ac7fb3872c94bc68`.

**Verification boundary:** the 3,313-pass CI run predates the new fingerprint helper/tests. GitHub Actions run `46969752161` was queued when this note was written. Operator local focused tests also remain pending for the newest ledger changes. Next PC gate: safely sync to current branch tip, then run only `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`; preserve full output and actual exit code. The fingerprint helper must be used only with a trusted effective schedule source and paired with the full recurring shared-slot validator. Still no persistent storage, trusted identity adapter, workbook/VBA/bridge/UserForm/Grouped Save integration. Grouped Save remains disabled.


### CI completion update — fingerprint helper verified

GitHub Actions run `46969752161` completed **4/4 jobs SUCCESS** after the fingerprint implementation and tests. Full Python regression: **3,316 passed** on Windows and **3,316 passed** on Ubuntu; both synthetic safety jobs succeeded. This verifies the new deterministic fingerprint helper and its focused tests at CI level.

The remaining immediate verification gate is operator-local focused testing on the synchronized PC checkout. The latest source/test commits are `9e9c7e0e109cfd3fc87b02df6079ddd54c64040f` and `1b702abdc946b157964d8de3ac7fb3872c94bc68`; documentation checkpoints follow. This does not yet verify the local PC environment or any Excel/COM integration.


### Operator PC focused verification — 2026-12-02

The operator reports the focused command covering `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py` completed with **86 passed in 1.73s**, actual pytest exit code **0**, and `SHARED_SLOT_FINAL_FOCUSED_TESTS=GREEN`. This is the first operator-PC confirmation for the effective-schedule fingerprint helper and the current three-module approval/conflict selection. It is not Excel COM, persistent storage, trusted approver authentication, bridge/UserForm integration or operational acceptance.

The exact branch tip at this checkpoint is documentation commit `5e953f9f6b7b22750fb96dc5ce4c225a2bfd4c68`; the fingerprint executable/test commits are `9e9c7e0e109cfd3fc87b02df6079ddd54c64040f` and `1b702abdc946b157964d8de3ac7fb3872c94bc68`. Exact CI run `46969752161`: 4/4 SUCCESS, **3,316 passed** on Windows and **3,316 passed** on Ubuntu; synthetic safety succeeded on both.

Next source-only hardening candidate: define a versioned canonical event-history encoding/decoder (and tamper-evident chain if its contract can be made deterministic) with strict schema, duplicate/unknown-field rejection, round-trip and corruption tests. It must remain explicit that hashes detect accidental/unauthorized edits only when the trusted head is protected; they do not authenticate the approver or make a local workbook a secure store. No Excel worksheet/persistence adapter should be connected until the trusted identity source, storage ownership, atomic append semantics and recovery policy are specified. Grouped Save remains disabled.


## 2026-12-02 — Versioned tamper-evident event-history codec added (verification pending)

After the operator's 86-pass focused GREEN, added a storage-independent JSON codec to `shared_slot_approval_ledger.py`:
- schema-versioned envelope with exact required fields;
- canonical JSON representation for each event payload;
- sequential SHA-256 chain linking each event to the previous hash, plus a head hash;
- strict field-set checks at envelope, event, record and approval levels;
- duplicate JSON object-key rejection and case-insensitive duplicate event-ID rejection;
- strict decode back into immutable approval/revocation event objects;
- empty-history support and round-trip determinism.

Tests cover approval/revocation round-trip, empty history, event payload tampering, truncation/head mismatch, unknown envelope/event fields, duplicate JSON keys, modified chain links and duplicate event IDs at serialization.

Implementation commit: `08ad7bc2c948910da556817ad5ed628c7e8bb4bd`; tests commit: `0a0cead1662837a035f3923b4f7b67f7383ab25c`. GitHub Actions run `46970835948` was in progress when this note was written; do not treat this codec delta as verified until all four jobs complete successfully and the full-regression counts are inspected. Operator PC focused tests for this new codec are also pending.

**Security boundary:** a plain SHA-256 chain is tamper-evident only if the expected head hash is retained independently in a trusted location. Anyone able to rewrite the entire file and its head can recompute the chain. It is not a digital signature, approver authentication, authorization, secure storage, atomic append, crash durability or a workbook persistence adapter. No Excel/VBA/workbook/bridge/UserForm/Grouped Save integration. Grouped Save remains disabled.


### Codec CI failure and narrow correction — 2026-12-02

The first codec CI run `46970835948` exposed a real import defect: the decoder constructed `RehabWeekday` but the module imported only `parse_day_pattern`. Ubuntu full regression reported **2 failed, 3,323 passed**; both failures were the codec round-trip and chain-link tests, each failing with `NameError: RehabWeekday is not defined`. Synthetic safety jobs were GREEN. This run is FAILED and must not be reported as a successful codec verification.

Applied the narrow source correction by importing `RehabWeekday` alongside `parse_day_pattern`. Fix commit: `a11a94d9d31db1e8a730546be6747d00adc51ac1`. The corrected codec remains **UNVERIFIED** pending a fresh exact-HEAD full CI run and operator-PC focused tests. No tests were weakened or removed.


## 2026-12-02 — Event-history codec CI GREEN; operator PC verification pending

Exact-HEAD GitHub Actions run `46971616709` for commit `645d46f4c3e23bc54de4abdb705bd628a85811ea` completed **4/4 jobs SUCCESS**. Full Python regression: **3,325 passed / 31 warnings on Windows** and **3,325 passed / 31 warnings on Ubuntu**. Both synthetic safety jobs passed. The second codec CI failure was corrected narrowly by importing `time` alongside `datetime` in `shared_slot_approval_ledger.py`; no test was removed or relaxed.

**Next operator PC gate:** sync safely to exact HEAD `645d46f4c3e23bc54de4abdb705bd628a85811ea` using the collision-guarded fast-forward procedure in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`, then run only `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`. Preserve complete pytest output and actual exit code. The prior 86-pass operator result predates the event-history codec and is not evidence for this codec.

The event-history codec is still a pure in-memory/canonical JSON model. SHA-256 chaining detects alteration only relative to a trusted independently protected head; it is not an authenticated signature and does not provide durable or tamper-proof storage by itself. Caller-supplied approver allowlist still requires a protected identity/authorization source. No worksheet persistence, storage ownership, atomic append/recovery policy, Excel adapter, VBA, bridge, UserForm or Grouped Save integration exists. Keep Grouped Save disabled.


## 2026-12-02 — Operator PC verification of canonical event-history codec GREEN

Operator safely synchronized to the current branch tip (`SYNC_STATUS=GREEN`) and ran exactly `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`: **95 passed in 1.26s**, actual pytest exit code **0**, marker `SHARED_SLOT_APPROVAL_FINAL_TESTS=GREEN`. This verifies on the operator's PC the current pure-Python approval ledger, effective-schedule fingerprint, recurring shared-slot validator/conflict checks and the versioned canonical event-history serializer/parser, including the targeted corruption and schema tests.

This result closes the focused local verification gate only. It does not prove a trusted identity provider, authenticated approver, durable storage, independent trusted head protection, atomic append, crash recovery, Excel worksheet persistence, VBA/bridge/UserForm integration or operational acceptance. The SHA-256 chain remains tamper-evident only relative to a separately protected expected head. No production workbook, patient data or Excel integration was changed. Grouped Save remains disabled.

**Next safe work:** source-only design specification for (1) a protected approver identity/authorization adapter and (2) a durable append-only store with exclusive ownership, atomic commit, independently protected head/checkpoint, corruption detection and deterministic crash-recovery policy. Define interfaces and failure semantics first; then add synthetic tests. Do not select a workbook worksheet as the trusted identity source, and do not implement persistence inside the patient-care workbook until the threat model and storage ownership are approved.
