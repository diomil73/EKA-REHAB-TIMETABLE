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

## 17 Dec: Native journal persistence acceptance and direct source call graph

**Operator PC source-evidence upgrade:** Both disposable native journal traces returned exit code **0**, `SYNTHETIC_JOURNAL_NATIVE_PERSISTENCE=GREEN`, `PRODUCTION_APPLY_INVOKED=NO`. NORMAL: PREPARED → INPUT_AND_LEDGER_COMMITTED → PROJECTIONS_VERIFIED → REPLACEMENTS_RESOLVED. PENDING: same sequence with PENDING_OPERATOR_DECISION before REPLACEMENTS_RESOLVED. This closes **only** the fictional journal Save/Close/read-only-reopen storage subgate, not the full lifecycle with real phase effects, COMPLETE, FAILED/ROLLED_BACK, or native rollback. Exact reusable code/test CI run `50139029627`: 4/4 SUCCESS. Do not repeat the two passing PC tests.

**Source-level transactional ownership map (verified on active GitHub branch):**

| Direct caller or definition | Current source | Consequence before refactor |
| --- | --- | --- |
| `ApplyDailyInputPreview` → `ApplyValidatedDailyInputPayload` → `RefreshOperationalViews` → `ResolveDailyReplacementsInPlace` → `RefreshOperationalViews` | `daily_input_action_vba.py`, VBA lines 86–111 | Outer `SaveCopyAs` snapshot at 91, then final `Save` at 111. Inner methods may already persist. |
| `ApplyValidatedDailyInputPayload` | `daily_input_action_vba.py`, lines 166–275 | Independently takes patch backup, writes and saves; rollback is local to patch rows, not full-operation. |
| `ResolveDailyReplacementsInPlace` → `PersistReplacementPayload` → `ApplyValidatedDailyInputPayload` (when final patches) | `global_replacement_action_vba.py`, lines 12–43, 130–242 | Nested `Save` at 35/208, nested `SaveCopyAs` at 175, patch re-entry at 200. |
| `PersistReplacementPayload` → `RestoreReplacementTransaction` | `global_replacement_action_vba.py`, lines 221–239 and 375–432 | Local copy-back then `Save`; deliberately enters `RecoveryUnverified`, not operation-level verified rollback. |
| `RefreshOperationalViews` → `ApplyMasterView` | `daily_input_action_vba.py`, lines 291–307; `master_toolbar_vba.py`, line 65 | Actual source contains no `RenderTherapistWorkloadStrip` call here; historical 16 Dec handoff suspected one. Confirmed current refresh only invokes `ApplyMasterView`, and does not establish independent disk readback of therapist projection. |
| `DailyInputJournalApplyEnabled()` | `daily_input_journal_vba.py`, lines 82–86 | Returns `False`; must stay that way throughout source/native diagnostics. |

**Required next engineering boundary:** Before functional demo Apply, remove the competing inner durable save/rollback ownership from an outer transaction path while keeping the legacy gate locked. Create explicit internal adapter results and one outer durable decision/recovery coordinator; ensure no phase is proclaimed successful before independent workbook business-effect verification. Do not confuse the fictional phase labels in the journal COM diagnostic with actual business-effect receipt evidence. This call graph covers the direct active Python-embedded VBA modules inspected above; it is not an exhaustive audit of every exported form or installed VBA component.

## 17 Dec: Applied archive verifier integration (source-only, non-authorizing)

- `Python/rehab_excel/daily_input_applied_archive_native.py` compares a caller-preflighted `AppliedArchiveUpdate` against saved OOXML and an independent macro-disabled native Excel read-only reopen. It verifies protected/veryHidden archive schema, the exact typed/date chunk history, native literal cells, no formulas/errors, and unchanged file bytes. All inputs are read-only.
- `Python/rehab_excel/daily_input_applied_archive_phase_adapter.py` publishes a source/operation/revision-bound phase report by exclusive file creation under a chosen evidence root. The `APPLIED_ARCHIVE_REOPEN` contract status is `REPORT_ADAPTER_ONLY` and the existing phase validator must continue to reject it as operational authorization.
- Fictional source tests cover unchanged archive, corrupted OOXML/native cells, wrong phases, report replay and untrusted authorization. **No actual native Excel run against a real H10 workbook and no actual archive write have been performed.** The source code and tests require exact-commit CI before any native test claim.
- This does not close `COMPLETE`, full-operation recovery, trusted verifier attestation, or clinical demo acceptance. The production Apply gate stays `False`.

## Subsequent 17 Dec source progress: failure and full-workbook rollback receipts

- Fictional journal diagnostic now supports `--fictional-failure`, a third durable Save/Close/independent read-only reopen path PREPARED → INPUT_AND_LEDGER_COMMITTED → FAILED. It **never** writes `ROLLED_BACK` without independent whole-workbook recovery proof. This is only a journal persistence engineering subgate; previous NORMAL/PENDING are already accepted and are not retested.
- Added `daily_input_full_rollback_phase_adapter.py`, which accepts an existing separately bound PREPARED snapshot, a distinct recovered .xlsm, exact `FAILED` → `ROLLED_BACK` operation identities, strict `audit_full_workbook_rollback` comparison of all nonjournal OOXML/ZIP members, and native read-only reopen of the recovered journal; it then publishes a path-and-digest-bound report with an audit checksum. The checksum detects discrepancy; **it is not a trusted signature**.
- `FULL_WORKBOOK_ROLLBACK` remains `REPORT_ADAPTER_ONLY` in the pinned verifier registry. A matching report is not an attestation, not permission to append a real terminal journal revision, and not operational authorization. The current native rollback candidate diagnostic still uses a synthetic ZIP terminal fixture; no real operation-level VBA rollback has been executed or accepted.
- The large unsolved task is the actual single-owner transaction coordinator in the H10 workbook and externally trusted phase verification. The Apply gate remains False. Do not equate any source CI result with complete functional demo.

**Latest exact-SHA CI (17 Dec):** `f36e42098cdb128569b073993b4dad5e65beb5a0`, GitHub Actions `50143323281`, **4/4 SUCCESS** (full regression Windows/Ubuntu and synthetic safety Windows/Ubuntu). This covers the fictional FAILED journal branch, the report-only strict full-workbook rollback readback adapter and negative tests. The code is not an end-to-end operation-level rollback, because the VBA operation writer/recovery coordinator and trusted independent attestation are still not connected. **Next PC check:** only the fictional FAILED Journal persistence branch described in `DIOMIL_JOURNAL_SYNTHETIC_NATIVE_DIAGNOSTIC_20261217.md`, when the operator PC is available. Do not rerun GREEN NORMAL/PENDING journal or GREEN Applied Archive.

## 18 Dec native FAILED journal and readback cleanup hardening

- **Operator PC (20:54 local):** fictional FAILED journal branch passed with `SYNTHETIC_JOURNAL_NATIVE_PERSISTENCE=GREEN`, `JOURNAL_FAILED_NATIVE_EXIT_CODE=0`, `PREPARED,INPUT_AND_LEDGER_COMMITTED,FAILED`. Preserved synthetic output on local PC: `Excel/previews/DIOMIL_SYNTHETIC_JOURNAL_FAILED_20261218_205445_083.xlsx`. No production Apply or rollback, no business-phase verifier. Three synthetic journal branches (NORMAL/PENDING/FAILED) and synthetic Applied Archive native readback are all now GREEN; no retest without material change.
- The independent native journal readback routine in `Python/tools/verify_daily_input_journal_prepared.py` previously swallowed errors from workbook `Close` and Excel `Quit`, which could produce a false GREEN after unsuccessful cleanup. Source now requires successful cleanup before a verdict and regression tests inject both failures. The same readback helper is used by strict full-workbook rollback verification. **This is hardening, not operation-level recovery acceptance; exact-SHA CI for this change still required.**
- Actual implementation blocker remains: one outer transaction owner without competing inner Saves/recovery and with trusted business-effect verification before any terminal success. `DailyInputJournalApplyEnabled()` stays `False`.

## 18 Dec: fresh fictional full-workbook recovery rehearsal (pending native acceptance)

- `Python/tools/diagnose_disposable_full_workbook_recovery_native.py` now builds a **brand-new synthetic .xlsm** in an unused directory, with a fictional business formula and a protected/veryHidden journal. It saves PREPARED and its full workbook snapshot, then injects a separate fictional sheet and appends FAILED to another copy. It constructs a **distinct recovery candidate** from the PREPARED snapshot while preserving the complete FAILED journal history, checks all nonjournal ZIP/OOXML package members for exact equality, and reopens its journal independently through native Excel with macros disabled. A final separate ZIP-only fictional ROLLED_BACK marker is tested for exact package restoration and independent native readback.
- It **never** invokes actual Apply/Restore VBA, never accesses H10, and does not implement transaction promotion or an authenticated external trust root. The final marker is `FICTIONAL_ZIP_ONLY`, not operational authorization. The current issue is actual VBA transaction ownership and trustworthy final readbacks, not the fictional archive structure.
- The tool refuses existing output directories and unsafe names; synthetic artifacts remain in the new directory on any failure. First obtain **4/4 exact commit CI**, then run only on the operator Windows PC. No rerun of already-green Journal/Applied Archive subgates is needed.

## Disposable full-workbook recovery Windows operator command (only after exact code/test CI GREEN)

`Python/tools/diagnose_disposable_full_workbook_recovery_native.py` creates an entirely new fictional macro-free .xlsm and retained artifacts under a new `Excel/previews/DIOMIL_SYNTHETIC_ROLLBACK_*` folder. This is a rollback-candidate *engineering* check only. It does NOT run the actual VBA Restore, does not verify a trusted attestation, and MUST NOT be construed as operational acceptance. It checks full nonjournal ZIP/OOXML package identity, independent native Journal readback, fictional mutation persistence/removal, and preservation of the original formula. Do not supply H10 or any existing workbook path.

```powershell
$repo = Join-Path $HOME 'Documents\GitHub\EKA-REHAB-TIMETABLE'
$branch = 'work/afternoon-medical-scope-20261115'
if (!(Test-Path -LiteralPath $repo -PathType Container)) { throw 'SAFETY STOP: Repo missing' }
if ((git -C $repo branch --show-current) -ne $branch) { throw 'SAFETY STOP: Wrong branch' }
if (git -C $repo diff --name-only) { throw 'SAFETY STOP: Tracked edits present' }
if (git -C $repo diff --cached --name-only) { throw 'SAFETY STOP: Staged edits present' }
git -C $repo fetch origin $branch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fetch failed' }
git -C $repo merge --ff-only "origin/$branch"
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: Fast-forward failed' }
$tool = Join-Path $repo 'Python\tools\diagnose_disposable_full_workbook_recovery_native.py'
$preview = Join-Path $repo 'Excel\previews'
if (!(Test-Path -LiteralPath $tool -PathType Leaf)) { throw 'SAFETY STOP: Diagnostic absent' }
if (!(Test-Path -LiteralPath $preview -PathType Container)) { throw 'SAFETY STOP: Preview folder absent' }
$output = Join-Path $preview ('DIOMIL_SYNTHETIC_ROLLBACK_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
if (Test-Path -LiteralPath $output) { throw 'SAFETY STOP: Directory already exists' }
python $tool --output-dir $output
$exit = $LASTEXITCODE
"SYNTHETIC_FULL_ROLLBACK_NATIVE_EXIT_CODE=$exit"
"SYNTHETIC_OUTPUT_DIR=$output"
if ($exit -ne 0) { throw 'SAFETY STOP: Preserve ALL fictional artifacts for diagnosis' }
```

Expected output: `SYNTHETIC_FULL_WORKBOOK_RECOVERY_NATIVE=GREEN`, `FAILED_AND_TERMINAL_NATIVE_READBACK=GREEN`, `ROLLED_BACK_MARKER=FICTIONAL_ZIP_ONLY`, `OPERATION_LEVEL_VBA_ROLLBACK=NOT_TESTED` and exit 0. If any failure occurs, preserve the entire new folder. **Do not rerun previous NORMAL, PENDING, FAILED or Applied Archive tests.**

**18 Dec exact-CI green for the new fictional native recovery diagnostic:** Code/test commit `68199bcd4961aa1e1344ae090ef039e86638b8e6`, GitHub Actions run `50367109924`, **4/4 SUCCESS** (full regression Windows and Ubuntu, synthetic safety Windows and Ubuntu). The dedicated self-contained `diagnose_disposable_full_workbook_recovery_native.py` is eligible for the **first operator PC test** using the explicit new-folder command above. The existing journal NORMAL/PENDING/FAILED and Applied Archive checks remain GREEN; no retests. **Native whole-workbook recovery result is still NOT_TESTED** until operator output; **operational VBA rollback remains NOT_IMPLEMENTED/NOT_ACCEPTED** irrespective of synthetic result.

## 18 Dec 2026 operator-native complete fictional workbook recovery result

**Operator evidence: GREEN** for `Python/tools/diagnose_disposable_full_workbook_recovery_native.py`, fresh synthetic-only output `Excel/previews/DIOMIL_SYNTHETIC_ROLLBACK_20261218_211100_436`. Exact user-reported markers: `SYNTHETIC_FULL_WORKBOOK_RECOVERY_NATIVE=GREEN`, `NONJOURNAL_PACKAGE_MEMBERS_MATCHED=11`, `FAILED_AND_TERMINAL_NATIVE_READBACK=GREEN`, `SYNTHETIC_FULL_ROLLBACK_NATIVE_EXIT_CODE=0`, `ROLLED_BACK_MARKER=FICTIONAL_ZIP_ONLY`, `OPERATION_LEVEL_VBA_ROLLBACK=NOT_TESTED`, `PRODUCTION_APPLY_INVOKED=NO`. This **closes the synthetic ZIP-only package recovery + formula preservation native readback subgate**, not single-owner VBA operation rollback, trusted business-phase verification, nor demo Apply. **Do not rerun this test or previously GREEN journal/archive tests without a material source change.** The next source-engineering task is connecting one operation-level coordinator and eliminating competing nested save/restore ownership in a guarded, separately verifiable candidate.

## 18 Dec duplicate operator test and local worktree safety-stop reconciliation

The operator inadvertently repeated the **same already-GREEN** fictional full-workbook recovery test, once producing `Excel/previews/DIOMIL_SYNTHETIC_ROLLBACK_20261218_211100_436`, and again `Excel/previews/DIOMIL_SYNTHETIC_ROLLBACK_20261218_211407_164`. Both reports show `SYNTHETIC_FULL_WORKBOOK_RECOVERY_NATIVE=GREEN`, `NONJOURNAL_PACKAGE_MEMBERS_MATCHED=11`, `FAILED_AND_TERMINAL_NATIVE_READBACK=GREEN`, `SYNTHETIC_FULL_ROLLBACK_NATIVE_EXIT_CODE=0`, `ROLLED_BACK_MARKER=FICTIONAL_ZIP_ONLY`, and `OPERATION_LEVEL_VBA_ROLLBACK=NOT_TESTED`. **This test is closed, no further reruns.** It is not evidence that VBA operational rollback occurred.

During the second execution, `git status --porcelain` returned a nonempty worktree and the PowerShell `throw 'SAFETY STOP: Worktree not clean'` was emitted, **but subsequent pasted commands still executed**, fetched and fast-forwarded from `f0753ac8` to `a628ac19`, and launched the second synthetic test. A PowerShell throw does not ensure the remaining independently pasted statements will not run. No exact dirty paths were provided. Repository `.gitignore` already excludes `Excel/previews/`, so do **not** assume the preview folders caused the dirty status. Next local action: inspect `git status --short --untracked-files=all` and `git diff --name-status` read-only; do not clean/reset/delete, and do not run more native tests. Future commands must put all work after safety checks inside one function or try block and only invoke it after the preflight succeeds. Existing local changes must be preserved.

## 18 Dec local Git forensic status resolved (read-only inventory)

Operator-provided `git status --short --untracked-files=all` shows many `??` **untracked** files: historic diagnostic logs, Forensic_Backups workbook/VBA extracts, Excel backups and some anomalous names. The supplied `git diff --name-status` and `git diff --cached --name-status` produced **no paths**, indicating no tracked unstaged or staged changes at that checkpoint. The prior generic `git status --porcelain` gate stopped because of untracked files, not a proven tracked-source modification. The origin of anomalous untracked names is NOT established. **Preserve all locally** and do not bulk `git add`, `git clean`, `git reset`, move, remove, or publish forensic files. Future Git preflights should distinguish tracked modifications from untracked forensic inventory, reject tracked modifications, wrong branch and any output collision, and avoid using `throw` as the only guard when the operator may paste subsequent commands separately. Put the complete transaction in one guarded PowerShell function, returning immediately on a failed prerequisite. The two successful isolated full-recovery results (folders ending `211100_436` and `211407_164`) are final synthetic-only evidence; no more reruns. Operational VBA operation-level rollback remains NOT_TESTED.

## 18 Dec: Single-owner migration guard (source-only)

Implemented `Python/rehab_excel/daily_input_single_owner_contract.py` and `Tests/test_daily_input_single_owner_contract.py`. The guard enumerates **actual** reachable inner writer procedures `modDailyInputAction.ApplyValidatedDailyInputPayload` and `modGlobalReplacementAction.PersistReplacementPayload`, records the precise VBA source line numbers of inner `ThisWorkbook.Save`, `SaveCopyAs`, and compensating local Restore/rollback handlers, and deliberately **rejects** the current legacy source as unsafe for a single-owner operation. Missing or duplicate procedures and a future reintroduction of nested durable ownership fail closed. It does NOT remove or bypass legacy guards, change the H10 workbook, run Excel, provide external trust attestation, or enable Apply. The next refactor must migrate both internal writers to a parent-owned durable boundary, retain all existing validation/rollback evidence until final independent verification, and only then pass this source contract plus native integration. This is progress toward the actual coordinator, **not** completion of operation-level rollback.

## 18 Dec single-owner call graph inventory: three competing writers, four direct edges

The new source-only guard now identifies all **three** overlapping durable-save owners in the existing VBA path: `ApplyValidatedDailyInputPayload` (patch Save + backup + local compensation), `PersistReplacementPayload` (facts/suspensions/patch Save + backup + restore), and `ResolveDailyReplacementsInPlace` (an additional Save at workflow entry). The source also has a separately owned outer Save and snapshot in `ApplyDailyInputPreview`. All three inner owners must become parent-owned before a single-operation commit can be claimed. Regression tests require the *real direct call graph*: `ApplyDailyInputPreview → ApplyValidatedDailyInputPayload`, `ApplyDailyInputPreview → ResolveDailyReplacementsInPlace`, `ResolveDailyReplacementsInPlace → PersistReplacementPayload`, and `PersistReplacementPayload → ApplyValidatedDailyInputPayload` (reentrant projection patch writer). The guard ignores procedure mentions in VBA comments/string literals and fails closed on call-graph drift. This is a migration acceptance **source contract only**, not operation-level VBA rollback or authorization to mutate a workbook. The production Apply gate remains False.

## 18 Dec: Parent-owned recovery candidate verification step implemented

`Python/rehab_excel/daily_input_recovery_coordinator.py` now provides `prepare_verified_recovery_candidate`, a reusable detached recovery **candidate** boundary. It requires three distinct XLSM paths, a caller-supplied PREPARED snapshot SHA-256, an actual durable FAILED journal, and a fresh output; then calls the strict all-nonjournal-package rollback candidate builder, checks its OOXML recovery audit, and reopens the candidate in a second macro-disabled native Excel instance read-only to compare the **exact prior FAILED history**. It checks all source/candidate SHA-256 values again after native readback and returns only a `VerifiedRecoveryCandidate` with package count, SHA digests, and native Excel version. No `ROLLED_BACK` flag, no promotion, no mutation of the original/failed workbook, no active H10 VBA changes, no trusted attestation. Output symlinks are refused and a generated candidate remains available for diagnostics if independent reopen fails. Fake-backend tests inject path collisions, wrong snapshot hashes, native verifier failure, missing Excel version and symlink redirection. This is actual reusable *recovery candidate orchestration*, not completion of the operation-level VBA transaction. Exact code/test CI and synthetic native integration still needed. The 4 major H10 demo milestones remain open and `DailyInputJournalApplyEnabled()` stays False.

## 18 Dec: Recovery coordinator now exercised by the existing isolated native rehearsal

The existing `diagnose_disposable_full_workbook_recovery_native.py` has been wired to call the **same** reusable `prepare_verified_recovery_candidate` that a later parent-owned transaction may use. The coordinator enforces snapshot digest, durable FAILED journal, exact ZIP nonjournal recovery and an independent fresh read-only Excel reopen. Production-style invocation defaults to `require_vba=True`; the only explicit `require_vba=False` mode is constrained to new `DIOMIL_SYNTHETIC_ROLLBACK_*` folders with `fictional-*.xlsm` inputs/outputs, so it cannot silently weaken the VBA package check on real workbooks. A diagnostic `ROLLED_BACK` terminal marker remains **ZIP FICTIONAL ONLY** and is deliberately downstream from, and not authorized by, this candidate verifier. **Because the native diagnostic's internal implementation changed, its previous operator GREEN results apply to the prior source version; exact-SHA CI for this change is necessary and a fresh native run would be required before accepting the new coordinator's native integration.** Do not re-run the old Journal or Applied Archive tests. No real H10/Apply/Restore was invoked.

**18 Dec recovery integration source/test CI acceptance:** Exact integration code/test commit `84b49bf3386db391eccf46804397a840fb5a1439`, GitHub Actions `50371385557`: **4/4 SUCCESS** (full regression Windows/Ubuntu and synthetic safety Windows/Ubuntu). The subsequent regression anchor at `Tests/test_diagnose_disposable_full_workbook_recovery_native.py` asserts the diagnostic actually calls the reusable coordinator rather than direct `build_rollback_candidate`; its own exact-head CI must also succeed. Neither source CI run is native Excel acceptance of the *new integrated* diagnostic, and neither is operation-level VBA rollback.

**18 Dec final source/test acceptance:** Exact last executable source+test commit `60f7f908e59e65f39e95cc75e559fa0e838aad50`, GitHub Actions `50371852019`, **4/4 SUCCESS** (full regression Windows/Ubuntu and synthetic safety Windows/Ubuntu). It includes the three-inner-writer + four-call-edge fail-closed guard, properly tokenized VBA strings/comments, reusable nonpromoting recovery candidate coordinator, guarded fictional macro-free adapter and native diagnostic integration. **No need to rerun previously GREEN Journal/Applied Archive/old ZIP-only recovery tests.** As the integrated native recovery diagnostic changed materially, that new integration still has **NO native operator acceptance**; production VBA operation rollback and trusted phase attestation remain NOT_TESTED/NOT_AVAILABLE. Four H10 demo milestones are still pending.

## 18 Dec recovery-source three-boundary native readback hardening

The reusable `prepare_verified_recovery_candidate` now requires independent macro-disabled native Excel read-only reopen of **all three distinct workbooks**: the saved PREPARED snapshot, the saved FAILED workbook and the newly built/restored FAILED candidate. It compares exact PREPARED prefix to the FAILED journal before building, rejects missing/mismatched native version, and verifies that PREPARED/FAILED source SHA-256 values did not change across either reopen. After building, it compares package identity and checks the candidate's native journal and digests before returning an unpromoted candidate. Negative tests reject tampered source journal prefix, source native failure, mutation during native readback, altered snapshot, output collision and candidate-native failure. No ROLLED_BACK evidence is asserted; independent readback is not a trusted signature, and no existing H10 workbook is touched. **Exact-SHA CI is pending for this material new source change**; previous native results apply to older implementations only.

## 18 Dec: new isolated *native* terminal Excel Save experiment (not operational)

Added `Python/rehab_excel/daily_input_fictional_native_terminal.py`, an **experimental fictional-only** helper for a distinctly new `fictional-*.xlsm` inside `DIOMIL_SYNTHETIC_ROLLBACK_*`. It copies a separately audited recovered FAILED candidate to an unused new path and asks a fresh macro-disabled native Excel instance to append a `ROLLED_BACK` journal row through the existing guarded native stage writer. After Excel Save/Close, it demands independent read-only reopen and strict all-nonjournal-package equality with the PREPARED snapshot. It preserves all artifacts and rejects collisions, symlinks, missing FAILED evidence or altered hashes. This can legitimately **fail** when Excel Save changes unrelated OOXML package members; no relaxation of the exact rollback audit is authorized to force a GREEN. It does NOT run the actual H10 VBA operation, promote a candidate, provide a trusted attestation or authorize any real rollback phase. The existing diagnostic now has an **explicit opt-in** `--native-terminal` flag. Its old default path and prior operator native GREEN remain unchanged; **do not rerun past GREEN tests simply for status**. CI first, then consider only this new capability on freshly generated fictional files. The full phase-authorizing/operation-owning H10 integration remains open.

## 18 Dec: detached in-memory parent-owned VBA mutation stages (NOT deployed)

Added `daily_input_owned_patch_stage_vba.py` and `daily_input_owned_replacement_stage_vba.py` containing guarded, **Private** VBA in-memory mutation stage candidates. The patch stage runs the existing full-payload `ValidatePatchTarget` preflight, `ApplyPatch`, and `VerifyPatch` but never issues nested Save/SaveCopyAs or local rollback. The replacement stage preflights `REPLACEMENT`, `SUSPENSION` and `PATCH` payload rows, stages replacement facts/suspensions with existing helpers, and returns a patch payload path for the parent to apply and verify separately, without nested Save/backup/compensating Restore. Both refuse locked/read-only workbooks and return failure for parent-owned complete rollback; **successful in-memory stage is never a durable commit**.

`daily_input_owned_vba_candidate_bundle.py` combines these fragments with the two canonical source strings **in memory only**. It deliberately refuses any claim of migration completion: the existing legacy nested Save/Restore writers and four call edges are still present and the single-owner contract must still reject the candidate. No installer is wired, no workbook or real VBA component modified, `DailyInputJournalApplyEnabled()=False`, and no bypass token exists. These candidates are a concrete next implementation piece, but actual parent-owned call routing, durable phase verification, trusted attestation, native VBA compilation and full rollback are STILL required. Tests pin nondeployment, code shape, no inner persistence, complete call graph and retention of active safety gate.

**Further 18 Dec recovery identity binding:** The reusable source-preflight now decodes and checks the **actual journal codec** on both PREPARED and FAILED files, verifies matching operation ID, original source digest and service date, rejects non-increasing revisions, and returns `operation_id`, `service_date`, and `failed_revision` in the detached recovery candidate readback result. This is diagnostic identity binding only, never terminal authorization. Unit tests now use actual append-only journal encoding instead of fabricated row strings. The installed Apply remains disabled; CI required on the exact new code/test commit.

**18 Dec exact full source/test CI acceptance:** Commit `3e848eed36b33eb873666b91915f521d865a6ae0`, GitHub Actions `50374252503`: **4/4 SUCCESS** (full regression Ubuntu/Windows and synthetic safety Ubuntu/Windows). The accepted code/test changes include three-source native recovery readback with decoded operation identity, the opt-in fictional native Excel terminal Save/Close/Reopen experiment, and the two **detached** in-memory VBA owned patch/replacement stage candidates with a noninstalling bundle. This is **source/test CI** only, not native Excel acceptance of the changed functions nor installed H10 VBA. Existing prior operator-native GREEN checks remain closed for their exact prior source versions. A new operator-native experiment would be a different gate, not a rerun of already-green ZIP-only tests. The production Apply gate remains False and four H10 demo milestones are unresolved.

## 18 Dec: one-shot operator safety shell for the NEW terminal Excel experiment

`Python/tools/run_fictional_native_terminal_gate.ps1` is a checked-in, optional Windows one-shot native experiment runner. Unlike the earlier pasted statement block, all preflight/fetch/fast-forward/diagnostic steps live inside **one PowerShell function invocation**, so any `throw` stops subsequent steps. It checks the exact branch and both tracked and staged diffs, but **does not reject or remove untracked forensic files**. It never uses `git clean`, reset, stash, deletion or mass-add. It creates a new unique `Excel/previews/DIOMIL_SYNTHETIC_ROLLBACK_*` folder and invokes the new `--native-terminal` experiment only, preserving every artifact on error. This is a new, **unaccepted** native Excel terminal Save/Close/Reopen experiment, NOT a retry of the old GREEN ZIP-only diagnostic and NOT actual operation-level VBA rollback. The script must NOT be run before its exact code/test CI is green; it is not needed for unrelated already-passing native checks. No operator action is required for ongoing GitHub source development.

**18 Dec exact final code/test CI on native terminal safety shell:** `ae5d80cf02a8149af345d469219a05a08ca2a1fa`, GitHub Actions `50375231950`: **4/4 SUCCESS** (full regression Ubuntu/Windows and synthetic safety Ubuntu/Windows). The shell passes static no-delete/no-git-clean/one-function tests and optional PowerShell parse-only test on eligible CI runners. The repo's new native terminal experiment is **not yet run in an operator Excel instance**; this 4/4 success is source and mocked-test acceptance only. Previous old ZIP-only synthetic native recovery, Journal and Applied Archive checks remain accepted and must not be rerun. `DailyInputJournalApplyEnabled()=False`; actual H10 VBA operation-level rollback and trusted phase attestation not accepted.

## 19 Dec: detached replacement-stage duplicate identity preflight

The existing detached parent-owned replacement stage now rejects empty decoded record/target identities, duplicate replacement IDs, duplicate suspension IDs, repeated target IDs (including replacement/suspension overlap), and non-ACTIVE replacement records before calling the existing mutation helpers. It clears an incoming stale patch path even on a locked or read-only exit. Comparison uses trimmed decoded IDs and binary equality, consistent with the currently exact IDs. This is a narrow source-only hardening with two structural regression tests: **no production VBA source, installer, workbook, gate, or native execution changed**. Native runtime behavior remains untested. The one-owner routing, durable business-phase evidence and recovery remain open. Prior accepted native checks are not rerun. Exact commit CI must be checked before using this delta; the earlier independent fictional terminal Excel Save experiment still has no native operator result.

**19 Dec source/test CI GREEN:** exact executable commit `11c831c04bc3817db52bb32a004e834f40507909`, GitHub Actions run `50462680284`: all four jobs SUCCESS (Windows/Ubuntu full regression and both synthetic safety jobs). This does not prove VBA runtime or H10 acceptance. Next necessary PC-only gate is the already-prepared `--native-terminal` experiment using `run_fictional_native_terminal_gate.ps1`; it exercises actual Excel Save on a fresh isolated fictional recovery copy followed by independent readback and strict package audit. Preserve all artifacts on failure, do not relax the audit, do not rerun default ZIP-only mode. Apply remains False. Four main milestones and operational acceptance 8/72 unchanged.


## 19 Dec: native terminal Save drift observed; reconstruct from witness instead of accepting changed package

Operator result: `FICTIONAL_NATIVE_TERMINAL_EXIT_CODE=2`; existing fictional evidence was preserved. A subsequent read-only inspection (no Excel or macros) confirmed PREPARED, FAILED and ROLLED_BACK chains in their expected files, including durable ROLLED_BACK in the native terminal. Compared with the exact recovery candidate, the native terminal had different `docProps/core.xml`, `xl/sharedStrings.xml`, `xl/workbook.xml`, and `xl/worksheets/sheet1.xml`. This is evidence of package drift, NOT proof all four changes are harmless. The strict rollback audit correctly refuses this native file; do not rerun this Save experiment or the already accepted ZIP-only diagnostic.

Implementation: `daily_input_terminal_reconstruction.py` takes the independently audited FAILED candidate and a separately native-read-back terminal witness, requires the exact append-only journal continuation and unchanged input hashes, constructs a NEW terminal from PREPARED package bytes and those exact journal rows only, requires full nonjournal byte equality and independent native read-only reopen. It never uses the witness's nonjournal bytes or promotes an output. It does not relax the existing strict audit or issue a trusted receipt. Tests exercise drift (even substantive business change in the scratch witness), missing terminal append, output collision, readback failure, and witness mutation. The CLI `Python/tools/reconstruct_fictional_terminal_from_evidence.py` reuses the already preserved fictional files, makes a new reconstructed output and verifies fictional business readback. No repetition of fault injection or Excel Save. Exact executable commit `def3d9fdf97854e26a92acc867536541851f94cb`; CI and this new native read-only verification are pending.

The next development is parent-owned H10 transaction routing with independent durable business verification and trusted receipt handling; do not substitute a fictional witness for operational evidence. Apply/Grouped Save gates remain locked; production VBA rollback and H10 installation remain unaccepted. Four milestones and 8/72 operational acceptance remain unchanged.

**CI outcome:** exact executable commit `def3d9fdf97854e26a92acc867536541851f94cb`, GitHub Actions run `50463526117`: all four jobs SUCCESS. Next PC-only gate is to run `Python/tools/reconstruct_fictional_terminal_from_evidence.py --evidence-dir Excel/previews/DIOMIL_SYNTHETIC_ROLLBACK_20261219_100242_646` after a guarded fast-forward. Existing evidence and all untracked files must remain untouched. This creates only a new reconstructed fictional terminal, with read-only native verification and no repeated Excel Save. Operational rollback remains unaccepted.


**19 Dec operator result: GREEN for the new reconstruction**: `FICTIONAL_TERMINAL_RECONSTRUCTION=GREEN`, `EXISTING_NATIVE_WITNESS_JOURNAL_READBACK=GREEN`, `NONJOURNAL_PACKAGE_MEMBERS_MATCHED=11`, `FINAL_NATIVE_READONLY_REOPEN=GREEN`, `FICTIONAL_BUSINESS_READBACK=GREEN`, `EXCEL_SAVE_REPEATED=NO`, exit 0. No production Apply or operation-level VBA rollback. The reconstruction subgate is closed; do not repeat it or older Journal/Archive/recovery diagnostics.

## 19 Dec: parent-owned mutation routing and real mixed payload

Added `daily_input_owned_routing_candidate.py`, which replaces the competing nested Save/backup/restore writer bodies with actual in-memory patch and replacement routes in **detached strings only**. Legacy standalone Apply and replacement entry points are blocked and a second parent coordinator lock remains False. A replacement planner accepts an explicit separately saved parent projection snapshot (not live workbook) and unused artifacts, and returns STAGED, NO_REPLACEMENT_MUTATION, PENDING_REVIEW or FAILED. It does not recursively Apply, open the legacy independently-persisting review dialog or claim durable success. A pending decision is not resolved and still needs journal-owned resume. The original source-contract gate must continue refusing this different graph; no installer has been wired.

The actual initial planner emits both CHANGE and PATCH. `daily_input_owned_initial_stage_vba.py` now stages the modern protected A:L ledger and projection patches together, rejects duplicate or stale active identities, mismatched source dates, malformed payload and multi-cell or ledger/journal patch targets before mutation. It preserves protected visibility and compares literal ledger cells and projection readback; no independent Save or recovery. It accepts both supported ISO and Greek input dates. Existing legacy ledger/projection code is not replaced in production. Tests anchor the actual source routes and mixed preflight. Durable phase evidence, verification of the full snapshot used for replacement, parent-owned journal Save/recovery and promotion are still necessary before H10 enablement.

Added one native fixture `Python/tools/diagnose_fictional_owned_stages_native.py`: creates an entirely NEW fictional workbook, copies exact routed mutation/helper procedures into two fixture-only modules (a provenance/name/path-gated fictional scope, not the production lock), tests rejected duplicate CHANGE, stages a ledger + MASTER patch and replacement facts + suspension + therapist patch, checks the baseline file hash after stages, performs one parent Save and independently reopens read-only. This is native execution of real mutation stages with fictional inputs, not full production call routing or operational acceptance. No private workbook or existing evidence is used. CI required on exact executable commit `668adbb179a05a267146eed9b50fd4f18a2c5b19` before first native fixture invocation. Four milestones and 8/72 accepted remain unchanged.

**Exact source/test CI GREEN:** commit `668adbb179a05a267146eed9b50fd4f18a2c5b19`, GitHub Actions run `50464584052`, all four jobs SUCCESS. Next PC-only check is the new `diagnose_fictional_owned_stages_native.py --output-dir Excel/previews/DIOMIL_SYNTHETIC_OWNED_STAGES_<unique>` after exact guarded fast-forward. Native execution and the parent journal integration are still pending. No prior accepted native tests are to be repeated.
