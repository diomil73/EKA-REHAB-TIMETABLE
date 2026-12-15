# DIOMIL H10 private clean-shell V5 checkpoint, 2026-12-09

Checkpoint ID: `DIOMIL_H10_V5_AUDIT_CHECKPOINT_20261209`. This is an evidence ledger, not authorization to release a demo.

## Source and build

- Private source: `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm`; 762065 B, SHA256 `444D99C7D3F1ECF785C61EAD3A3E468905853D152BB392E9C93FDBCAB24888FE`. It contains clinical records. Do not commit or distribute it.
- Read-only inventory: `H10_SHA256_MATCH=YES`, `H10_SOURCE_UNCHANGED=YES`, 25 sheets, `H10_LEDGER_SCHEMA=MODERN_A_L`, `H10_LEGACY_HEADER_EXTENSION_M_S=NO`, `H10_EMPTY_SHELL=NO`.
- Native Excel COM probe: `H10_COM_PROBE=GREEN`, 25 sheets, 8 protected sheets, 48 total shapes, source not saved and macros not run.
- Build V2 failed with COM error on final protection of `PATIENT_HISTORY_REPORT`; V3 failed `PROTECTION_MODES_NOT_RESTORED`. Protection repro: initial drawing/contents/scenarios `011`, generic protect yielded `111`, verified positional protect restored `011` with `PROBE=GREEN`. V4 correctly refused a name residue in `DAILY_INPUT` rows 21 and 22; V5 specifically addresses it while preserving sheet design. Do not repeat these completed diagnostics absent a code change.
- V5 Windows build output: `H10_CLEAN_SHELL_BUILD=CANDIDATE_CREATED_V5`, `SOURCE_SHA256_UNCHANGED=YES`, `EXISTING_FILE_OVERWRITTEN=NO`, `VBA_EXECUTED=NO`, `NATIVE_SAVE_REOPEN=PASS`, `OPERATIONAL_ACCEPTANCE=NO`, `PRIVACY_ACCEPTANCE=NO`, `PRIVATE_CANDIDATE_ONLY=YES`, `EXIT_CODE=0`.
- Candidate (private operator PC): `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. **The separately created manual working copy remains populated with patient data.**

## Independent V5 audit, completed GREEN

Operator report:

```text
H10_V5_INDEPENDENT_READONLY_AUDIT=GREEN
SOURCE_HASH_UNCHANGED=YES
CANDIDATE_HASH_UNCHANGED=YES
SHEETS_25=YES
LEDGER_MODERN_A_L=YES
PATIENT_REGISTRY_AND_PLANNER_EMPTY=YES
HISTORY_TABLES_EMPTY=YES
TARGETED_REPORT_RANGES_EMPTY=YES
SOURCE_PATIENT_NAMES_IN_WORKSHEET_VALUES=NONE_DETECTED
VBA_AND_DRAWING_PACKAGE_MEMBERS_PRESENT=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
EXIT_CODE=0
AUDIT_EXIT_CODE=0
```

**Interpretation:** independent read-only **cell/specified-surface** audit passed; it does not prove complete anonymization of every hidden XML member, chart cache, comments, shapes, controls, VBA strings, names, properties, or other attachments. VBA/drawing *presence* does not mean controls operate. `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO` must stay unchanged. Do not share source/candidate in public repository.

## Next precise gates

1. Run isolated **read-only preflight** against the candidate: `assert_clean_native_demo_shell` and (if safely invocable without writes) `assert_application_contract`. Capture explicit error classes, no personal data. `PATIENTS` D1 may read `Μολυσματικός` whereas seed contract expects `Λοιμώδης`: record and resolve deliberately using an explicit accepted alias or production-aligned header conversion on a **new disposable copy**, not on the original.
2. Compare embedded modern A:L `modDailyChangeLedger` with approved expected module/header signature; do not assume seed installs it. Do not bridge to legacy A:S Restore.
3. Independent deep privacy/package scan, including cached values, chart series and drawing text, VBA/module embeds and properties. Review results privately; never print patient names or commit private workbooks.
4. Only after these pass, native Excel UI smoke for buttons/navigation/report views/role permissions, without live clinical writes. Operational Restore/Apply and Grouped Save remain gated off.
5. Update checkpoint after each new verified gate; **do not** conflate this with demo release.

## Project status

Acceptance still **8/72** (not 72 pytest tests). D01.1 **IN_PROGRESS / NOT PASSED**. Never repeat previously GREEN unrelated tests. When operator uses PC, concentrate on native checks; when on mobile, do source/documentation tasks only.


### 2026-12-10 CI closeout — V5 ledger module diagnostic source GREEN

- Latest branch HEAD checked: `0548df3bebb2b4365a53acc1798f8870b40c91a6`.
- GitHub Actions run **48569677256** for this HEAD completed `success`; all four jobs passed: full Python regression on Windows and Ubuntu, plus synthetic safety on Windows and Ubuntu. This resolves the prior CI failure: commit `8846f11a` exposed 17 stale synthetic fixture header values; commit `bd5ef425` corrected only the two stale fixture header spellings to the approved **Μολυσματικός**, and the follow-up full workflow passed. No XLSM or private candidate was changed.
- The macro-disabled, read-only V5 ledger module identity diagnostic and its four source-level tests are now CI-covered. The diagnostic sets `AutomationSecurity=3` and disables events before opening the candidate with `ReadOnly=True`, checks exact modern A:L headers and compares embedded `modDailyChangeLedger` source to the approved Python VBA source, then closes with `SaveChanges=False`. This is source/CI validation only, **not proof about the private V5 workbook**.
- **Next step is PC-only and remains unperformed:** after local Git sync, run `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` against `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. Expected: `H10_V5_LEDGER_MODULE_STATUS=GREEN`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`. Requires native Windows Excel and Trust access to VBA project object model. A mismatch/access denial is a fail-closed diagnostic only; do not install/replace modules or save the workbook.
- Status unchanged: acceptance **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**, privacy acceptance NO, operational acceptance NO. No live Restore/Apply/Grouped Save. Keep private XLSM and clinical data off GitHub.


### 2026-12-10 — Read-only ledger identity diagnostic hardened and CI verified

- Hardened `Python/tools/diagnose_h10_v5_ledger_module_readonly.py`: rejects symlink inputs and XLSM candidates located within the public repository; exception output is restricted to exception class only, never raw COM exception text.
- Added synthetic no-leak/input-guard tests. Exact code/test commit `46696485719fbf879323ac931a4f8ab05b6983d4`, Actions run `48580913099`: **4/4 SUCCESS** across Windows/Ubuntu full regression and synthetic safety.
- This is source-level validation only. The private candidate `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm` has **not** been opened by this diagnostic.
- Next and only immediate V5 gate: operator-PC native Windows Excel, Trust access to VBA project object model, read-only and macro-disabled invocation of `diagnose_h10_v5_ledger_module_readonly.py`. Verify exact modern A:L headers and embedded module source. No Save, no VBA execution, no module replacement. Any mismatch/access denial is a stop.
- Privacy/operational acceptance remain NO; overall demo acceptance **8/72**, D01.1 IN_PROGRESS / NOT PASSED.


### 2026-12-11 — V5/history VBA source comparison prepared; exact-head CI GREEN

- Added `Python/tools/compare_private_v5_vba_source_readonly.py` and `Tests/test_compare_private_v5_vba_source_readonly.py`.
- The new native Windows/Excel diagnostic inventories each VBA component by component name and canonical source SHA-256, then compares the private V5 against operator-supplied historical S–X XLSM workbooks. It reports exact source matches, missing component names and source digests only; it never prints or writes VBA source. Inputs must be existing XLSM files under an explicit private root and outside the public repository. Every workbook opens ReadOnly with `AutomationSecurity=3`, events disabled, and closes with `SaveChanges=False`. No macros are invoked.
- Synthetic tests cover canonical line endings, exact source match/difference, missing historical components, path containment, symlink/extension rejection and no source-text disclosure.
- Exact combined HEAD `782d931e4b61e54606e07d2caba15b6bfde13813`, GitHub Actions run `48888645207`: **4/4 SUCCESS**. Windows full regression: 3553 passed, 30 warnings. Ubuntu full regression: 3552 passed, 1 skipped, 32 warnings. Synthetic safety passed on both Windows and Ubuntu.
- This is source/CI validation only. Neither diagnostic has yet been run against the operator's private V5 workbook. The **first PC gate remains** `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` against `%USERPROFILE%\\Documents\\DIOMIL_PRIVATE\\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. Run that first; do not jump to the S–X source comparison until the ledger identity is GREEN.
- After the ledger gate is GREEN, run the new source comparison with the actual private historical S–X XLSM paths, all under the same private root. Do not guess filenames or locations. If historical copies are unavailable, report which labels are missing; do not substitute repository source revisions for embedded workbook source.
- No local PC sync is implied. No private workbook was opened, saved or macro-executed by this mobile/GitHub work. No clinical content or source text was committed. Acceptance remains 8/72, D01.1 IN_PROGRESS / NOT PASSED, privacy acceptance NO, operational acceptance NO.


### 2026-12-12 — Operator PC V5 ledger identity gate: MISMATCH (fail closed)

Operator executed the documented native diagnostic against the private V5 candidate:

```text
H10_V5_LEDGER_MODULE_DIAGNOSTIC=COMPLETE
WORKBOOK_OPEN_READONLY=YES
MACROS_DISABLED=YES
LEDGER_HEADERS_MODERN_A_L=YES
MODULE_PRESENT=modDailyChangeLedger
MODULE_SOURCE_MATCH=NO
EXPECTED_MODULE_LINES=546
ACTUAL_MODULE_LINES=459
EXPECTED_MODULE_SHA256=073e2d7ee259cf76148019efcfe87b4080a306aafb12b58aa946485c4db691d4
ACTUAL_MODULE_SHA256=9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
H10_V5_LEDGER_MODULE_STATUS=MISMATCH
EXIT_CODE=3
```

Interpretation: the private V5 candidate has the modern A:L ledger headers and the expected component name, but its embedded VBA source is not the currently approved 546-line canonical in-place module. This is a genuine identity mismatch, not a COM/access failure. The candidate was opened read-only with macros disabled and was not saved; no macro was executed.

Historical context reviewed on 2026-12-12: the in-place ledger module at commit `96ecd6ccb938aabb1630e14d166569317b5167cd` contains 460 extracted VBA lines (459 non-empty/source lines in the historical operator comparison) and was previously measured against the V5 component as non-identical (34 difference blocks). The current approved source at `b0d0d5fadc44ff06c17c87f6a17c5dfac8389999` contains 547 extracted lines including the terminal newline (546 logical source lines), matching the approved 546-line contract. Equal/near-equal line counts do not establish provenance or safety.

**Stop rule:** do not run the S–X comparative workbook diagnostic yet, do not install/replace the module, do not save V5, and do not bridge to legacy A:S Restore. The first V5 ledger identity gate remains NOT PASSED. Next work is source-only provenance analysis to identify the exact approved historical module contract and explain the 459-line embedded variant; any proposed remediation must be built only into a new disposable candidate and separately reviewed. The 2026-12-11 S–X diagnostic and its 4/4 CI success validate only the diagnostic code, not this private workbook's module identity.

Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy acceptance NO; operational acceptance NO.


### 2026-12-12 — Re-check of actual private demo shell inheritance: V5 may be an intermediate candidate, not proven intake shell

A source-level cross-check of the official acceptance tracker and native seed path materially changes the investigation:

- The V5 checkpoint identifies its immediate source as `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm` (762,065 bytes; SHA256 `444D99C7D3F1ECF785C61EAD3A3E468905853D152BB392E9C93FDBCAB24888FE`). The filename and location identify this as an OLE-restored preview artifact, not proof of the canonical approved empty intake shell.
- V5 was created as a clean-shell candidate from that source. The V5 ledger identity mismatch may therefore reflect inherited intermediate VBA, rather than identify the correct final demo shell.
- More importantly, the official tracker § “Final private demo shell inheritance path clarified” states that `prepare_real_data_practice_demo.py::run_private_trial` passes the explicit operator-supplied `--shell` to `seed_trial_demo_workbook`; the native seed byte-copies that exact shell and does **not** install, replace or migrate the daily ledger. `assert_clean_native_demo_shell` checks that an existing ledger has no data rows, but does not validate ledger headers or embedded module identity.
- Therefore the actual final demo's ledger schema and VBA are inherited from the exact `--shell` path. The repository does not establish that the private V5 candidate is the approved `--shell`, nor does it establish which other private workbook is the approved intake shell.
- `build_unified_preview.py` / registration-menu builder installs the modern A:L ledger, while the separate daily-restore bridge preview is legacy A:S. Neither is evidence that the actual `--shell` used by the private seed workflow was built from either path.

**Corrected next step:** stop treating the V5 candidate as the presumed canonical source. On the operator PC, inventory only filenames, sizes, timestamps and SHA-256 values of existing XLSM files under the private DIOMIL directory and known preview folders; do not open/save any workbook or print clinical content. Reconcile this inventory against the recorded source hash above, original master provenance, and any actual `--shell` argument used in a real-data preflight/build. Then select the approved intake shell from evidence, not from filename resemblance. Only after identifying that exact shell should its ledger headers and embedded source be inspected ReadOnly with macros disabled.

No workbook was opened or modified during this source review. No clinical data was read. The prior V5 mismatch remains valid for that candidate but is not evidence that the canonical approved intake shell is mismatched. Do not patch V5, install modules, run Restore/Apply, or perform the S–X workbook comparison yet. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


### 2026-12-12 — Native VBA inventory comparison V5 versus S–X (metadata-only)

Operator uploaded `DIOMIL_V5_SX_VBA_INVENTORY.txt` (1,476 lines; UTF-16 text). It records seven native Excel inventory runs. Each candidate was opened ReadOnly, macros disabled before open, events disabled; source workbook hash unchanged; VBA source text, cell values and formulas were not printed; no workbook was modified. A warning was recorded that Excel manual calculation mode was unavailable due to a COM error; this does not invalidate the inventory fields but must remain visible as a diagnostic caveat.

Workbook identities from the report:
- V5 `DIOMIL_H10_CLEAN_SHELL_V5.xlsm`: 716,438 bytes; SHA256 `dbe6faafc87548502afa58a0d095b419f7a209f3c1e69e75d66ed04921eef958`; 66 VBA components.
- S: 523,771 bytes; SHA256 `da624fa2ccda2651191a09220500b3add4d2097e792a5b35226a8b5a12a4c90e`; 54 components.
- T: SHA256 `2d177df824e45caef7b850479acd3927c2c0b56bb4c6c37773d0b6fac2f602fc`; 54 components.
- U: SHA256 `a2c42304d4d9b72ed447242726d4cd4ac1eb75da75b2352ff681e2dfae94ce17`; 54 components.
- V: SHA256 `1dd912b91d232e631897fa99bf2a309d39c809add5fa8d0b1b912844695ec80e`; 54 components.
- W: SHA256 `4fb71926f998f3b3b86e572c82b55f327707b722feef9520c85699765a97c908`; 54 components.
- X: SHA256 `06e1eebb752b38a7a461902eea0c9b4442de872e9418ebd9043ff695f7499561`; 54 components.

Comparison by component identity and CodeModule line count:
- V5 contains all 54 component identities present in S–X plus 12 additional components: `modDayAmendmentAction`, `modPatientHistoryReport`, `modTherapistHistoryReport`, `modUnifiedDaySave`, and eight additional document modules with Excel-generated names.
- Against S, V5 line counts differ in `Module1` (618 vs 617), `Module10` (125 vs 124), `Module2` (396 vs 395), `Module3` (66 vs 51), `Module4` (929 vs 928), `modCloseDayAction` (429 vs 363), and `modDailyInputAction` (674 vs 622).
- `modDailyInputAction` progresses by line count across S/T/U/V/W/X: 622/632/641/660/660/674. V5 also reports 674 lines.
- All other shared component line counts are equal across S–X and V5 in this inventory.
- The inventory reports `modDailyChangeLedger` as 461 CodeModule lines in every candidate, including V5. This line-count field is not a source identity check and must not be conflated with the separate source-extraction diagnostic reporting 459 logical lines and a SHA256 mismatch.

Interpretation limits: this inventory proves component names/types/counts and line counts only. It does NOT compare VBA source bodies, establish a parent/child relationship, or prove that V5 was built from X. Similar line counts (including the 674-line `modDailyInputAction`) are clues only. The V5's 12 additional components and 66-component project suggest it may be a later/expanded workbook, but provenance is not established.

**Next action:** retain the metadata-only result; do not infer that X is the correct master or that V5 is the final shell. Continue identifying the actual operator-selected `--shell` and approved intake workbook by file hashes and build provenance. Only then perform targeted source-body comparison for the relevant components. No module replacement, workbook Save, Restore/Apply, or operational acceptance. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


## 2026-12-14 — V5 embedded ledger VBA identity read-only: MISMATCH, private shell untouched

Operator ran `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` against private `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. The diagnostic finished with exit 3 and `H10_V5_LEDGER_MODULE_STATUS=MISMATCH`. Confirmed:
- `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`.
- Exact `LEDGER_HEADERS_MODERN_A_L=YES`; module `modDailyChangeLedger` present.
- Embedded module does NOT match the previously assumed source template: 459 logical lines vs 577 expected (template), SHA-256 `9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826` vs `f1cb427b1a371c70dd399f8a6af5e7fa3f7f95065c463b9249472ecd9140209f`. First divergent line is 10: expected `Public Function DailyChangeLedgerSchemaVersion() As String`; actual `Public Sub ValidateDailyChangePayload(ByVal parts As Variant)`. Not a case-only mismatch. Do not equate sheet header identity with VBA behavioral identity.
- This is consistent with the earlier private metadata inventory showing `modDailyChangeLedger` in V5 and S–X is not the final verified modern module. That inventory compared line counts only; no lineage is inferred.

**Further source audit found the diagnostic itself compared with pre-transform `daily_change_ledger_in_place_vba.VBA_CODE`, whereas the real canonical installer `install_daily_change_ledger` installs `build_in_session_modern_ledger_vba(VBA_CODE)`. Corrected the diagnostic to compare against the exact installer-transformed source, with regression test. Commits `69472406044133ee76ef80f0ce982498735fbada` (code) and `1ba55dd9bf948947e532a3df15b685cbe9805770` (test). These do NOT alter the V5 candidate and do NOT make its existing module accepted. No need to rerun V5 read-only identity merely to reconfirm known old module; only validate a *new*, separately created disposable/private candidate after its intended installation.

**Operational disposition:** V5 remains a preserved PRIVATE CANDIDATE, **NOT an approved final shell**. Do not replace its embedded module in place, run production Restore/Apply, or seed actual patient data into an unverified module. Next engineering work is a safe, explicit private candidate upgrade path: inspect all relevant VBA dependencies, create a NEW copy under private directory with exclusive filename, install the exact reviewed modern A:L in-session payload using the canonical installer under strict version/schema preflight, save/reopen, then perform read-only full identity and UI/contract testing on the new copy. No blind patch of V5; protect original SHA and source. Grouped Save remains disabled; real-data privacy and operator acceptance are separate gates.


### CI confirmation for corrected expected installer module (2026-12-14)

GitHub Actions run `49398372775` triggered by test commit `1ba55dd9bf948947e532a3df15b685cbe9805770` completed all four jobs successfully:
- Windows full regression: 3,791 passed.
- Ubuntu full regression: 3,790 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

This establishes **source/CI correctness of the adjusted comparison and its test**, not VBA identity of the preserved private V5, which remains MISMATCH/NOT APPROVED. Next engineering prerequisite before constructing any new private shell copy: audit `modDailyInputAction` patch markers and ancillary component compatibility for the canonical modern A:L installer.


### 2026-12-14 — V5 modDailyInputAction installer compatibility preflight prepared

A code-only audit of canonical `install_daily_change_ledger` confirmed that it modifies both `modDailyChangeLedger` and `modDailyInputAction`, with `patch_daily_input_for_ledger` requiring exact unmodified preflight, apply, rollback and refresh markers. The current V5 has **not** been proven compatible with these markers; a source-line count or A:L ledger headers is not sufficient.

Added safe read-only operator diagnostic `Python/tools/diagnose_h10_v5_daily_input_ledger_patch_readonly.py`, tested in `Tests/test_h10_v5_daily_input_ledger_patch_readonly.py`. It opens only an explicit private XLSM outside the repo in a fresh native Excel instance, with macros disabled BEFORE open and `ReadOnly=True`. It checks exact modern A:L header cells/VeryHidden, fetches only the `modDailyInputAction` standard VBA module, runs the production patch transformation strictly **in memory**, confirms a nonidentity patch, never installs, saves, runs macros, logs the source, or outputs private data. Any missing marker is a fail-closed `MISMATCH`; native COM problems are `SAFETY_STOP`.

Commits `ac76ac59455b4a37eee2e45c49aaf2ac72775b03` and `55d68063dc9b7784520a891aa5955ab5f221edd7` (diagnostic source); `81649d911361819baefa9f9ddae36fa1f16adf7c` (focused tests). CI verification pending. **No new private shell copy exists and V5 remains preserved/not approved.** After CI green, operator may run the single read-only compatibility check on V5, then decide whether a new disposable private copy with fully verified module dependencies can safely be built. There is NO permission to alter V5 itself, any production workbook, or the real-data workflow.


### 2026-12-14 — V5 modDailyInputAction compatibility diagnostic CI 4/4 GREEN

Exact test commit `81649d911361819baefa9f9ddae36fa1f16adf7c`; GitHub Actions run `49398867112` all four jobs SUCCESS:
- Windows full regression: 3,797 passed.
- Ubuntu full regression: 3,796 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

The source/test scope of `Python/tools/diagnose_h10_v5_daily_input_ledger_patch_readonly.py` is confirmed by CI. The private V5 `modDailyInputAction` compatibility is **not yet measured**. The next **single PC-only** check is read-only, macro-disabled, and uses the existing private V5; it does not install or save VBA. On an incompatible marker, preserve the workbook and do not attempt installation. The existing five-adapter synthetic native acceptance remains GREEN and need not be repeated.


### 2026-12-14 — V5 modDailyInputAction mismatch confirmed, classification prepared

The operator executed the macro-disabled, read-only compatibility diagnostic against the private V5 after a green Git sync. Actual evidence:
`H10_V5_DAILY_INPUT_LEDGER_PATCH_DIAGNOSTIC=COMPLETE`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `LEDGER_HEADERS_MODERN_A_L=YES`, `DAILY_INPUT_MODULE_PRESENT=YES`, `DAILY_INPUT_PATCH_MARKERS_COMPATIBLE=NO`, `DAILY_INPUT_PATCH_WOULD_CHANGE_MODULE=NO`, `H10_V5_DAILY_INPUT_PATCH_PREFLIGHT=MISMATCH`, `PATCH_PREFLIGHT_EXIT_CODE=3`, `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`. No source workbook was altered.

This means the installer **cannot apply its exact transformation to the current V5 module**, but does not yet reveal whether any anchor is already patched, replaced by another historical version, or genuinely missing. Do NOT infer that an old VBA variant can be blindly replaced; do not make a new candidate or run installer at this stage.

A more informative **read-only marker classifier** was added to the existing compatibility diagnostic, reusing the actual trusted production installer's literal patch anchors (not a drift-prone second copy). It reports only five bounded stage states `OLD`, `PATCHED`, `BOTH`, or `ABSENT`: `PREFLIGHT`, `APPLY`, `ROLLBACK_FILTER`, `ROLLBACK_RECOVERY`, `REFRESH`. This does not log the embedded VBA, cell contents or private paths. Commits `d40e3aa2f2e3cd384233c7a730b9749a86763671` and `4e5e45aeadbd8966df4f1bbe52a54d37143278b7` (targeted regression). CI of these commits must be checked before invoking the classifier.

Next PC step, after CI green: rerun only the **now enriched read-only classifier** once against the unchanged private V5 and record the five states; its final exit code will remain 3 if original patchability remains MISMATCH. An intentional mismatch is not installation permission. After evidence arrives, reconcile the dependency with the actual V5 VBA variant and plan a new isolated private candidate only if the specific module integration can be proven safe.


### 2026-12-14 — V5 exact marker classifier result and real CRLF normalization correction

Operator's preserved read-only output reported `GIT_SYNC=GREEN`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `LEDGER_HEADERS_MODERN_A_L=YES`, `DAILY_INPUT_MODULE_PRESENT=YES`, and `DAILY_INPUT_MARKER_PREFLIGHT=ABSENT`, `DAILY_INPUT_MARKER_APPLY=ABSENT`, `DAILY_INPUT_MARKER_ROLLBACK_FILTER=ABSENT`, `DAILY_INPUT_MARKER_ROLLBACK_RECOVERY=ABSENT`, `DAILY_INPUT_MARKER_REFRESH=ABSENT`. Installer patchability `NO`, exit 3, workbook saved NO, macros executed NO.

**Important source audit:** the newly introduced classifier had a real line-ending bug: `classify_installer_markers` was replacing escaped backslash sequences rather than actual carriage return/line feed characters. Unlike the production `patch_daily_input_for_ledger` (which already normalizes actual CRLF/CR correctly), the classifier could falsely show `ABSENT` for all five exact marker snippets when VBA text came from Excel with CRLF line endings. Therefore **do not treat five ABSENT statuses as definitive evidence of a fundamentally different implementation**. Patchability `NO` is still the actual result of the production in-memory patcher and remains a real blocker.

Fixed only the classifier's line-ending normalization to actual `\r\n`/`\r` with source commit `bb5b45220b506569f9f5422db18c7203eef39289`; tests for LF, CRLF and CR source inputs added in `d8d97920e11683cee09d527764eb5c375c6d4b9d`. Check CI before asking the operator for ONE macro-disabled, read-only rerun. No installer invoked, no production workbook touched, no candidate created, V5 unchanged. If rerun still shows all ABSENT, the next safe distinction is normalized procedure-level/marker-family classification rather than guessing a patch.


### 2026-12-14 — CRLF classifier correction CI 4/4 GREEN

For test commit `d8d97920e11683cee09d527764eb5c375c6d4b9d`, GitHub Actions run `49401134489` finished all four jobs SUCCESS:
- Windows full regression: 3,801 passed.
- Ubuntu full regression: 3,800 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

The revised read-only classifier correctly normalizes actual LF, CRLF and CR source endings in synthetic tests. This is **NOT** a pass for the private V5 patchability gate. Next bounded PC action is a one-time macro-disabled/read-only classifier of V5 against the corrected source, with the five stage statuses returned. Preserve V5 and do not install VBA.


### 2026-12-14 — All five V5 DAILY_INPUT ledger integration anchors are ALREADY PATCHED

The operator completed the corrected, read-only native inspection with `GIT_SYNC=GREEN`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `LEDGER_HEADERS_MODERN_A_L=YES`, `DAILY_INPUT_MODULE_PRESENT=YES`. Every exact production post-patch marker is present:

- `DAILY_INPUT_MARKER_PREFLIGHT=PATCHED`
- `DAILY_INPUT_MARKER_APPLY=PATCHED`
- `DAILY_INPUT_MARKER_ROLLBACK_FILTER=PATCHED`
- `DAILY_INPUT_MARKER_ROLLBACK_RECOVERY=PATCHED`
- `DAILY_INPUT_MARKER_REFRESH=PATCHED`

The old-marker-to-new-marker installer transformation still returns `DAILY_INPUT_PATCH_MARKERS_COMPATIBLE=NO`, `DAILY_INPUT_PATCH_WOULD_CHANGE_MODULE=NO`, `H10_V5_DAILY_INPUT_PATCH_PREFLIGHT=MISMATCH`, exit 3, because it requires the ORIGINAL anchors for a first-time patch. This is **NOT evidence that the five integrations are missing**. Rather, they are already present in the V5 VBA source. The result does not prove complete module body identity, successful VBA compilation, runtime behavior, ledger compatibility or overall demo acceptance. The V5's embedded `modDailyChangeLedger` remains distinct from the currently reviewed modern installer payload (prior read-only mismatch, 459 vs 577 raw-template logical lines), and still needs an isolated reconciliation.

**Decision:** do not call `patch_daily_input_for_ledger` again on V5; do not make that existing source patcher idempotent based on five markers alone. Do not repair V5 in place. Next engineering milestone is to design/implement an **explicit fresh-private-copy upgrade path** which preserves the already patched `modDailyInputAction` byte-for-byte, verifies modern A:L ledger identity and exact intended source for the new ledger module, and replaces ONLY `modDailyChangeLedger` in a uniquely named private disposable candidate, subject to all unrelated VBA/component and privacy guards. Ensure this path remains closed until its preconditions are independently verified. Synthetic five-adapter Restore acceptance stays GREEN, live production Restore/Apply stays CLOSED; do not repeat already accepted native tests.


### 2026-12-14 — New private V5 LEDGER-ONLY candidate builder implemented (NOT EXECUTED)

Based on confirmed operator read-only native evidence, all five `modDailyInputAction` integration anchors in private V5 are already `PATCHED`. The modern ledger installer cannot safely rerun its first-time patcher and must not overwrite already patched `modDailyInputAction`.

New, separate tool `Python/tools/build_h10_v5_ledger_private_candidate.py` prepares a **fresh output-only private candidate**, with tests in `Tests/test_build_h10_v5_ledger_private_candidate.py`. The tool is NOT executed and no new private workbook exists. It:
1. Requires an existing private source named exactly `DIOMIL_H10_CLEAN_SHELL_V5.xlsm` outside Git and a nonexistent sibling `.xlsm` output inside `DIOMIL_PRIVATE`, plus operator-supplied exact SHA-256 for the source.
2. Runs existing `assert_clean_native_demo_shell` on source before copying; source is opened in native Excel only read-only, with macros disabled BEFORE Open.
3. Requires exact modern A:L VeryHidden ledger, the previously observed V5 `modDailyChangeLedger` source hash `9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826`, and exactly one of each **patched** `modDailyInputAction` integration anchor. Rejects old/partial/duplicate marker states.
4. Captures all existing VBA component names/types/canonical code hashes, creates new output exclusively (never overwrite), and changes **only** `modDailyChangeLedger` in the output workbook to the exact `build_in_session_modern_ledger_vba(VBA_CODE)` payload, keeping the already-patched daily-input module and all other VBA untouched.
5. Saves ONLY new output, closes, reopens read-only with macros disabled, and asserts exact ledger module source hash plus unchanged name/type/source hashes for every other VBA component. Checks original source SHA again. Any failure is safety stop, preserves new output if created; does not execute VBA/Restore/Apply.

Code commit `be1e1bde712200f2aff00c98ef0595a0382812d0`, tests commit `72206aa5e9c3792fade3bcfb31af89dd9ff0f8b0`; CI verification pending.

**Boundaries:** This is the first concrete code for the **new private candidate creation path**, not a completed native Excel proof, not an actual workbook, not a fully validated UI, privacy or clinical demo. No operator PC action until CI gate green and code/safety review. If the private source's current SHA differs from the earlier V5 inventory, stop rather than substituting another workbook. Do not touch the private V5 source or original patient workbook. Operational Restore/Apply stays closed and existing five-adapter synthetic native acceptance remains GREEN without rerun.


### Candidate builder final safety hardening and CI

Initial builder test commit `72206aa5e9c3792fade3bcfb31af89dd9ff0f8b0` passed GitHub Actions `49402431907` all four jobs: Windows full regression 3,807 passed; Ubuntu 3,806 passed, 1 skipped; synthetic safety 233 passed on each platform.

Added post-save `assert_clean_native_demo_shell(output)` on newly persisted candidate before read-only VBA reopen, and precise tracking of exclusive output creation even if the copy fails midstream. Code `2c7872ac5300d663879925e96a11003fe01f43df`; tests `2aa2bd35c2cb794c0e4015e68ff52eacd482ea6e`. CI for this final safety enhancement must be checked before invoking it on PC. No existing private workbook or source patient data has been opened/changed by ChatGPT and no private candidate has been built yet.

Strict scope: only synthetic CI and code review of the new isolated-copy tool. Native VBA readback and UI smoke, full workbook metadata/drawing validation, patient-data privacy, clinical and operational approval remain PENDING.


### Candidate builder final source CI GREEN (2026-12-14)

Safety-hardened builder test commit `2aa2bd35c2cb794c0e4015e68ff52eacd482ea6e` passed GitHub Actions `49402808992`, four of four jobs SUCCESS:
- Windows full regression: 3,807 passed.
- Ubuntu full regression: 3,806 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

The builder is now **source/CI validated**, but NOT native Excel validated and no private candidate has yet been created. The next optional PC action is a single guarded exclusive-output attempt in `%USERPROFILE%\Documents\DIOMIL_PRIVATE`, with SHA-pinned V5 and no production workbook opens or Restore/Apply macro calls. Any SAFETY STOP preserves the output and requires forensic inspection before retry. Passing this build would establish only a new ledger-module-updated private candidate plus exact VBA readback and empty-shell preflight, not a fully functioning demo or privacy/operational acceptance.


### 2026-12-15 00:03 PC — First new private ledger candidate build stopped, preserved

Operator executed the SHA-pinned V5 ledger-only builder at synced HEAD `b90d69a899d8dace08f577c52f773b6b404a1a33`. The output reported `GIT_SYNC=GREEN`, `V5_LEDGER_NEW_PRIVATE_CANDIDATE=SAFETY_STOP`, `ERROR_CLASS=RuntimeError`, `PRESERVE_CREATED_OUTPUT=YES`, `PRIVATE_CANDIDATE_BUILD_EXIT_CODE=2`. Preserved private artifact: `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_000305_116.xlsm`. **Do NOT delete, overwrite, open with macros enabled, or rerun builder**. The preflight had already completed and exclusive output had been created; the generic RuntimeError does not reveal whether candidate opened, was saved, or had its module replaced. Do not call it successful or corrupted without independent evidence. Original V5 source was only opened read-only by the builder and retained its SHA-pinned identity before copying.

A separate **read-only forensic tool** `Python/tools/inspect_h10_v5_failed_ledger_candidate_readonly.py` was added. It inspects only the existing preserved private V5 and candidate with macro-disabled read-only Excel, independently reports the clean-shell status of the candidate, ledger A:L headers, VBA component identity/unchanged non-ledger source hashes, whether ledger module matches old or expected transformed modern source, and verifies original V5 SHA. Fixed-stage diagnostics and no private source, paths or patient data printed. No workbook writes, repairs or additional output. Code commit `507e90f5a63c8aee2bdf8f3877e298bb5cf5e8a7`, focused tests `ef5411eacdb20fbdbf72b407fa6a4c9dc6e182cd`; verify CI first. Next operator PC action after CI is **only this one read-only forensic inspection** of the preserved original and output. This is diagnostic evidence, not permission to resume writes. The previously accepted five-adapter synthetic Restore gate is not to be rerun.


### 2026-12-15 00:?? — Preserved candidate native forensic: clean, non-ledger VBA identical, ledger differs from both old and expected

The operator completed the independent read-only forensic after syncing git GREEN. Exact results:
- `PRESERVED_LEDGER_CANDIDATE_FORENSIC=COMPLETE`, `SOURCE_SHA256_UNCHANGED=YES`, `CANDIDATE_EMPTY_SHELL_PREFLIGHT=YES`.
- `SOURCE_COMPONENTS_READ=YES`, `CANDIDATE_COMPONENTS_READ=YES`, `MODULE_IDENTITIES_EQUAL=YES`, `NON_LEDGER_COMPONENTS_UNCHANGED=YES`.
- `SOURCE_LEDGER_ORIGINAL_MATCH=YES`, `CANDIDATE_LEDGER_ORIGINAL_MATCH=NO`, `CANDIDATE_LEDGER_EXPECTED_MATCH=NO`, `CANDIDATE_LEDGER_MODULE_STANDARD=YES`, `CANDIDATE_HEADERS_MODERN_A_L=YES`.
- `WORKBOOKS_OPENED_READONLY=YES`, `MACROS_DISABLED=YES`, `WORKBOOKS_SAVED=NO`, `MACROS_EXECUTED=NO`, `FORENSIC_RESULT=MISMATCH`, exit 3.

**Evidence interpretation:** the preserved new candidate is a structurally clean private shell with unchanged unrelated VBA components and a replaced ledger standard module, but that module does NOT match the exact transformed modern installer source. The generated module is distinct from BOTH the old V5 source and the expected new source. No proof of semantic equivalence, VBA compile, correct runtime behavior, or valid demo. No rebuild or patch of the preserved artifact.

Audited `canonical_source`: it only normalizes line endings/trailing newlines, so a change in identifier case, VBA editor rewrite, unexpected omitted lines or altered literals will fail the SHA gate. To discriminate without disclosing any private VBA text, enriched the *same* read-only forensic inspector to report actual/expected line counts, count of differing lines, changed quoted-literal lines, case-insensitive match, and first divergent line **number only**, plus existing module/hash/structural flags. The reporter exposes no source snippets or patient data and does not write the workbook. Code commit `e005165b9bb1cf87694437ad5003d50f1e2644cb`; regression test `28582852c15f1a39b39de6d06c049f42deca0458`. Verify CI first, then one bounded read-only forensic inspection of the SAME preserved candidate. **Do not relax strict source-readback requirement** based solely on casefold/literal similarity; only use metrics to diagnose exact root cause. Real-data demo and Restore/Apply stay closed.


### 2026-12-15 — Preserved private candidate forensic result and source correction

Operator's macro-disabled read-only forensic (after exact branch sync) completed with
`FORENSIC_RESULT=MISMATCH`, exit 3. Source hash, empty-shell preflight, component
identities, all non-ledger components, original-source Ledger identity, A:L headers
and standard-module type all passed. Candidate Ledger has 820/820 expected lines;
55 lines differ by casing only. `CANDIDATE_LEDGER_CASEFOLD_MATCH=YES`,
`CANDIDATE_LEDGER_CHANGED_LITERAL_LINES=0`, and
`CANDIDATE_LEDGER_LITERALS_EXACT=YES`. No workbook saved or macros executed.

Root cause narrowed to Excel/VBA identifier recasing during AddFromString/Save.
The builder's previous exact canonical SHA readback gate rejected this otherwise
case-equivalent module. Do not edit the preserved failed candidate or original V5.

Source correction committed on the active branch: builder now checks exact ordered
canonical line count, full per-line casefold equivalence, exact VBA quoted literals,
standard module type, all other VBA component identities, intact source SHA and
the existing clean-shell contract before reporting the new
`LEDGER_MODULE_READBACK=CASE_INSENSITIVE_WITH_EXACT_LITERALS` gate.
Tests cover harmless identifier recasing and rejection of changed literals,
declarations and inserted lines. A new unique disposable candidate is required
to demonstrate native acceptance; previous forensic remains MISMATCH and was not
retroactively reclassified. CI and operator-PC outcomes after this correction
are separate, pending proof; operational and privacy acceptance remain NO.


### 2026-12-15 19:56 — Native private Ledger candidate built GREEN

The operator safely fast-forwarded the local branch to exact HEAD
`d4bfa7c83af628a41fe1885be74ad9d1ff8b2d38` (`GIT_SYNC=GREEN`).
A first local pytest attempt displayed twenty passing dots but exited 1
during pytest's Windows temporary-symlink cleanup (`WinError 5` on
`pytest-current`), so the production guard correctly stopped before
the build. The operator reran those two focused test files using an
isolated unique pytest `--basetemp`: **20 passed in 2.80s**, actual
`FOCUSED_TEST_EXIT_CODE=0`, `FOCUSED_TESTS=GREEN`.
The original failed pytest invocation is not itself a complete pass.

The corrected builder then created a **new exclusive private output**:
`%USERPROFILE%\\Documents\\DIOMIL_PRIVATE\\DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_195616_020.xlsm`.
Operator's native Windows Excel result:
```text
V5_LEDGER_NEW_PRIVATE_CANDIDATE=GREEN
SOURCE_SHA256_UNCHANGED=YES
LEDGER_MODERN_A_L=YES
DAILY_INPUT_MODULE_UNCHANGED=YES
OTHER_VBA_MODULES_UNCHANGED=YES
LEDGER_MODULE_READBACK=CASE_INSENSITIVE_WITH_EXACT_LITERALS
NEW_CANDIDATE_CREATED=YES
MACROS_EXECUTED=NO
PRODUCTION_RESTORE_APPLY=NOT_INVOKED
OPERATIONAL_DEMO_ACCEPTANCE=NO
BUILD_EXIT_CODE=0
LEDGER_PRIVATE_CANDIDATE=GREEN
```
The exact native proof is for the private **clean shell and installed Ledger**
with unchanged other VBA components. The previous preserved failed candidate
remains unchanged and is not retrospectively GREEN. CI for source correction:
GitHub Actions `49606434417` at `d4bfa7c8`, **4/4 SUCCESS**.
No patient-data seed, runtime macros, buttons, Restore/Apply, grouped Save,
comprehensive privacy scan or operational acceptance was performed.

**Next scoped gate:** independently inspect the newly created private candidate
read-only and macro-disabled for full shell/privacy/controls/worksheet ownership
before any executable UI smoke. Any workbook execution or use of real patient
data remains a separate authorization and native acceptance gate. D01.1 remains
IN_PROGRESS, acceptance 8/72 unchanged, privacy acceptance NO.


### 2026-12-15 — Application-contract identity seam aligned to new native candidate

After the operator's confirmed new private Ledger candidate GREEN, a source-only
review found the app-level `assert_application_contract` identity gate still
compared `modDailyChangeLedger` **only** to base `VBA_CODE`, even though the
approved private Ledger builder installs
`build_in_session_modern_ledger_vba(VBA_CODE)` (820-line guarded variant).
This would falsely block subsequent app-contract validation of the new demo
candidate despite its native Builder GREEN. Source change `62c1e331` makes
the application identity verifier accept **only** the two explicitly approved
modules (base and guarded in-session variant), via the existing literal-safe
`equivalent_vba_readback`. Test change `ecd26614` covers the guarded
module with identifier recasing and rejects a modified Restore guard. Existing
base-module tests are retained. The change does not install VBA, write an
XLSM, enable Restore/Apply or assert operational acceptance. The new source
change requires its own CI and operator-PC gate; the previous 4/4 CI on
`d4bfa7c8` does **not** cover this later delta.


### 2026-12-15 20:?? — Private native application contract: known Journal OLE blocker confirmed, NOT a new failure

Operator fast-forwarded to `3dc741142fb7c58deb138935fe96be58815085b8`
and ran the 11 focused application-contract tests: **11 passed**,
`APP_CONTRACT_TEST_EXIT_CODE=0`. The real macro-disabled/read-only
`assert_application_contract` on
`DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_195616_020.xlsm`
failed closed with the exact missing required VBA component
`modDailyInputJournal` (`APPLICATION_CONTRACT_EXIT_CODE=1`).
`CANDIDATE_SHA256_UNCHANGED=True`. This was a real, correctly rejected
integration contract, not a Ledger source-readback regression.

**Historical reconciliation, crucial:** The *same* missing journal
component had already been recorded on the 2026-12-12 ledger-only private
candidate in `Documentation/DIOMIL_V5_JOURNAL_OLE_BLOCKER_20261212.md`.
The older journal completion builder reached
`VERIFY_SAVED_EMBEDDED_USERFORM_OLE_STREAMS` and stopped with
`VbaFormStorageError`: 10 forms, 17 changed OLE streams, not proven safe.
A no-edit/no-edit control showed even plain Excel Save can change
20 UserForm f/o streams reproducibly, **but** no-edit-vs-journal footprints
differed. Hence the journal insertion was already explicitly BLOCKED.
Do not retry that journal installer or bypass strict UserForm/OLE checks.
The new ledger-only builder changes ONLY the Ledger module and rightly
does not add the Journal. Do not remove `modDailyInputJournal` from
`REQUIRED_APP_COMPONENTS`, add a stub, or claim full application acceptance.

The `application_contract.py` change to recognize the approved bridged
Ledger variant remains valid and is CI GREEN at `3dc74114` run
`49609289739` (4/4 jobs). Its **whole-workbook native contract remains
NOT PASSED** due to the preexisting blocked Journal, not due to that new
source change. The new private ledger candidate is preserved intact.

**Next work priority:** no duplicate Journal OLE diagnostic; resume
source-side D01.1 five-sheet ownership/preflight and distinct read-only
functional design checks. Any future Journal integration needs a
*different independently validated preservation approach*, not a rerun
or a relaxed check. Privacy acceptance NO, operational acceptance NO,
accepted numbered count stays 8/72.


### 2026-12-15 — D01.1 prior native evidence reconciled; do not repeat synthetic five-adapter tests

Follow-on source review after the Journal identity stop confirms the production
five-sheet Restore has **already** advanced beyond the early December
rectangular-copy source audit. `daily_restore_in_session_vba.py::SyncRestoreSheetSet`
now calls the dedicated `sync_daily_restore_transaction_in_session.py` bridge.
`daily_restore_sheet_adapters.py` implements five sheet-specific adapters
with owned boundaries and snapshot/rollback paths. The detailed
`Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md` records
the actual **2026-12-14 FIVE_ADAPTER_NATIVE_ACCEPTANCE=GREEN** from the
operator on disposable synthetic Windows Excel files: the success case,
all five injected adapter failures, rollback, save/close/read-only-reopen
and full state assertions passed, with no existing workbook opened.
This gate is **closed GREEN in its limited synthetic scope**, and the
native diagnostic must NOT be repeated solely because older D01.1 notes
still call it pending.

The `daily_restore_sheet_ownership.py` inventory retains
`BLOCKED_PENDING_NATIVE_FIVE_ADAPTER_ACCEPTANCE` on all five despite
the successful synthetic proof. That conservative write lock is still
correct because **synthetic native success is insufficient to authorize
real operations**. Its diagnostic label can be stale, but do not change
it to `NATIVE_ACCEPTED` or enable `DailyRestoreNativeAccepted` before
independent operational approval.

Newly observed application contract missing `modDailyInputJournal`
remains the previously documented OLE/UserForm blocker, not D01.1
regression. Next high-value work is to find an independently safe Journal
integration/preservation route or conduct distinct read-only functional
UI/privacy checks on the private ledger-only candidate, NOT rerun the
accepted five-adapter native transaction or restart schema research.
Operational/privacy acceptance NO; numbered acceptance baseline remains 8/72.


### 2026-12-15 — Application Contract Journal integrity is now fail-closed in source

A distinct source safety gap was identified: the full
`assert_application_contract` previously required only the **name**
`modDailyInputJournal` among VBA components, but did not check its
actual code or the real protected append-only worksheet. A fake empty
module with the required name could therefore satisfy that single
component-presence subcheck without implementing the approved Journal
gate. This was **not** a bypass of the existing actual private candidate,
which still lacks the module and fails correctly.

Hardened contract (`c75db0e9`):
- Require the exact approved `JOURNAL_MODULE_CODE` in a VBA **standard
  module**, allowing only harmless Excel identifier recasing through the
  existing literal-sensitive `equivalent_vba_readback`.
- Check a genuine `DAILY_INPUT_JOURNAL` worksheet with exact five
  headers, no header formulas, `Visible=2` (VeryHidden), and protected
  contents.
- Reject missing/uninspectable/tampered modules and sheets without
  exposing COM exception text or workbook contents.
- Add narrow tests (`8ef842ef`) for approved source, disabled Apply
  guard tampering, stub, wrong component type, header/protection
  violations and COM error redaction.

This is a **strictness increase**, not a Journal installer or an
operational enablement. The private Ledger-only candidate remains
unchanged and will continue to fail the full contract because Journal
is missing; do not rerun that known failing PC check. The UserForm
FRX/OLE integration blocker is unchanged; do not use a stub to clear it.
Native application acceptance remains NOT PASSED. Accepted count 8/72,
privacy NO, operational NO. CI on this new source/test change is
separate and not yet established at the time of this note.


### 2026-12-15 20:41 Athens — Native read-only Restore inspector: stale-text FAIL, candidate intact

Operator ran `Python/tools/inspect_native_daily_restore_contract.py` against
the correctly identified new Ledger-only candidate
`DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_195616_020.xlsm`,
SHA256 `AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`.
The previous incorrectly assumed SHA `fa1318c6...` belongs to the older
candidate and must **never** be used to pin this file.

Native output: all four `daily.*` checks PASS; ledger
`old_apply_absent`, `safe_anchor`, `old_broad_clear_absent` PASS;
`ledger.canonical_apply=FAIL`, `ledger.change_id_declared=FAIL`.
`RESTORE_CONTRACT_DIAGNOSTIC_EXIT_CODE=3`,
`CANDIDATE_SHA256_UNCHANGED=True`, no Save, no VBA execution,
Apply/Restore not invoked. Local temporary error logs MISSING. This
was a fail-closed **static marker inspection**, NOT evidence that the
native Restore or real transaction executed or failed.

Source cause: the existing inspector only searched for the literal
`ApplyValidatedDailyInputPayload(patchPath)` from the replaced old
Restore executor and the standalone line `Dim changeId As String`.
The currently approved 820-line in-session modern A:L ledger replaces
the old executor with guarded `RunAuthoritativeRestore` while declaring
`changeId` in at least one compound Dim declaration. Thus both old
string checks can be stale for the approved variant. The already GREEN
Ledger module identity evidence remains scoped and authoritative;
this inspector's old two FAILs must not be mischaracterized as corruption.

Correction in source `5482f8a4`, `9ae44f41` now requires literal-safe
full approved VBA identity (base or guarded in-session variant), evaluates
the corresponding guarded path and recognizes `changeId As String`
within a compound declaration. The adjusted focused tests
`14a9f36e` cover approved variants, VBE identifier recasing, mutated
guard literals and rejected fake marker-only sources. The contract now
reports ten booleans including `ledger.approved_source_identity`.
This is a **strictness improvement**, not a relaxation of the gate.

Do not re-run the native inspector until the exact new-head CI is GREEN.
The candidate stays unchanged and Journal is still absent/blocked due
to UserForm OLE. Acceptance remains 8/72, privacy and operational NO.


### 2026-12-15 20:41 Athens — Actual candidate Restore source contract: 10/10 PASS (native read-only)

Operator fast-forwarded to `8235c07b85adf353073d9f91ad3072077763165f` (CI run
`49618365995` 4/4 SUCCESS) and executed the **corrected** inspector
on the private Ledger-only candidate with verified SHA256
`AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`.

Actual native report:
```text
DIOMIL_GIT_SYNC=GREEN
NATIVE APPLY/RESTORE CONTRACT INSPECTION
daily.character_apply=PASS
daily.character_verify=PASS
daily.status_normalizer=PASS
daily.status_character_clear=PASS
ledger.approved_source_identity=PASS
ledger.canonical_apply=PASS
ledger.old_apply_absent=PASS
ledger.safe_anchor=PASS
ledger.old_broad_clear_absent=PASS
ledger.change_id_declared=PASS
Local DAILY INPUT log: MISSING
Local RESTORE log: MISSING
Source unchanged: YES; no macros executed, no workbook saved.
RESTORE_CONTRACT_EXIT_CODE=0
CANDIDATE_SHA256_UNCHANGED=True
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
APPLY_RESTORE_INVOKED=NO
OPERATIONAL_ACCEPTANCE=NO
RESTORE_STATIC_CONTRACT=GREEN
```

This **closes** the exact ten-marker static VBA/source-identity readback
gate in the private candidate. The earlier stale-text mismatch is
resolved, and this scoped native check MUST NOT be repeated solely
to reconfirm it. It does not prove execution, compilation, write
durability, UserForm resource preservation, Journal install, or real
patient operational acceptance.

The distinct next private read-only task is inspecting the two actual
therapist history navigation shape OnAction/visibility bindings. The
existing `audit_private_v5_ui_navigation_readonly.py` was pinned to
the **obsolete candidate SHA** `fa1318c6...`; update only that pin
to the independently observed actual candidate SHA above before use.
No macros/buttons to be clicked and no source workbook modifications.
Overall acceptance 8/72, privacy NO, operational NO.


### 2026-12-15 — Native private therapist-history navigation bindings GREEN (read-only)

Operator fast-forwarded to `b1f3940fec2c60a17f48985825a0640903d5892b`
(CI `49619493430` **4/4 SUCCESS**) and executed
`Python/tools/audit_private_v5_ui_navigation_readonly.py` against the
correctly pinned private Ledger-only candidate
`DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_195616_020.xlsm`,
SHA256 `AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`.

Actual operator readback:
```text
DIOMIL_GIT_SYNC=GREEN
V5_PRIVATE_NAVIGATION_READONLY=COMPLETE
EKAHISTORY_BACK_BINDING=GREEN
EKAHISTORY_MASTER_BINDING=GREEN
SOURCE_HASH_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
JOURNAL_INTEGRATION_ATTEMPTED=NO
OPERATIONAL_ACCEPTANCE=NO
PRIVACY_ACCEPTANCE=NO
V5_PRIVATE_NAVIGATION=GREEN
NAVIGATION_AUDIT_EXIT_CODE=0
CANDIDATE_SHA256_UNCHANGED=True
PRIVATE_NAVIGATION_READONLY=GREEN
```

This closes the **two known THERAPIST_HISTORY_REPORT navigation shape
OnAction/visibility bindings** (back to therapist daily and Master) on
the actual private Ledger-only candidate. The check inspected shapes
read-only and did not click them, instantiate forms, run macros, save,
or verify end-to-end UI behavior. Do NOT repeat this GREEN scope unless
the workbook/buttons are changed. This does not add a numbered D15/D16
operational acceptance or clear the outstanding Journal/UserForm OLE
resource blocker. Acceptance stays 8/72, privacy and operational NO.


### 2026-12-15 — New private patient-history six-button read-only audit prepared

The therapist-history back/Master navigation shape binding audit is
already **native GREEN** and is **not repeated**. A distinct audit is
now available for the six buttons defined in the canonical
`patient_history_report_vba.py::EnsurePatientButtons`:
`Daily`, `Weekly`, `Monthly`, `Overall`, `Back` and
`PersonChart`, with exactly their canonical macro `OnAction`
values. The new `Python/tools/audit_private_v5_patient_history_controls_readonly.py`
uses the previously verified 2026-12-15 Ledger-only private candidate
SHA pin from `audit_private_v5_ui_navigation_readonly.py`; it checks
that each shape exists, is visible, and is bound to the exact expected
macro **in the same workbook**, rejecting external workbook
qualifications. It sets `AutomationSecurity=3`, events disabled,
opens read-only, closes `SaveChanges=False`, and compares the SHA
before and after without printing workbook contents, patient data,
or shape/macro values other than the six known static labels.

Synthetic tests include canonical source mapping, external-workbook
refusal, missing/hidden shape rejection, unapproved candidate SHA
refusal before launching Excel, a synthetic read-only Excel fixture,
and unexpected writable-open refusal. Source `cf9572a2`, tests
`9c04eb79`. CI and **real PC native output pending** at this
checkpoint. This is a new V5 UI binding diagnostic, **not** click-to-disk
functional acceptance, UserForm preservation, role authorization or
permission to run the blocked Journal. Preserve 8/72, privacy and
operational NO.


### 2026-12-15 — Native private patient-history six-button read-only bindings GREEN

Operator synced `dd1675345f60dee2beda6ebe806c669884cfcdb2`
and ran the newly CI-verified
`Python/tools/audit_private_v5_patient_history_controls_readonly.py`
against the exact SHA-pinned private Ledger-only candidate
`DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_195616_020.xlsm`
(`AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`).

Actual private Windows Excel read-only results:
```text
DIOMIL_GIT_SYNC=GREEN
V5_PATIENT_HISTORY_CONTROLS_READONLY=COMPLETE
PATIENT_HISTORY_DAILY_BINDING=GREEN
PATIENT_HISTORY_WEEKLY_BINDING=GREEN
PATIENT_HISTORY_MONTHLY_BINDING=GREEN
PATIENT_HISTORY_OVERALL_BINDING=GREEN
PATIENT_HISTORY_BACK_BINDING=GREEN
PATIENT_HISTORY_PERSONCHART_BINDING=GREEN
CANDIDATE_SHA256_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
JOURNAL_INTEGRATION_ATTEMPTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
V5_PATIENT_HISTORY_CONTROLS=GREEN
PATIENT_HISTORY_AUDIT_EXIT_CODE=0
APPLY_RESTORE_INVOKED=NO
PATIENT_HISTORY_CONTROLS_READONLY=GREEN
```

All **six** native `PATIENT_HISTORY_REPORT` shape visibility/OnAction
bindings are confirmed in the actual private candidate, including the
internal-workbook qualification guard. **This specific read-only gate
is closed and must not be re-run without an actual workbook/code change.**
It did not click buttons, compile VBA, render patient figures, inspect
clinical records, validate authenticated roles, or authorize Apply,
Restore or Journal integration. Keep 8/72 and privacy/operational NO.


### 2026-12-15 — Report eligibility GREEN; return to main Journal/OLE integration gate

Native PC focused prototype result:
`7 passed in 14.00s`,
`REPORT_SESSION_ELIGIBILITY_EXIT_CODE=0`,
`HEAD=9ef20acd0d3fad6bce668135ba4e309d8443411c`,
`DIOMIL_REPORT_SESSION_ELIGIBILITY=GREEN`.
No real PIN, Excel, Windows service or macros; this isolated gate is
closed and does **not** improve 8/72 demo operational acceptance.

The next primary engineering track is the **original V5 Journal OLE
UserForm resource preservation blocker**, NOT another series of
pure-role-policy tests. Detailed source-checked preservation-first
strategy and obsolete old-builder SHA warning are documented in
`Documentation/DIOMIL_V5_JOURNAL_OLE_BLOCKER_20261212.md`
(2026-12-15 demo-critical section). Current verified Ledger-only
private candidate remains unchanged, SHA256
`AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`.
The historical builder pins a different earlier candidate, and cannot
be made safe merely by updating its hash or suppressing the form OLE
assertion. Build and verify an independent **fully fictional** UserForm
preservation strategy first. Do not retry known failed Journal
integration, FRX repeatability, single-save OLE comparative audits,
five-adapter tests or closed read-only navigation checks. D01.1/D08
open, privacy and operational NO, 8/72.


### 2026-12-15 — Visual demo prioritization: operator-visible read-only walkthrough added

Following operator feedback that `8/72` has remained static despite
numerous synthetic CI tests, **stop treating more isolated auth/report
prototypes as the next delivery milestone**. The official 72 acceptance
criteria are for a private real-data *operational* demo. A read-only
visual presentation does NOT satisfy them, but can reveal immediately
which screens can actually be seen by the operator.

A new **interactive but non-mutating Windows Excel presentation**
`Python/tools/walkthrough_private_v5_readonly_demo.py` opens only
the already hash-pinned private Ledger-only candidate using the
existing `validate_private_candidate` identity check, with
`AutomationSecurity=3`, events disabled, links disabled and
`ReadOnly=True`. A separate visible Excel instance shows the existing
MASTER, PATIENT_HISTORY and THERAPIST_HISTORY sheets sequentially and
pauses at each for user visual inspection. It never clicks buttons,
invokes VBA, edits cells, changes protection/visibility or saves.
A hidden/protected sheet that cannot be activated is reported
`UNAVAILABLE` and the presentation stops safely without trying
to bypass workbook protection. The instance closes with
`SaveChanges=False` and independently confirms the source SHA
unchanged. No clinical values or file paths are printed.

Source `9fcd52d4`, fake-COM safety tests `c5112a83`.
**The Windows native visual walkthrough has NOT yet been run and
must not be described as a working functional demo.** It is a
high-visibility inspection tool to help choose achievable screens,
with no Apply/Restore, no Journal insertion, no role authorization,
no real macro execution. If all visible screens can be inspected,
manual feedback can guide which fully wired feature to finish next;
no formal D15/D16/D18 increment is claimed. Native operator run only
after CI GREEN and with explicit conservative no-Save boundaries.

Main Journal/OLE blocker and trusted identity gates persist. Keep
the original private candidate unmodified, acceptance 8/72, privacy/
operational NO.


### 2026-12-15 — ΝΕΑ ΡΗΤΗ ΣΕΙΡΑ ΕΡΓΑΣΙΩΝ ΧΕΙΡΙΣΤΗ (ΑΝΤΙΚΑΘΙΣΤΑ ΠΡΟΤΕΡΑΙΟΤΗΤΑ ΟΠΤΙΚΩΝ ΕΛΕΓΧΩΝ)

The operator explicitly prioritizes: **(1) everyday operational mechanisms,
therapist program, replacements and registrations; (2) reliable statistics,
records and day close; (3) visual formatting/colours; (4) user definitions
for safe pilot distribution; (5) administrator sheet; (6) 15-day individual
patient progress as previously specified**. Full verbatim-priority operating
plan and safety boundaries:
`Documentation/DIOMIL_OPERATOR_DELIVERY_PRIORITY_20261215.md`
(commit `d6ee58b3`). This supersedes any earlier suggestion that visual
walkthroughs, isolated PIN/report prototypes, or arbitrary new audits
are next. Do not silently change the approved functional requirements.

**Immediate technical focus:** trace and complete the existing
registration→therapist schedule→replacement→persist/reopen
operator workflow, reusing already implemented modules and native
evidence. Find the first real missing bridge or broken endpoint
before generating another isolated synthetic subsystem. No
operational Excel write is permitted until its independent safety
gates pass. High-priority clinical-signaling correctness, such
as unfounded infectious yellow highlights, is a safety issue
even while visual polish is deferred.

Official 72-gate criteria and baseline 8/72 unchanged until
specific evidence supports acceptance.


### 2026-12-15 — Nine-step REAL operator acceptance sequence, patient Save NOT READY

The operator ordered the next practical tests as:
(1) register patients and add to their schedule, (2) register students,
(3) retire/remove a therapist while preserving history,
(4) produce therapist daily schedule,
(5) change patient weekdays, times and assigned therapists,
(6) manage therapist absence under historical operator rules,
(7) return from absence and reconcile replacements,
(8) manage patient absence with reasons and full/partial daily omission,
(9) effective discharge. These nine are the overriding **immediate**
daily-workflow priorities; only after them resume other stages.

Source-verified critical finding: the currently defined
`frmNewPatient::cmdSave_Click` is **a preview MsgBox only**, not a
real registration commit; sending patients into it could mislead the
operator into believing they were persisted. Student/therapist
registration forms contain effectful backend+close/save workflows
but are not verified on the private V5. No removal/retirement of a
therapist is authorized, and history must not be deleted.

The full stepwise code evidence, existing modules and test gaps are
in `Documentation/DIOMIL_FIRST_OPERATOR_NINE_WORKFLOWS_20261215.md`
(commit `a9f03e2b`). First action is **complete one safe
fictional end-to-end patient registration→weekly program→therapist
daily Save/reopen** by reusing existing bridges/adapters, with
existing UserForm/JOURNAL/security gates enforced. No genuine
patient input, no therapist deletion and no live VBA until native
integration is independently cleared. Native walkthrough was visual,
not proof of data persistence. Demo 8/72, privacy and operational NO.


### 2026-12-15 22:56 Athens — First nine-workflow step: inspect installed patient entry source

Operator confirmed the nine-stage daily-first workflow priority
and authorized forward progress without using real patient records.
Source review corrected a critical distinction: the *base*
`PATIENT_FORM_CODE` has only a preview MsgBox, but existing
`patient_registration_scheduling_slice._scheduling_form_code`
already composes a real registration call, responsible doctor
and `OpenPatientScheduling patientId`, plus installed scheduling
form and runtime on **its preview build path**. We must not
reinvent these existing modules or assume that variant exists
inside the current private V5.

Added a targeted native **macro-disabled ReadOnly source inspection**
`Python/tools/inspect_private_v5_patient_entry_wiring_readonly.py`
(commit `690d77cb`) plus synthetic COM tests
`Tests/test_inspect_private_v5_patient_entry_wiring_readonly.py`
(commit `078c3a20`). It opens only the hash-pinned current
Ledger-only candidate, reads five fixed VBA components,
reports only presence and simple source-marker classifications,
and closes unsaved. Source marker presence is **not**
compile/runtime/authorization/transaction acceptance. The tool
returns exit 3 for missing/preview-only/unrecognized wiring and
exit 2 for safety failures. No patient values, VBA text, paths
or SHA are logged. It does NOT install the newer form, call
RegisterPatientInWorkbook, save, apply or access patient cells.

**First next PC task:** ONLY after source CI success, run the
inspector on the known private Ledger-only candidate using
the already vetted private root/hash. If `PREVIEW_ONLY`,
the next developer task is to reuse the existing composed
registration+scheduling installer solely on disposable
fictional workbooks, with strict UserForm/OLE preservation
and service authorization unresolved. If already wired, find
the next write/readback gate rather than duplicate UI.

No real entry approved. 8/72 unchanged, privacy/operational NO.
