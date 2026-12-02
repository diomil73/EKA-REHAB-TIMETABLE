# DIOMIL — Operator checkpoint: grouped native transaction investigation
**Date:** 2026-12-01  
**Repository:** `diomil73/EKA-REHAB-TIMETABLE`  
**Branch:** `work/afternoon-medical-scope-20261115`  
**Checkpoint applies to:** operator evidence supplied in the 2026-12-01 conversation; it does not override later live code/CI evidence.

## 1. GitHub chronology and synchronization boundary

At the live documentation checkpoint reviewed for this update:
- Documentation branch HEAD: `5776c3b75a26602379e8f23840135dafc33a4e64`.
- Latest executable code/test HEAD recorded by the live SESSION START HERE: `6b6f6953c29fbb0fb3d764633f145f128a62cc27`.
- Exact GitHub Actions run recorded for that code/test HEAD: `46692391925`, 4/4 SUCCESS.
- Latest documentation-only HEAD recorded there: `5776c3b75a26602379e8f23840135dafc33a4e64`, exact run `46692575785`, 4/4 SUCCESS.
- The latest live harness at the documentation HEAD does **not** contain the temporary `DIOMILCapturePersistError` wrapper committed in the earlier operator investigation. Do not assume the earlier wrapper is still part of the current harness.

The operator's last confirmed local PC HEAD is `b64777b34a67e12481a7eb1789bb4e0b32df4006`. The operator has not supplied a successful sync after that point. A temporary diagnostic wrapper was committed later at `d48f77e4e7ef29c83bd86fd8cce0d2bd166fa857`, but the live branch has advanced 29 commits beyond that ancestor and its current harness no longer contains that wrapper. **Do not instruct a checkout/pull to the historical d48 commit.** Before the next PC action, follow the current safe fast-forward procedure, inspect the incoming diff, and use only the live branch's current harness and instructions.

## 2. Operator-confirmed native evidence

All files below are synthetic disposable XLSM outputs. No patient-care workbook or real patient data was used.

### 2.1 VBA source readback

At code/test HEAD `0007571feacabaf72b90b82d6a36508cfe94ea0d`, the native VBA source-readback smoke completed GREEN:
- MASTER renderer module source matched before and after install/save/reopen.
- PatientProgramTransaction module source matched before and after install/save/reopen.
- `ALL_MODULES_MATCH=YES`, `POST_SAVE_READBACK_MATCH=YES`, exit code 0.
- This is source-install/readback evidence, not transaction or UserForm acceptance.

### 2.2 Grouped transaction attempts

- At `771434ee783f8aa6ca73f1711ccd68d2c858edf3`, focused Python regression tests: **58 passed**.
- First eight-case native attempt stopped at the single-group legacy mirror assertion. The generated synthetic candidates were preserved. Read-only inspection of the first single-group workbook showed PatientID `SYNTH-P001`, ΦΘ time/day/provider in B2/C2/D2, weekly rows for ΔΕ and ΤΕ, and MASTER D2 containing the rendered schedule. A separate forensic readback confirmed Excel COM returns clock values as numeric fractions (for example 0.375 for 09:00) with a time NumberFormat. The harness's cell-text normalization was corrected in the diagnostic only; production VBA time storage was not changed.
- A subsequent attempt reached the mixed SLOT+CLEAR case and exposed a real VBA parser defect: the CLEAR treatment dictionary was populated but the separate `clearSourceCells` dictionary was not. The VBA parser was corrected to populate both dictionaries. The transaction's source-cell mapping and production schedule rules were not otherwise changed.
- The source-cell mismatch diagnostics were made more explicit, and the stale source-contract test was aligned with the separated dictionary design.
- At operator-synced HEAD `b64777b34a67e12481a7eb1789bb4e0b32df4006`, the two focused suites passed **58 passed in 3.10s**, with `CLEAR_FIX_TESTS=GREEN`.
- An isolated native mixed SLOT+CLEAR case then passed at that same HEAD:
  `MIXED_CLEAR_RESULT={'mode': 'mixed SLOT+CLEAR', 'remaining_target_weekly_rows': '1'}`,
  `MIXED_CLEAR_NATIVE_STATUS=GREEN`, exit code 0.
  This is evidence for that one isolated case, not an eight-case suite or operational acceptance.

### 2.3 Negative CLEAR+SLOT rejection and data integrity

At the same local operator checkpoint, the synthetic CLEAR-then-SLOT-for-the-same-treatment case caused Excel/VBA to display the expected rejection:
`Treatment cannot contain both SLOT and CLEAR records`.

The generic Python COM caller received only a generic `com_error` tuple and the harness could not match the VBA description, so the harness case was **not** GREEN. A separate forensic invocation then established:
- `WORKBOOK_SAVED=True`
- `IN_MEMORY_ORIGINAL_STATE=VERIFIED`
- `DISK_READBACK_ORIGINAL_STATE=VERIFIED`
- `FORENSIC_INSPECTION=COMPLETED`

This proves the synthetic workbook's original target state remained intact in memory and after close/reopen for that rejected response. It does not convert the earlier harness run into GREEN, and does not prove all rejection cases or rollback.

A diagnostic wrapper to capture `Err.Description` inside VBA was briefly committed at `d48f77e4e7ef29c83bd86fd8cce0d2bd166fa857`, with a corresponding source/test change. The latest live branch harness at `5776c3b...` does not contain that wrapper. Treat the wrapper as historical investigation, not as the current next-step instruction.

## 3. What is NOT yet proven

- The complete eight-output native grouped transaction harness has **not** completed successfully.
- The CLEAR+SLOT rejection is behaviorally confirmed and its synthetic workbook integrity was verified, but the original harness did not classify it GREEN because COM suppressed the error description.
- The two remaining overlap-rejection scenarios and the forced rollback scenario were not completed in the supplied operator run.
- Native UserForm interaction and the actual form Save-button integration are not proven. Grouped Save remains disabled/unwired.
- Cross-patient therapist capacity/overlap, Robot provider ownership semantics, shared-slot authorization, all-program-empty policy, failed-Save crash durability and operational acceptance remain open unless a newer live guide explicitly resolves them.
- No real patient-care workbook was opened or modified in these tests. No production transaction, Gate 2, Apply/Restore or real-data demo acceptance is authorized by this evidence.

## 4. Immediate continuation protocol

1. Read the current live `DIOMIL_SESSION_START_HERE.md`, master guide, next-session handover, current handoff, status, delivery report and integrated baseline matrix.
2. Reconfirm live branch HEAD, exact code/test HEAD and exact CI. Do not reuse the older local SHA or older test counts as current.
3. Review the current live diff after the operator's last confirmed local HEAD. Preserve all untracked files and forensic outputs; use tracked-cleanliness, fast-forward ancestry and incoming-path collision checks.
4. The live SESSION START HERE at this checkpoint identifies the Robot provider-contract reconciliation as a current blocker. Resolve that policy/source-contract discrepancy before treating the grouped transaction as ready for operational integration.
5. For PC-only work, follow the latest live PowerShell operator standard. Use only a fresh, non-existing output directory and synthetic-only native harness. Never repeat the two native module installation/readback gates; they already passed.
6. Do not rerun already-green focused suites without a relevant code change. Do not rerun the mixed SLOT+CLEAR native case unless its implementation changes.
7. Keep grouped Save disabled until the current live guide's native, UserForm, provider-policy and acceptance gates are satisfied.

## 5. Evidence files from the operator session

Preserve unchanged:
- Source-readback smoke log and folder: `DIOMIL_VBA_SOURCE_READBACK_SMOKE_20261201_205228_855`.
- First grouped native attempt folder: `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_210807_999`.
- First grouped native attempt log: `DIOMIL_SYNTH_GROUPED_NATIVE_20261201_210807_999.log`.
- Second grouped attempt folder: `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_RETRY_20261201_211834_116`.
- Second grouped attempt log: `DIOMIL_SYNTH_GROUPED_NATIVE_RETRY_20261201_211834_116.log`.
- Mixed CLEAR isolated verification folder/log prefix: `DIOMIL_MIXED_CLEAR_VERIFICATION_20261201_213420_060`.
- Remaining-case attempt folder/log: `Excel/previews/DIOMIL_GROUPED_REMAINING_CASES_20261201_222439_641` and `DIOMIL_GROUPED_REMAINING_CASES_20261201_222439_641.log`.
- CLEAR+SLOT forensic workbook and its output directory created by the forensic inspection block. Keep its exact path as recorded in the local transcript; do not rename, overwrite or delete it.

If an exact forensic file path is not available in the next session, ask the operator to locate it; never infer or recreate a path.

---
**Status summary:** native VBA source readback GREEN; focused tests at local `b64777b` GREEN; isolated mixed SLOT+CLEAR native case GREEN; CLEAR+SLOT rejection plus unchanged-state forensic proof GREEN as a behavioral/data-integrity finding, but harness classification not GREEN; complete eight-case transaction, remaining two overlap cases, rollback, UserForm and operational acceptance NOT COMPLETE.


## 2026-12-01 — Diagnostic wrapper focused tests

Operator supplied the following local test result after the prior checkpoint:
- `59 passed in 3.46s`
- `DIAGNOSTIC_WRAPPER_TESTS=GREEN`

This is recorded as operator-reported focused Python test evidence. The supplied output did not include the local branch name, local HEAD SHA, exact pytest command, or test-file list, so none is inferred here. It validates the diagnostic wrapper test group only; it does not establish that the wrapper is present in the current live branch, that the eight-case native Excel transaction harness passed, or that UserForm/operational acceptance is complete. Before relying on the wrapper for the next native run, reconcile the local checkout with the live branch and verify the exact wrapper source at the resulting code/test HEAD. Preserve the existing native evidence and keep Grouped Save disabled.


## 2026-12-01 — Diagnostic wrapper exact live source and CI reconciliation

After the operator's 59-test report, the live branch was rechecked:
- Live branch tip after the continuation-document updates: `7feb76f0468f70b0f632e2b8d0478995ebd0ffc8`.
- Latest executable code/test commit: `d48f77e4e7ef29c83bd86fd8cce0d2bd166fa857`.
- The nine commits after that executable commit are documentation-only; compare reports 9 ahead, 0 behind, with no executable paths changed.
- The current live `diagnose_patient_program_transaction_synthetic_native.py` **does contain** the in-process VBA error-capture wrapper, and its matching test file contains `test_rejection_harness_captures_vba_err_description_inside_excel`. This supersedes the earlier historical observation that the wrapper was absent at documentation HEAD `5776c3b...`.
- Exact GitHub Actions run `46738462123` for executable HEAD `d48f77e...`: **4/4 jobs SUCCESS** (Windows and Ubuntu full regression plus Windows and Ubuntu synthetic safety).
- Operator-local result: **59 passed in 3.46s**, `DIAGNOSTIC_WRAPPER_TESTS=GREEN`. The user did not include the local HEAD or exact command, so the local run is not independently bound to a SHA; the matching wrapper source/test and exact-HEAD CI are independently verified on GitHub.

**Next PC gate:** use the complete safe fast-forward block in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md` to synchronize to the live branch tip `7feb76f...` (the nine commits after `d48f77e...` are documentation-only). Preserve all untracked evidence. Once sync is GREEN and Excel is closed, run the eight-output native synthetic transaction harness exactly once in a fresh, non-existing output directory. Command shape: `python Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <new-non-existing-unique-directory-under-Excel/previews>`. Preserve all eight XLSM candidates, evidence manifest and full console log. Any SAFETY STOP means freeze the artifacts and report the full output; do not retry or clean up. This native run remains synthetic-only and does not resolve Robot provider semantics, UserForm integration, cross-patient capacity policy, crash durability or operational acceptance. Grouped Save stays disabled.


## Native eight-output attempt and rollback forensic inventory

Operator executed the eight-output native synthetic harness at local/live HEAD `c564b85c200fc367442e0f936d39ee2b7872899e`, output directory:
`Excel/previews/DIOMIL_GROUPED_NATIVE_FINAL_20261201_224152_542`.

The harness stopped in the forced rollback case:
`SyntheticPatientProgramNativeError: Rollback did not restore PATIENT_PLANNER values`.
The PowerShell transcript reports `NATIVE_TRANSACTION_EXIT_CODE=2`. This is a genuine failed rollback acceptance gate. Do not mark the eight-case suite GREEN and do not enable Grouped Save.

All eight synthetic XLSM outputs were inventoried and preserved:
- `DIOMIL_SYNTH_GROUPED_SINGLE_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_MULTI_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_EFA_REPEAT_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_MIXED_CLEAR_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_REJECT_CLEAR_SLOT_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_REJECT_UNCHANGED_OVERLAP_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_REJECT_LEGACY_ONLY_OVERLAP_20261201_224154_933227.xlsm`
- `DIOMIL_SYNTH_GROUPED_ROLLBACK_20261201_224154_933227.xlsm`

Rollback workbook SHA256:
`4078D010EF200AEEFE723BEBC400600FD5D6DFE6FB57569790DE906282212E56`.
Transcript:
`DIOMIL_GROUPED_NATIVE_FINAL_20261201_224152_542.log`.
Inventory output confirms all eight files exist. The original transcript ends with native exit code 2 and no evidence manifest; preserve both the output directory and log unchanged.

After the failure, Excel COM process PID 20988 remained as hidden automation server with zero open workbooks and no Python process. It was explicitly quit through COM, then operator confirmed it remained. Parent was svchost.exe. A normal, user-confirmed `Stop-Process` (without force) released it; `EXCEL_REMAINING=0`, `EXCEL_RELEASE=GREEN`. No workbook was open during this cleanup.

Current live harness source at this checkpoint uses `_cell_text(planner, 2, 2)` and `_cell_text(planner, 2, 3)` to classify the initial in-memory planner state after the injected renderer failure. The harness currently discards the unsaved in-memory workbook in its `finally` block with `Close(SaveChanges=False)`; therefore the preserved on-disk rollback XLSM is the pre-run baseline, not a capture of the failed in-memory state. Do not claim that opening this file on disk will reveal the transient rollback mismatch.

**Next safe engineering step:** create a dedicated rollback-only forensic diagnostic (not a rerun of the eight-case suite). It must open a fresh disposable synthetic fixture, execute only the forced post-MASTER-write failure, capture the in-memory raw COM properties for planner B2/C2/D2 (Value, Value2, Text, Formula, NumberFormat), the relevant weekly/master cells, `Application.EnableEvents`, `Workbook.Saved`, and the exact VBA error number/description before closing. Persist the forensic report to a new unique output directory and preserve the generated workbook. First add focused tests for the forensic capture and prove the script selects only rollback; then run only this isolated diagnostic. Do not edit production transaction logic until the mismatching cell/property and VBA rollback error are identified. Keep Grouped Save disabled.


## Rollback-only forensic diagnostic added

A dedicated synthetic-only diagnostic was added:
- `Python/tools/diagnose_patient_program_rollback_forensic_native.py`
- `Tests/test_diagnose_patient_program_rollback_forensic_native.py` (4 focused source-contract tests)

The diagnostic creates a fresh synthetic XLSX/XLSM, installs only the rollback renderer shim and the existing grouped transaction module, installs the already-tested in-process VBA error-capture wrapper, and invokes exactly one forced post-MASTER-write rollback response. It captures raw COM `Value`, `Value2`, `Text`, `Formula`, and `NumberFormat` for PATIENT_PLANNER B2/C2/D2, selected PROGRAM_WEEKLY_SLOTS cells, and MASTER_SCHEDULE D2/L2; also captures VBA Err.Number/Err.Description, Application.EnableEvents, and Workbook.Saved. It saves the observed post-failure in-memory state into a newly created synthetic forensic XLSM plus JSON report. It refuses an existing output directory and has no source-workbook argument. It does not call the eight-case suite or alter production VBA.

Code/test commits:
- Diagnostic script and initial tests: `a9525fa68b056b6f04a63aaefab1a6119c0a2678`, `511b4a5d11f0a40fcd29eb4dd9fe26f853a7e3f0`.
- Follow-up correction to parse the VBA wrapper's literal tab separator: `f060e915bedceefc6efaffc31300cdf95cc9ac4b`.
- The current exact executable commit is `f060e915bedceefc6efaffc31300cdf95cc9ac4b`. At the time this note was written, GitHub workflow-run lookup and combined status returned no runs/statuses for this commit; therefore CI is **PENDING/NOT OBSERVED**, not GREEN. The operator has not yet run the four focused tests locally.

**Next safe PC step:** synchronize safely to the current branch tip, verify the new script and test are present, run only `python -m pytest -q Tests/test_diagnose_patient_program_rollback_forensic_native.py`, and if GREEN run the rollback-only diagnostic once in a new unique output directory. Do not rerun the eight-case suite. Preserve its XLSM and JSON. Review the report before any production VBA changes.


## First rollback-only forensic execution stopped at COM boundary

Operator ran the four focused tests: `4 passed in 2.44s`, `ROLLBACK_FORENSIC_TESTS=GREEN`.

The one-case rollback forensic diagnostic then stopped with:
`com_error: (-2147352567, 'Παρουσιάστηκε εξαίρεση.', (0, None, None, None, 0, -2146788248), None)`
and `ROLLBACK_FORENSIC_EXIT_CODE=2`.

This is not rollback evidence and does not identify whether the COM failure occurred during fixture creation, VBA installation, macro invocation, cell readback, or forensic save. Current diagnostic does not record a stage marker or persist partial report on exception. Do not retry it yet. First inventory its unique output directory `Excel/previews/DIOMIL_ROLLBACK_FORENSIC_20261201_230101_822`, its log `DIOMIL_ROLLBACK_FORENSIC_20261201_230101_822.log`, and Excel process state. Then improve the diagnostic to write a stage marker before each COM boundary and persist partial JSON in its exception path while preserving all generated outputs. No production VBA change. No eight-case rerun. Grouped Save remains disabled.


## Stage-level COM failure instrumentation

The first rollback-only forensic execution produced an XLSM artifact (`DIOMIL_SYNTH_ROLLBACK_FORENSIC.xlsm`, 50,547 bytes) but failed with a generic COM exception before producing JSON. No Excel process remained after the run. The operator preserved:
- Output directory: `Excel/previews/DIOMIL_ROLLBACK_FORENSIC_20261201_230101_822`
- Transcript: `DIOMIL_ROLLBACK_FORENSIC_20261201_230101_822.log`

The diagnostic has now been updated to mark every COM stage and persist a partial JSON report on exception, including exception type/args/traceback and whether the synthetic XLSM exists. It still runs only one rollback-only synthetic case. No production VBA change and no eight-case suite rerun.

- Instrumentation code commit: `0b9122d036ae4fdd14d2d12b4c511e648b32628f`.
- Fifth focused source-contract test commit: `a229366ba3a0823638e6ff3a902ec2c457449246`.
- The new fifth test verifies stage markers and partial report persistence. It has not yet been run by the operator. CI status for the latest code/test SHA has not yet been confirmed.

**Next PC step:** safely fast-forward to the latest branch tip, verify Excel is closed, run only `python -m pytest -q Tests/test_diagnose_patient_program_rollback_forensic_native.py`. If all five pass, run the instrumented rollback-only diagnostic once in a fresh unique output directory. Preserve the partial JSON, XLSM and log if it stops. Do not retry the earlier directory or any prior diagnostic output. Read the reported last stage before deciding any further action. Grouped Save remains disabled.


## VBA Error Trapping setting verified; rollback code path reviewed

Operator opened the disposable synthetic workbook `DIOMIL_SYNTH_ROLLBACK_FORENSIC.xlsm` and verified VBA Editor `Tools > Options > General > Error Trapping` is set to **Break on Unhandled Errors** (third option). No setting was changed. This removes the obvious `Break on All Errors` configuration as an explanation; it does not prove that the error is correctly handled.

The full current transaction VBA source was re-read from branch:
`Python/rehab_excel/patient_program_transaction_vba.py`, Git blob SHA `49cee7a5b1d2e0759cf29842e19af52e6b953e27`.
Relevant verified behavior:
- `TxRestoreSnapshot` restores each snapshotted cell's `Formula`, `NumberFormat`, `WrapText`, `HorizontalAlignment`, and `VerticalAlignment`.
- `TxVerifySnapshot` compares those five properties and raises `vbObjectError + 3020` on mismatch.
- `TransactionError` captures the original `Err.Description`, attempts restoration and readback for PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER_SCHEDULE, restores `Application.EnableEvents`, then raises a distinct final error: `vbObjectError + 2993` if rollback/readback/cleanup succeeded, or `vbObjectError + 3023` if rollback could not be verified.
- The synthetic renderer intentionally writes `PARTIAL-WRITE` and `INJECTED-FAILURE-SEEN` to MASTER_SCHEDULE before raising its injected error.
- Python traceback fails at the outer `app.Run(...DIOMILCapturePersistError...)`; JSON's last stage is the invocation stage. The VBA Error Trapping preference is not the obvious misconfiguration.

**Still unknown:** whether the transaction's internal `TransactionError` handler executes to completion, whether the snapshot restore/readback succeeds, and whether the outer VBA capture function is interrupted by the nested `Application.Run` error path. No cell-level post-failure readback exists yet.

**Next safe diagnostic design:** avoid relying solely on a VBA function return after the nested error. Add a diagnostic-only VBA capture channel that records, in a dedicated diagnostic worksheet or named cells, (a) entry into TransactionError, (b) original Err.Number/Description before cleanup, (c) each restore and verify result, (d) final rollbackFailure/cleanupFailure, and (e) final handler completion marker. Have the outer wrapper return normally without re-raising in diagnostic mode, then Python reads the capture channel and workbook cells. Keep this instrumentation confined to synthetic diagnostic modules/fixtures; do not modify the production transaction VBA. First add focused tests and review the generated VBA source. Only then run one new rollback-only synthetic case. The existing failed artifacts remain frozen. Grouped Save remains disabled.


## Disposable rollback trace channel implemented

A diagnostic-only instrumentation path has been added to `Python/tools/diagnose_patient_program_rollback_forensic_native.py`. It operates only on the newly generated synthetic XLSM:
- Confirms the installed `PatientProgramTransaction` source exactly matches the reviewed source constant before instrumentation.
- Adds a dedicated `ROLLBACK_TRACE` worksheet.
- Instruments the synthetic workbook's in-memory VBA module copy to record entry into `TransactionError`, the original Err.Description, each of the three restore attempts, each of the three snapshot verification attempts, rollbackFailure, cleanupFailure, and handler completion.
- Replaces only the final diagnostic-copy error re-raise with a trace write and normal exit, allowing Python to read the diagnostic worksheet after the internal rollback handler completes.
- Does not edit `Python/rehab_excel/patient_program_transaction_vba.py` or any production workbook.

Focused source-contract test added: `test_rollback_forensic_instruments_only_disposable_transaction_copy`. Original Err.Description is captured before any trace worksheet writes to avoid disturbing the VBA Err context.

Commits:
- Disposable trace instrumentation: `79170f69aab9c03f1e143e3000d4650c8ff3b863`
- Focused trace test: `0b5da9d747038e626a0472d2a40eb62666820bf5`
- Capture original VBA error before trace writes: `3c2e87905abf95ec754cf42275e19e85bd3c3a2e`

These changes have **not yet been run locally**. No claim of test pass or native rollback success. Next: safe fast-forward to the latest branch tip, run only `Tests/test_diagnose_patient_program_rollback_forensic_native.py`, inspect any source/test failure before native Excel. If focused tests pass, run one rollback-only diagnostic in a fresh unique directory and inspect the trace worksheet/report. Keep all earlier artifacts frozen; do not rerun the eight-case suite. Grouped Save remains disabled.


## 2026-12-01 rollback trace native attempt: stopped before transaction invocation

The first rollback trace native attempt used local HEAD `93bd7fe9bb6f64e582855ef5ef63976e5ad2d283`. The six focused source-contract tests passed (`6 passed in 2.05s`). Excel was confirmed not running after the attempt.

The native diagnostic then failed closed at `_install_rollback_trace_channel` with:
`Installed transaction source differs from reviewed source`.
This occurs immediately after the synthetic fixture installs and saves the VBA module, before `ROLLBACK_ONLY_INVOKED`; therefore **the rollback transaction was not invoked**, and this attempt provides no evidence about rollback behavior. The generated JSON/XLSM were preserved at:
`Excel/previews/DIOMIL_ROLLBACK_TRACE_NATIVE_20261201_232452_264/`.

Source review confirmed the guard compared `CodeModule.Lines(...)` and the Python source constant as raw strings. VBA CodeModule readback can normalize line endings / terminal line breaks, so raw string equality is too strict even when logical source lines match. The guard has been changed to compare `splitlines()` arrays exactly, retaining all source-line content checks while ignoring only line-ending representation. On mismatch it now reports actual/expected line counts and first differing line.

New commits:
- Normalize VBA source line endings in the synthetic rollback guard: `2c70f754d667ebabc32269e48ee561b22524aa29`
- Update focused test for normalized exact line comparison: `b7eaffd3b11cd4f243a0a94cd006b7463709b1f2`

**Next step:** synchronize this latest branch state on the PC, rerun only `Tests/test_diagnose_patient_program_rollback_forensic_native.py`, and if green run one fresh rollback-only native diagnostic. Do not reuse or overwrite the preserved output directory. No production VBA or production workbook was modified. Grouped Save remains disabled.


## Second rollback trace native attempt: terminal blank-line representation

After the first line-ending normalization fix, the second native attempt stopped at the same pre-invocation source guard. The JSON reported:
`actual_lines=987; expected_lines=986; first_difference_line=987`.
The first difference is one extra terminal line in the Excel CodeModule readback, not a differing source line. The rollback transaction was **not invoked**. Artifacts preserved in:
`Excel/previews/DIOMIL_ROLLBACK_TRACE_RETRY_20261201_232826_764/`.
Excel process count was zero after the attempt.

The guard now removes trailing whitespace-only/blank lines from both source line arrays before exact comparison. It still compares every non-terminal line byte-for-byte at the Python string level and retains first-difference diagnostics. Focused test now asserts this terminal-blank normalization. Production VBA and production workbooks remain untouched.

Commits:
- Guard adjustment: `fe066bc8438174465b6d07387d4c8687bd548d23`
- Focused test: `eda6d4af243be4a7350b28b5f7a70bf38a4b6813`

Next: safe fast-forward to the latest branch tip, rerun the six focused tests, then run one new native rollback forensic attempt in a fresh directory. Do not reuse previous forensic artifacts. No rollback outcome has yet been tested or established.


## Third rollback trace native attempt: VBA CodeModule separator mismatch

At local HEAD `1b4b17d6c465e5c129f1639533c090a6c1c45136`, the six focused tests passed (`6 passed in 1.74s`). The native attempt reached the trace-instrumentation phase but stopped with:
`Rollback trace anchor mismatch: TransactionError:`.
This happened before setting `execution=ROLLBACK_ONLY_INVOKED`; the rollback transaction was **not invoked**. Synthetic artifacts were preserved in:
`Excel/previews/DIOMIL_ROLLBACK_TRACE_STAGE3_20261201_233131_708/`.
No Excel process remained.

Root cause in the diagnostic instrumentation: it normalized line endings for the line-array comparison, but then used raw substring anchors against the unnormalized COM CodeModule text. Excel can return CR-only separators, so those anchors fail even when logical source lines match.

Fix committed:
- Normalize CodeModule source text from CRLF/CR to LF immediately after readback and before both comparison and trace-anchor replacements.
- Add a focused source-contract assertion for this normalization.

Commits:
- `1e5c07785b3ce3e27e0b0c6d359f7a238ba7dd1f`
- `9a52e9206197ce188ad73768709ad3ba58e01ae8`

Next: safe fast-forward to the latest branch tip, run only the six focused rollback-forensic tests, then one fresh native attempt in a new unique output directory. Do not retry old artifacts. The grouped Save button remains unwired; no production VBA/workbook was changed.


## Fourth rollback native attempt: COM exception and lost in-memory forensic opportunity

At local HEAD `5f556a1cdb81aa660ab5e227aa35fa8c2ebdccb5`, the injected renderer failure dialog appeared after the partial MASTER write. The Python diagnostic then returned COM exception from `app.Run` at `_invoke_with_captured_vba_error`. JSON stage history confirms the invocation stage was reached; however, the report had no rollback trace or target-cell readback because the exception handler wrote the report and the `finally` block closed the workbook with `SaveChanges=False`. The process was subsequently confirmed absent (`EXCEL_PROCESS_COUNT=0`).

This is not proof of rollback success or failure. It is proof that the diagnostic discarded the most useful in-memory evidence on its COM exception path. The diagnostic has now been corrected to attempt, before closing the disposable workbook:
- read all `ROLLBACK_TRACE` markers and rollback/cleanup error text;
- capture raw COM cell properties from the three affected sheets;
- save the synthetic workbook containing the captured failure state;
- record separate errors if trace/cell capture or forensic save itself fails.

A focused test now asserts this exception-path evidence preservation.

Commits:
- Exception-path in-memory capture: `09c3f634d1aea3d511fd0f1a569dcf6920e90a80`
- Focused test: `0c99388c7370ab7e2b4309a2ef5bb35ebddfbccd`

Next: synchronize the latest branch tip, run the six focused tests, then a fresh single synthetic rollback diagnostic. Inspect its JSON fields `rollback_trace_at_exception`, `cells_at_exception`, and `exception_workbook_save` even if the native command returns exit code 2. Do not reuse the previous Stage 4 artifacts. Production workbook and production VBA remain untouched.


## Stage 5 forensic result: renderer exception bypassed transaction rollback

At local HEAD `f23862b6930b0c211d9a29b78ce3756a39d6c4bd`, six forensic tests passed and the synthetic injected renderer failure was reached. The enhanced JSON capture then completed successfully:
- Every `ROLLBACK_TRACE` cell was read successfully but was empty (`None`), including `handler_entered`, all three restore/verify markers, and `handler_completed`.
- `PATIENT_PLANNER` still held the new synthetic therapist and new time/day values.
- `PROGRAM_WEEKLY_SLOTS` contained the new target row(s) alongside the untouched other patient's row.
- `MASTER_SCHEDULE!D2` and `L2` still contained `PARTIAL-WRITE` and `INJECTED-FAILURE-SEEN`.
- Forensic workbook save completed.

This is strong direct evidence that the transaction's `TransactionError` handler was not entered after the renderer's injected error. The rollback was not performed. It is not merely a missing diagnostic trace: the captured cell values show the partial writes remained.

Likely failure boundary: the transaction called the renderer using `Application.Run`; the renderer's raised VBA error escaped through Excel's macro/COM invocation boundary rather than being handled by the transaction's active error label. A guarded local invocation is now added:
1. Temporarily use `On Error Resume Next` around the renderer `Application.Run`.
2. Capture `Err.Number`, `Err.Source`, and `Err.Description` immediately.
3. Restore `On Error GoTo TransactionError`.
4. Re-raise the captured error locally, forcing the transaction's own rollback branch to handle it.

A focused structural regression test asserts this control flow. This is a production transaction-module source change, but it is not wired to the form Save button and has not yet been validated in native Excel. Do not treat the fix as operational until the focused tests and a fresh synthetic native rollback prove all three restores and all three readbacks.

Commits:
- Transaction VBA source: `7e67ba3c1cade87d79397d431d1a3cf0351f8077`
- Focused regression test: `56e313c31891af4a128f69e165a0a70184286bb8`

Next: safe fast-forward to the latest branch tip, run the focused transaction VBA tests plus the rollback forensic tests, then run one new synthetic native rollback diagnostic in a new directory. Inspect trace markers and original cell readback. The production Save button remains unwired.


## Test-only quoting correction after renderer error-routing change

The first combined local test run after the renderer error-routing change reported 36 passed and one failed. The failure was in the newly added Python source-contract assertion: its Python quoting parsed the expected VBA source string incorrectly. This was a test assertion defect, not evidence that the VBA source itself failed. The assertion has been rewritten as a triple-quoted literal matching the exact VBA line.

Commit: `7cad6c01449cc9b03c6d8bef7313a1d642cc6237`

Next: fast-forward to this commit and rerun both focused test files. Do not print a GREEN status unless pytest returns exit code 0. Only after both files pass should the fresh native synthetic rollback test run.


## Second correction to renderer source-contract test

The prior triple-quoted expected string still encoded the VBA quote sequence incorrectly. Replaced that single fragile full-line string comparison with three stable source assertions: presence of `Application.Run`, `ThisWorkbook.Name`, and `RefreshMasterPatientProgram", patientId`. This keeps the test focused on the required call structure without Python/VBA quote-escaping ambiguity.

Commit: `c7298bc3f96697c08afaf2ca6a7ac98c22880236`

The prior local run remains failed (36 passed, 1 failed); the manually printed GREEN line after the thrown PowerShell error is invalid. Next: fast-forward to this commit and rerun both focused test files. Do not start a native Excel test until pytest exits 0.


## Syntax failure in second renderer test assertion

The attempted simplification on commit `c7298bc3f96697c08afaf2ca6a7ac98c22880236` introduced an unterminated Python string at test line 78. The user's local sync also stopped at HEAD verification, so pytest then ran against the old local checkout and failed during collection. The printed `TRANSACTION_ROLLBACK_TESTS=GREEN` after the PowerShell exception is invalid and must be ignored.

Corrected the assertion to a valid single-quoted Python literal:
`assert 'RefreshMasterPatientProgram", patientId' in renderer_call`.

Fix commit: `54f9a57be40b9475a81918a0e344054d1ba3ccab`.

Next action: synchronize to this exact commit with a guarded single PowerShell block that stops immediately on any failed fetch/merge/HEAD check; then run the two focused pytest files. No native Excel run until collection and all tests pass.


## Stage 6 conclusion and renderer call-path correction

At local HEAD `9e18912aeb1324c94f85a32d9deb90862dd1180c`, the rollback-only native test again raised a COM exception. The forensic JSON showed:
- all rollback trace cells remained empty (`None`);
- `PATIENT_PLANNER`, `PROGRAM_WEEKLY_SLOTS`, and `MASTER_SCHEDULE` retained the partial synthetic writes;
- the exception workbook was saved successfully.

Therefore the prior `Application.Run` + `On Error Resume Next` workaround did not route the renderer failure into `TransactionError`. Do not repeat that implementation or the Stage 6 diagnostic.

Code inspection confirmed `RefreshMasterPatientProgram` is a `Public Sub` in the standard renderer module `Python/rehab_excel/patient_program_master_render_vba.py`, with no `Option Private Module`. It can be called directly from another standard module in the same VBA project. The transaction now calls:
`RefreshMasterPatientProgram patientId`
while its existing `On Error GoTo TransactionError` handler is active. The fragile `Application.Run` call and temporary error-variable workaround have been removed.

A focused test now asserts direct renderer invocation and absence of `Application.Run` in the transaction module.

Commits:
- Transaction VBA source: `c2a46da04d54baab3f4d3451528efb745f2f915e`
- Focused test: `94145945f6e77d68c2e21f7f0a749ad7ae926b02`

This is still an unverified production-module source change. Next: fast-forward the PC to the current branch tip, run the focused transaction and rollback-forensic tests, then run one new rollback-only synthetic native test in a fresh directory. Required evidence: handler entered, all three restore and verify markers, handler completed, and original snapshot values read back. Do not reconnect grouped Save or run against production workbooks until native rollback is GREEN.


## 2026-12-02 — Stage 7 native rollback-only result

Operator synchronized to the direct-renderer implementation and reported:
- Focused tests: `37 passed in 3.54s`.
- One rollback-only native synthetic diagnostic completed at:
  `Excel/previews/DIOMIL_ROLLBACK_TRACE_STAGE7_20261202_212703_559`.
- Diagnostic workbook:
  `DIOMIL_SYNTH_ROLLBACK_FORENSIC.xlsm`.
- JSON:
  `DIOMIL_SYNTH_ROLLBACK_FORENSIC.json`.
- `ROLLBACK_TRACE_NATIVE_EXIT_CODE=0`;
  `SYNTHETIC_ROLLBACK_FORENSIC=COMPLETED`;
  captured injected error description:
  `Injected synthetic failure after partial MASTER write`.

The operator's JSON readback reports:
- `handler_entered=HANDLER_ENTERED`;
- `planner_restore=PLANNER_RESTORE_ATTEMPTED`;
  `weekly_restore=WEEKLY_RESTORE_ATTEMPTED`;
  `master_restore=MASTER_RESTORE_ATTEMPTED`;
- all three corresponding `*_verify=*_VERIFY_ATTEMPTED`;
- `handler_completed=HANDLER_COMPLETED`;
- `rollback_failure=None`, `cleanup_failure=None`;
- `forensic_workbook_save=COMPLETED`, `forensic_capture=COMPLETED`.

Captured cell values include:
- `PATIENT_PLANNER!D2 = Old Synthetic Therapist`;
- `PROGRAM_WEEKLY_SLOTS!E2 = Old Synthetic Therapist`;
- `MASTER_SCHEDULE!D2 = OLD MASTER P001`.

The forensic renderer deliberately writes `MASTER_SCHEDULE!L2 = INJECTED-FAILURE-SEEN` to establish that the partial renderer write occurred. Do not interpret that marker alone as the original MASTER value. The report proves the handler reached each restore/verify call and completed without recording rollback/cleanup failure, while the above three cells read back to their baseline values. It is a rollback-only synthetic native success; it does not prove the full eight-case harness, UserForm integration, production workbook behavior, or operational acceptance.

The earlier `Application.Run` renderer invocation was replaced by a direct public VBA call `RefreshMasterPatientProgram patientId` under the active `On Error GoTo TransactionError` scope. The operator's 37-test result applies to the focused transaction and rollback-forensic test files at the then-synchronized code state. Do not rerun these unchanged focused tests merely for repetition.

**Next safe engineering gate:** review the current exact live branch HEAD, CI, and current grouped native harness before selecting the next action. The prior eight-case harness previously failed its forced rollback case; its old result must not be overwritten by this isolated Stage 7 success. First run the normal non-rollback success/rejection cases in a dedicated synthetic-only harness if the code supports selecting those cases independently. If the harness only runs all eight cases together, do not rerun it yet: add a narrowly scoped case selector with source-contract tests, preserving the existing full-suite behavior. Keep the actual UserForm Save integration disabled until the full required native cases and policy gates pass.


## 2026-12-02 — Isolated seven-case non-rollback selector added (local execution pending)

Following the Stage 7 rollback-only native GREEN, the existing grouped native harness was inspected. Its default entry point always ran eight cases in sequence and its evidence manifest required exactly eight outputs, so it was not safe to rerun merely to exercise the seven normal success/rejection cases.

Added an explicit opt-in CLI selector `--non-rollback-only`:
- New `diagnose_synthetic_grouped_nonrollback_transaction` executes only the seven existing success/rejection cases: single group, multi-group, EFA repeated weekday/distinct times, mixed SLOT+CLEAR, CLEAR-then-SLOT rejection, incoming-vs-unchanged overlap rejection, and incoming-vs-legacy-only overlap rejection.
- It does not call `_run_rollback_case`.
- It writes a separate seven-artifact manifest `DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json`, with scope `SEVEN_SYNTHETIC_NONROLLBACK_CASES_ONLY`, SHA-256, byte size, ZIP integrity and VBA-project presence.
- Existing default behavior remains the original eight-case suite and eight-output manifest; no default case removed or weakened.
- Added three focused source/manifest tests.

Commits:
- Harness selector: `2b5a762b097c537df41e7630feeb59d461005940`
- Focused tests: `b1853b834a0383f8426f508597e619c247f17001`

**Status:** implementation is committed to the active branch. The operator has not yet synchronized this code or run its focused tests; no local Windows/Excel result or CI GREEN is claimed for these commits.

**Next PC gate:** verify Excel is closed, safe fast-forward to the active branch tip (expected to include `b1853b834a0383f8426f508597e619c247f17001`), run only `Tests/test_diagnose_patient_program_transaction_synthetic_native.py` plus the relevant transaction VBA test if the source changed (it did not in this selector change), then run the native harness with `--non-rollback-only` into a brand-new output directory. Preserve all seven XLSM files and the seven-case evidence manifest. If any case fails, stop and preserve all artifacts; do not invoke the full eight-case suite. The rollback-only Stage 7 evidence remains separate and must not be relabeled as full-suite acceptance. Grouped Save remains disabled.


### Follow-up: focused selector tests exposed two small contract mismatches

The operator ran the focused test file after synchronizing the selector. Result: 30 passed, 2 failed. Both failures were test/implementation contract mismatches, not native Excel transaction failures:
1. Generalized manifest validation changed the legacy eight-case error wording from "eight" to "8", breaking an existing regression assertion. Restored the word "eight" for the unchanged default eight-case path; the seven-case path still reports "7".
2. The seven-case runner called the legacy-only overlap rejection helper across multiple formatted lines, while the source-contract test asserted the exact one-line call. Normalized that invocation to the asserted one-line form without changing behavior.

Fix commit: `317370f09b48f7af7c6c78fa1cc58612e8801d10`.

**Next:** synchronize this commit and rerun only `Tests/test_diagnose_patient_program_transaction_synthetic_native.py`. Do not run native Excel until it passes. If green, run the seven-case native selector once in a fresh output directory. No native test was run as part of this correction. No rollback case was invoked and Grouped Save remains disabled.


## 2026-12-02 — Stage 8 seven-case non-rollback native result

Operator-confirmed native execution on Windows Excel:
- Synchronized HEAD: `afdae646a37671a463240ac94f809e9c084429b3`.
- Output directory: `Excel/previews/DIOMIL_GROUPED_NONROLLBACK_STAGE8_20261202_214847_033`.
- `SEVEN NON-ROLLBACK SYNTHETIC GROUPED CASES GREEN`.
- `Rollback case was NOT invoked: YES`.
- `STAGE8_EXIT_CODE=0`; `STAGE8_NONROLLBACK_NATIVE=GREEN`.
- Seven-case evidence manifest:
  `DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json`.

All seven preserved synthetic workbooks:
1. `DIOMIL_SYNTH_GROUPED_SINGLE_20261202_214849_047817.xlsm`
2. `DIOMIL_SYNTH_GROUPED_MULTI_20261202_214849_047817.xlsm`
3. `DIOMIL_SYNTH_GROUPED_EFA_REPEAT_20261202_214849_047817.xlsm`
4. `DIOMIL_SYNTH_GROUPED_MIXED_CLEAR_20261202_214849_047817.xlsm`
5. `DIOMIL_SYNTH_GROUPED_REJECT_CLEAR_SLOT_20261202_214849_047817.xlsm`
6. `DIOMIL_SYNTH_GROUPED_REJECT_UNCHANGED_OVERLAP_20261202_214849_047817.xlsm`
7. `DIOMIL_SYNTH_GROUPED_REJECT_LEGACY_ONLY_OVERLAP_20261202_214849_047817.xlsm`

This closes the seven non-rollback synthetic native cases at this code state, alongside the separately evidenced Stage 7 rollback-only synthetic case. Together they provide coverage of the eight intended synthetic scenarios, but the original default eight-case harness has not been rerun as one combined execution. Do not claim production/operational acceptance or actual UserForm Save integration.

**Next engineering gate:** inspect the exact current UserForm save path and transaction call boundary against the existing source and tests; determine whether the grouped transaction is already wired and whether any blocker remains. Add/adjust focused source-contract tests as needed, then perform a disposable native UserForm integration diagnostic only if it can avoid production workbooks. Do not enable the production Save button or test against live patient data until the integration and safety gates are independently proven. Preserve the Stage 7 and Stage 8 artifacts. Avoid repeating the 32 selector tests or Stage 7/8 native runs unchanged.


## 2026-12-02 — Post-Stage-8 exact UserForm wiring re-audit

After the operator-reported Stage 8 GREEN, the current branch source was re-read. The original wiring audit remains accurate:
- `UpdateDraftStatus`: `cmdSaveProgram.Enabled = (DraftIsComplete() And Not HasMultipleCurrentGroups())`.
- `cmdSaveProgram_Click`: calls `SavePatientProgramAtomic`, not `PersistGroupedPatientProgram`.
- `cmdValidateGroups_Click`: uses `ExpandPatientProgramGroups` and explicitly states that no Excel save occurred.
- `PersistGroupedPatientProgram` exists in the separate native transaction module, with no UserForm caller.
- The focused form tests still assert that the transaction is not wired and multi-group Save remains fail-closed.

Therefore Stage 7 + Stage 8 close the separate synthetic transaction scenarios only. They do not prove UserForm interaction, bridge-to-VBA call routing, or the end-user save/reopen round trip.

Before wiring, the following operational contracts remain unresolved and must not be inferred:
1. Whether a persisted Robot provider name reserves physiotherapist capacity for cross-patient recurring conflicts, given the automatic solver treats Robot as providerless while weekly storage requires a provider.
2. Exact recurring shared-slot authorization: provider/resource identity and role, weekday, exact time, exact current PatientID membership, treatment/resource class, duration/overlap semantics, decision and provenance. Existing trial-admission and afternoon-only approval precedents are not automatically applicable.
3. Policy for CLEAR-only / all-program-empty: active patient with no treatments versus programme deactivation versus patient deletion/archive.
4. Cross-patient conflict validation over the effective all-patient schedule (weekly-over-legacy overlay) is not connected to the native transaction.
5. Current in-memory rollback does not cover failure of `ThisWorkbook.Save` or process crash; do not claim crash durability.

Next safe sequence: document/settle the business rules; implement role-aware all-patient validation with positive/negative synthetic tests; design explicit Save-failure recovery; build a disposable native UserForm interaction diagnostic that exercises validation and save/reopen without production data; only then wire the production form Save path and run the complete disposable round trip. Keep multi-group Save disabled until all gates pass.


## 2026-12-02 — Robot provider resource rule decided by operator

The operator explicitly chose **A**: a named provider on a persisted Ρομποτικό entry reserves physiotherapist capacity for cross-patient recurring conflict checks. This resolves the prior Robot ownership ambiguity. Future validator scope must include both ΦΘ and Ρομποτικό as resource-owning treatments, while optional Εργο/Λογο/Ψυχ names remain display-only. Use the authoritative duration for each treatment; the decision does not itself define duration.

This is not approval for shared appointments. Exact-member shared-slot authorization remains a separate unresolved policy. All-program-empty semantics, Save/process-crash recovery and disposable native UserForm-to-disk acceptance also remain open. Grouped Save remains disabled. Do not repeat Stage 7 rollback or Stage 8 seven-case native tests unchanged.


## 2026-12-02 — Robot provider rule: focused regression coverage added

In accordance with the operator's explicit A decision, `recurring_conflicts.py` treats `ΦΘ` and `Ρομποτικό` as physiotherapist-resource-owning treatments. Two tests were added in `Tests/test_recurring_conflicts.py`: Robot with a named provider creates an overlapping cross-patient resource conflict; optional OT/ST/psychology labels do not. Test commit: `c40c88d5b66c3a114ce8214e240a2dc3ada81b4d`. Not yet operator-run / CI-verified. No existing successful suite was repeated. No shared-slot approvals are wired; no UserForm/transaction/production workbook changed. Next PC step: run only `Tests/test_recurring_conflicts.py` after syncing latest branch HEAD. Then implement the separate exact-member morning approval review primitive with positive, stale-member, duplicate, wrong-provider, wrong-day/time and staggered-overlap tests. Keep Grouped Save disabled.
