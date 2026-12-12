# DIOMIL — V5 journal candidate OLE safety blocker (2026-12-12)

## Confirmed operator evidence

- Private source candidate: `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm`. SHA-256 `fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a`.
- Ledger-only candidate was created successfully from original V5: `V5_LEDGER_CANDIDATE=CREATED`, source unchanged, other VBA module sources unchanged, native Save/Close/Reopen PASS.
- Independent read-only clean shell preflight: `CANDIDATE_CLEAN_SHELL_PREFLIGHT=GREEN`.
- Full application contract: `MISSING_REQUIRED_VBA_COMPONENTS`, `SAFE_CONTRACT_DETAIL=modDailyInputJournal`. **Do not weaken the contract**.
- Journal completion builder `Python/tools/build_private_v5_journal_completed_candidate_native.py` stopped at `VERIFY_SAVED_EMBEDDED_USERFORM_OLE_STREAMS` with `VbaFormStorageError`.
- The provisioner's comparison reported **10 UserForms with changed OLE streams, 17 changed streams; 0 missing and 0 added streams; 0 missing and 0 added forms**.
- Independent `Python/tools/diagnose_excel_journal_vs_noedit_ole.py --source <private-ledger-candidate> --designer-readback` failed closed at `verify source-relative OLE change footprints` with `Journal and no-edit change footprints differ`. The tool reported `SOURCE_HASH_UNCHANGED=YES`, exit 2.
- These results **do not prove actual UserForm damage** and **do not prove harmless Office normalization**. The stricter source-relative stream-change test has failed, so journal insertion into the demo is **BLOCKED**. Do not waive strict OLE/resource verification, ignore the mismatch, remove forms, or put a stub `modDailyInputJournal` in the workbook.
- No journal-completed candidate was published. Original V5 and ledger-only candidate remain intact. Private XLSM must never be committed to public GitHub.

## Single most useful next native probe

Run a **control-only** experiment on two fresh private *temporary* copies of the same ledger-only candidate, both saved by native Excel **without journal insertion**, with read-only UserForm designer readback:

```powershell
python Python/tools/diagnose_excel_journal_vs_noedit_ole.py `
  --source $source `
  --control-only `
  --designer-readback
```

The existing utility already implements `--control-only`. It changes only temporary copies, disables macros and events, and deletes the copies. Confirm source hash before and after independently. A passing control reveals reproducibility of Excel's no-edit OLE footprint; it **does not authorize** installing a journal or accepting altered resources.

If this too fails with source-relative footprint mismatch, Excel Save itself is not consistently normalizing the same stream identities. Stop journal candidate work, and proceed on unrelated read-only demo UI/design acceptance while preserving the original VBA/UserForms. If control succeeds, investigation can isolate what journal insertion changes, but **do not relax strict `assert_form_storage_preserved` without independent proof of resource integrity**.

## Delivery status

- Ledger code installation: **candidate created**, not demo accepted.
- Journal module/sheet integration: **SAFETY BLOCKED at UserForm OLE integrity**.
- Operational Apply/Restore and Grouped Save remain prohibited.
- Privacy acceptance: **NO**; operational acceptance: **NO**.
- Overall acceptance baseline remains **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**. CI GREEN is not native/clinical acceptance.


## 2026-12-12 — NO-EDIT vs NO-EDIT control completed GREEN

Actual operator output on the hash-pinned private ledger-only candidate:

```text
EXCEL INDEPENDENT SAVE COMPARISON COMPLETED
Comparison: NO-EDIT vs NO-EDIT
UserForms compared: 10
Designer structural readback: 10 forms matched
Designer comparisons: baseline-to-reopen each copy + cross-save matched
forms_missing=0
forms_added=0
streams_missing=0
streams_added=0
streams_changed=20
forms_with_changed_streams=10
form_f_changed=10
form_o_changed=10
other_streams_changed=0
Source-relative OLE change footprint matched: YES
Source-relative changed stream identities matched: 20
Not binary/resource preservation approval
Source untouched: YES
Both temporary copies removed; no operational workbook created
SOURCE_HASH_UNCHANGED=YES
NOEDIT_CONTROL_EXIT_CODE=0
```

**Interpretation:** Two separate unchanged Excel Save operations modified the same 20 OLE stream identities (f and o, one each for all 10 forms) relative to the original. Their saved stream **bytes still differed** from each other. The 10 designer-property trees matched each other and their respective pre-save states. This proves native Save changes OLE bytes even without user edits; it does **not** make arbitrary byte differences safe.

The earlier **NO-EDIT vs JOURNAL** comparison failed `Journal and no-edit change footprints differ`. That failure **still blocks** journal integration. A successful no-edit control is *not* a waiver or automatic fix for this different result. Do not retry the same journal builder until a genuinely different preservation strategy has independent evidence.

**Next delivery action:** proceed with non-mutating, read-only shape/button navigation audits and deep private-package review of the existing ledger-only candidate. Keep `modDailyInputJournal` missing, journal completed demo blocked, Apply/Restore and Grouped Save locked, privacy and operational acceptance **NO**. No private XLSM uploaded to GitHub.

## 2026-12-12 — Native private ledger-only candidate navigation GREEN

Operator executed `Python/tools/audit_private_v5_ui_navigation_readonly.py` against the hash-pinned private ledger-only candidate. Actual output:

```text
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
```

This confirms the two expected `THERAPIST_HISTORY_REPORT` shape-button bindings and visibility via native Excel COM read-only. It does **not** prove click execution, runtime navigation, form functionality, privacy clearance, journal integration, or full demo readiness. The scope is closed GREEN; **do not repeat absent a relevant workbook or contract change**.

Next parallel, non-mutating delivery work: investigate other distinct workbook UI surfaces and package privacy proof. Journal UserForm OLE differences remain unresolved. No clinical/patient writes, no Apply/Restore/Grouped Save, no distribution of private XLSM. Acceptance remains **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**.
