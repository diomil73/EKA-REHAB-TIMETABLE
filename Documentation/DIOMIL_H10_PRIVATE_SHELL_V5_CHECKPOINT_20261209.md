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
