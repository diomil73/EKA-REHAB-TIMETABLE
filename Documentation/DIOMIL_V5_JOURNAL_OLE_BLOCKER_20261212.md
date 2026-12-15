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

## 2026-12-12 — Ledger candidate deep-package privacy scan: REVIEW_REQUIRED

Actual operator read-only `Python/tools/inspect_h10_v5_deep_package_readonly.py` result for the SHA-pinned private ledger-only candidate:

```text
H10_V5_DEEP_PACKAGE_AUDIT=REVIEW_REQUIRED
XML_PARTS_PARSED=66
OPAQUE_PARTS_REQUIRING_REVIEW=3
TEXTUAL_SENSITIVE_FINDINGS=44
COUNT_WORKSHEETS=34
COUNT_SHARED_STRINGS=1
COUNT_CHARTS=3
COUNT_DRAWINGS=13
COUNT_COMMENTS=0
COUNT_PIVOT=0
COUNT_NAMES_AND_PROPERTIES=3
COUNT_EXTERNAL_AND_CONNECTIONS=0
COUNT_CUSTOM_XML=0
COUNT_VBA=1
COUNT_EMBEDDINGS=0
COUNT_MEDIA=0
COUNT_RELATIONSHIPS=2
COUNT_OTHER_XML=12
COUNT_OTHER_BINARY=0
INPUT_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
SOURCE_HASH_UNCHANGED=YES
DEEP_PACKAGE_EXIT_CODE=0
```

**Interpretation:** `exit 0` means a completed structural scan, **not** privacy clearance. The 44 are XML text/attribute fields matching at least one broad contact/identifier-shaped detector; they are neither 44 proven patients nor necessarily 44 real personal data values. The 3 opaque ZIP members require independent binary inspection, including embedded VBA; never publicly upload the XLSM or any matched content.

New focused next probe: `Python/tools/classify_private_v5_xml_privacy_findings_readonly.py`, comparing the same SHA-pinned input and reporting **only category x email/phone-like/identifier-like counts** while reusing the strict ZIP/OPC scanner. No actual values, file paths or VBA contents are emitted. This further classification does not mark values harmless and never authorizes privacy or operational acceptance.

## 2026-12-12 — Private V5 XML privacy breakdown complete (44 flagged fields)

Operator completed `Python/tools/classify_private_v5_xml_privacy_findings_readonly.py` with `PRIVACY_BREAKDOWN_EXIT_CODE=0`, unchanged source SHA and no macros or save. All 44 originally flagged XML text/attribute fields were accounted for:

| XML category | Email-like | Phone-like | 9/11 digit identifier-like |
| --- | ---: | ---: | ---: |
| Worksheets | 0 | 20 | 1 |
| Charts | 0 | 1 | 6 |
| Drawings | 0 | 13 | 0 |
| Workbook names/properties | 0 | 3 | 0 |
| All other XML categories | 0 | 0 | 0 |
| **Total** | **0** | **37** | **7** |

These are detector-shaped fields, **not identified patient records**. Some matches may be worksheet numeric contents, chart serials or drawing geometry. None can be dismissed without context. Binary/OLE VBA and other opaque package members still require private review.

A next focused value-free classifier, `Python/tools/classify_private_v5_xml_field_context_readonly.py`, reports only fixed XML context buckets (cell values/formulas, chart data, drawing geometry/text, metadata, other) by detector and existing package category, while reconciling counts to the original validated scanner. It reads only the hash-pinned private ledger-only candidate, prints no cell value/name/path, and grants no privacy acceptance.

**Do not retry prior deep package and category breakdown separately.** This new classifier internally reuses their preflight for consistency, not as a separate operator test.

## 2026-12-12 — XML field-context triage GREEN; worksheet classification unresolved

Operator read-only `Python/tools/classify_private_v5_xml_field_context_readonly.py` output, `XML_CONTEXT_EXIT_CODE=0`, unchanged source SHA and no workbook save/macros:

```text
V5_XML_FIELD_CONTEXT_AUDIT=COMPLETE
ORIGINAL_SCANNER_FLAGGED_FIELDS=44
CONTEXT_WORKSHEETS_OTHER_XML_FIELD_PHONE_LIKE=20
CONTEXT_WORKSHEETS_OTHER_XML_FIELD_IDENTIFIER_LIKE=1
CONTEXT_CHARTS_CHART_DATA_OR_REFERENCE_PHONE_LIKE=1
CONTEXT_CHARTS_CHART_DATA_OR_REFERENCE_IDENTIFIER_LIKE=6
CONTEXT_DRAWINGS_DRAWING_GEOMETRY_PHONE_LIKE=2
CONTEXT_DRAWINGS_DRAWING_TEXT_OR_PROPERTY_PHONE_LIKE=11
CONTEXT_NAMES_AND_PROPERTIES_WORKBOOK_METADATA_PHONE_LIKE=3
UNCLASSIFIED_VALUES_REMAIN_POSSIBLE=YES
OPAQUE_VBA_BINARY_REVIEW_REQUIRED=YES
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
```

All **21 worksheet matches are still generic `OTHER_XML_FIELD`**. The first context classifier only recognized specific leaf XML tags as cell data, so it cannot infer whether these 21 are genuine clinical entries or Excel technical metadata. No findings have been cleared. The 11 drawing text/property matches also remain unclassified for privacy significance.

Next single focused tool: `Python/tools/classify_private_v5_worksheet_xml_fields_readonly.py` groups **only worksheet-originated** matches by fixed ancestry-aware field roles (cell value/formula/text/attribute; row-column attributes; formatting; worksheet structure; unclassified) and by detector. It validates counts against all existing read-only OPC/privacy scans and exposes no raw values, sheet identities, XML paths or cell coordinates. No prior GREEN native probe needs rerunning separately.

Operational acceptance: **NO**; privacy acceptance: **NO**. Journal integration remains blocked at UserForm OLE differences. No private XLSM uploaded.

## 2026-12-12 — Worksheet XML ancestry scan GREEN; all 21 flagged fields are structural attributes

Operator output for `Python/tools/classify_private_v5_worksheet_xml_fields_readonly.py`:

```text
V5_WORKSHEET_XML_FIELD_TRIAGE=COMPLETE
ORIGINAL_SCANNER_FLAGGED_FIELDS=44
FIELD_WORKSHEET_STRUCTURE_ATTRIBUTE_PHONE_LIKE=20
FIELD_WORKSHEET_STRUCTURE_ATTRIBUTE_IDENTIFIER_LIKE=1
ALL_VALUES_REDACTED=YES
UNKNOWN_FIELDS_NOT_DISMISSED=YES
OPAQUE_VBA_REVIEW_REQUIRED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
SOURCE_HASH_UNCHANGED=YES
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
WORKSHEET_TRIAGE_EXIT_CODE=0
```

All **21** worksheet-related detector matches are in XML **attributes** and no matching worksheet cell text, formulas or values were identified by this particular scanner. The prior broad category `WORKSHEET_STRUCTURE` covers arbitrary descendant elements and **does not prove** a matching attribute belongs to a harmless Excel technical field; the unknown structural attributes still require classification. In particular, do not claim these 21 are all safe.

New focused read-only private tool `Python/tools/classify_private_v5_worksheet_xml_attribute_roles_readonly.py` classifies only matched worksheet XML attributes by fixed allowlisted element/attribute roles (references, layout, view/print, protection/validation, drawings, styles, other known, or `UNKNOWN_REVIEW`), reconciling its results against prior 21-field checks. It never outputs raw values, sheet names, paths, or unknown field names. Neither a known XML role nor successful execution proves privacy clearance.

**No previously passed audit is separately rerun.** The new scanner internally enforces earlier full-package and detector-count gates. Privacy acceptance and operational acceptance remain **NO**; blocked journal/Apply/Restore remain unchanged.

## 2026-12-12 — Worksheet attribute roles GREEN; 21 fields in known-element group, not yet cleared

Operator executed `Python/tools/classify_private_v5_worksheet_xml_attribute_roles_readonly.py` against the pinned ledger-only candidate, exit 0:

```text
V5_WORKSHEET_ATTRIBUTE_ROLE_AUDIT=COMPLETE
ATTRIBUTE_ROLE_PROTECTION_OR_VALIDATION_PHONE_LIKE=8
ATTRIBUTE_ROLE_OTHER_KNOWN_SCHEMA_PHONE_LIKE=12
ATTRIBUTE_ROLE_OTHER_KNOWN_SCHEMA_IDENTIFIER_LIKE=1
ALL_MATCHED_VALUES_REDACTED=YES
KNOWN_SCHEMA_DOES_NOT_MEAN_PRIVACY_CLEARED=YES
OPAQUE_VBA_REVIEW_REQUIRED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
SOURCE_HASH_UNCHANGED=YES
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
ATTRIBUTE_ROLE_EXIT_CODE=0
```

All **21** worksheet matches are now grouped into **8 protection/validation** and **13 other known-element** attributes. This classifier used a broad known-*element* fallback, which cannot establish whether the *attribute name* is actually specified by the standard or is an extension/custom field. There were no matches in `UNKNOWN_REVIEW` **under this broad categorizer**, which is not privacy approval.

New focused privacy-safe source tool `Python/tools/classify_private_v5_worksheet_xml_exact_pairs_readonly.py` checks allowlisted **exact OOXML element + attribute pairs**. Unknown pairs remain `UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW`. The output contains aggregate role counts only, never raw values, sheet names, paths, or cell coordinates. The tool retains the earlier package and detector count gates; it does not broaden acceptance.

**Do not rerun past GREEN probes separately.** All validation remains read-only against the pinned private candidate. Journal OLE integrity remains blocked; privacy acceptance and operational acceptance **NO**.

## 2026-12-12 — Exact XML pair control completed; all 21 worksheet matches unresolved

Operator executed `Python/tools/classify_private_v5_worksheet_xml_exact_pairs_readonly.py` against the pinned ledger-only candidate with exit 0:

```text
V5_EXACT_XML_PAIR_AUDIT=COMPLETE
EXACT_ROLE_UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW_PHONE_LIKE=20
EXACT_ROLE_UNKNOWN_ELEMENT_ATTRIBUTE_PAIR_REVIEW_IDENTIFIER_LIKE=1
KNOWN_PAIR_IS_NOT_PRIVACY_CLEARANCE=YES
UNKNOWN_PAIRS_REQUIRE_PRIVATE_REVIEW=YES
OPAQUE_VBA_REVIEW_REQUIRED=YES
SOURCE_HASH_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
EXACT_XML_PAIR_EXIT_CODE=0
```

All **21** worksheet XML field matches are **unrecognized by the strict allowlist of exact OOXML element/attribute pairs**, including the previous 8 broad protection/validation matches. This is not a finding of 21 actual persons or records, and it does not mean every pair is nonstandard: the exact-pair allowlist may be incomplete. Nonetheless, none are cleared.

**Stop the blind chain of generic aggregate scanners.** Next useful evidence is a **locally retained, redacted reviewer CSV** listing *names of XML elements and attributes only* (names can themselves be sensitive), detector type, counts, and `NOT_CLEARED` status. The new `Python/tools/prepare_private_v5_unknown_xml_pairs_report.py` generates this CSV *only* in `DIOMIL_PRIVATE`, never overwrites, reconciles the 21 matches with the existing strict private audit, and prints **only aggregate counts**. The report must **never be pasted into a conversation, uploaded to GitHub, or otherwise shared**. Human private review can distinguish known missing schema pairs from custom fields before any targeted code correction.

The other **23** XML findings (charts/drawings/metadata) and **3 opaque parts** have not been independently cleared. Private distribution is prohibited; privacy acceptance `NO`, operational acceptance `NO`. Journal OLE proof remains blocked. No Apply/Restore/Grouped Save.

## 2026-12-12 — Private-only unknown XML pair reviewer report created, 4 groups / 21 fields

Confirmed operator-PC output of `Python/tools/prepare_private_v5_unknown_xml_pairs_report.py`:

```text
PRIVATE_XML_PAIR_REVIEW_REPORT=CREATED
UNKNOWN_PAIR_GROUPS=4
UNKNOWN_PAIR_MATCHED_FIELDS=21
REPORT_LOCATION=DIOMIL_PRIVATE_ONLY
REPORT_MUST_NOT_BE_UPLOADED_OR_PASTED=YES
REPORT_CONTAINS_NO_MATCHED_ATTRIBUTE_VALUES=YES
SOURCE_HASH_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
PRIVATE_REVIEW_EXIT_CODE=0
```

**Precise scope:** 21 detector-matched worksheet XML attribute fields group into **4 distinct (element name, attribute name, detector) combinations** in a local CSV. The output alone does not establish the four XML names or whether they are standard Microsoft extension attributes, hashes, numeric parameters, or private content. Do **not** make up that classification, call them harmless, or assume these are 21 patients.

**Next actual decision:** review the CSV *only on the private operator PC* and classify the four groups by inspecting their element and attribute names against trusted OOXML/Excel extension specifications, without copying private CSV content into ChatGPT, GitHub or public files. If a pair cannot be proven technical, retain `NOT_CLEARED` and use private human review. Classifying a standard schema attribute still does **not** certify the underlying matched values; the privacy clearance gate remains separate. Do not generate any more aggregate-only report until the four local pairs have been reviewed.

The 23 other XML findings (chart/drawing/metadata) plus 3 opaque ZIP members remain independently unresolved. The original workbook and the private ledger candidate are unchanged; no macros/save. **Privacy acceptance NO, operational acceptance NO, journal UserForm OLE guard blocked, Apply/Restore and Grouped Save prohibited.** Acceptance baseline 8/72, D01.1 not accepted. The CSV must stay under `DIOMIL_PRIVATE` and must never be uploaded or pasted.

## 2026-12-12 — Next PC-only four-group human review workflow prepared

Added `Python/tools/review_private_v5_unknown_xml_pairs_local.py`. It reads only the existing **four-row, 21-field** local reviewer CSV and displays the *element/attribute names only to the operator's private console*, not to GitHub. It requests a **preliminary** 1/2/3 local classification for each group: possibly standard technical (independent standards proof still required), unknown, or possible personal content requiring escalation. Blank defaults to UNKNOWN. It saves the four preliminary decisions in an exclusive-create CSV under `DIOMIL_PRIVATE`. **Every row retains `clearance=NOT_CLEARED`**. The report, private console transcript and element/attribute names must never be pasted into ChatGPT, uploaded to GitHub, or otherwise shared; only the final aggregate console summary is safe to share.

This tool is **not** automated validation of the OOXML schema and does not infer a user's judgment. Without verified evidence, choose UNKNOWN (2). The tool does not open the XLSM, use COM, modify any original XML, execute macros, or approve privacy. If a prior decisions file exists it fails closed rather than overwriting human work. Continue to treat other 23 XML findings, opaque ZIP parts and blocked UserForm OLE as unresolved. No operational acceptance.

## 2026-12-12 — Operator completed preliminary review; all four groups remain UNKNOWN

Confirmed operator-PC output of `Python/tools/review_private_v5_unknown_xml_pairs_local.py`:

```text
PRIVATE_XML_REVIEW_DECISIONS=SAVED
REVIEWED_GROUPS=4
MATCHED_FIELDS=21
REVIEW_POSSIBLE_STANDARD_TECHNICAL_NEEDS_EVIDENCE=0
REVIEW_UNKNOWN_REQUIRES_REVIEW=4
REVIEW_POSSIBLE_PERSONAL_CONTENT_ESCALATE=0
DECISIONS_FILE_LOCAL_ONLY=YES
PRIVATE_CONSOLE_TRANSCRIPT_MUST_NOT_BE_SHARED=YES
WORKBOOK_OPENED=NO
WORKBOOK_SAVED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
PRIVATE_REVIEW_EXIT_CODE=0
```

All four decisions were conservatively set to UNKNOWN by the operator. This is correct: no operator technical judgment is inferred and no field is cleared. The local decisions CSV remains private and must not be uploaded or pasted.

## 2026-12-12 — Next technical probe prepared: exact worksheet attribute schema validation

Added `Python/tools/audit_private_v5_unknown_xml_pairs_ecma_schema_readonly.ps1`. It:
- verifies the exact pinned candidate workbook SHA-256 and reconciles the four private groups / 21 matches against the private decision file;
- downloads ECMA-376 Part 4, 5th edition (Transitional Migration Features, Dec 2016) from the official Ecma download URL and verifies its SHA-256 `bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd` before using its embedded `OfficeOpenXML-XMLSchema-Transitional.zip`;
- compiles only the SpreadsheetML schema dependency closure (SML + the required DrawingML schemas);
- reads worksheet XML directly from the XLSM ZIP in read-only mode and inspects .NET post-schema-validation info for the 21 matching attributes;
- prints aggregate counts only. No XML names, namespace URIs, paths, or matched values are printed. Download and extraction staging are temporary under `DIOMIL_PRIVATE` and removed by the script. It does not launch Excel, save the workbook, or execute VBA.

This probe answers only whether the matched attributes are declared by the ECMA-376 Transitional XSD and whether their values satisfy the declared schema type. A declared string attribute can still contain private content; schema validity is **not** privacy approval. Unrecognized / wildcard attributes remain unresolved. All findings stay `NOT_CLEARED`, privacy acceptance `NO`, operational acceptance `NO`.

Primary standard source: ECMA-376 page identifies Part 4 as “Transitional Migration Features”, 5th edition, Dec 2016. Its Part 4 ZIP identity is pinned to the SHA-256 in the artifact manifest. Microsoft documents `XmlDocument.Validate` as XSD validation and `XmlNode.SchemaInfo` as the post-schema-validation infoset used for attribute declaration/type information. The PowerShell tool is Windows-only and must be run on the operator PC; GitHub synthetic tests check the safety contract, not execution against the private workbook.

The new ECMA audit and its static privacy-contract tests passed the full GitHub workflow, including the Windows PowerShell parser check and complete Python regression on both operating systems. Workflow run: `48983532686`, all four jobs successful. This validates repository tests and PowerShell syntax only; it does **not** substitute for running the audit against the private workbook on the operator PC.

## 2026-12-12 — ECMA XSD loader correction

Operator-PC diagnostic of the first ECMA audit run:

```text
V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=SAFETY_STOP
FAILURE_STAGE=add_schema_to_schema_set
EXCEPTION_CLASS=MethodInvocationException
ROOT_CAUSE_CLASS=XmlSchemaException
REASON_CODE=UNEXPECTED_METHOD_OR_RUNTIME_FAILURE
PRIVATE_XML_NAMES_PRINTED=NO
MATCHED_VALUES_PRINTED=NO
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
AUDIT_EXIT_CODE=2
```

The failure occurred while adding public ECMA schema files to `XmlSchemaSet`, before the candidate workbook package was opened. It is not evidence of a workbook or privacy defect.

Corrected `Python/tools/audit_private_v5_unknown_xml_pairs_ecma_schema_readonly.ps1` to add only the SpreadsheetML root `sml.xsd`. The `XmlSchemaSet` resolver now resolves its imports recursively from the locally extracted and preflight-checked dependency closure. The previous loop manually added each imported schema a second time, risking duplicate registration and `XmlSchemaException`. The audit now checks the resolved schema count against the 10-schema closure and prints both preflighted and resolved aggregate counts.

Added a static regression test that enforces root-only schema registration and closure verification. GitHub commit sequence:
- `de47a24bc9645ad84ca765754760f6769def6975` — XSD loader correction.
- `19231ba1cfe7b181e6a8b5a12a7bd62c63e46400` — regression test.

GitHub Actions run `48990636777`: Ubuntu full regression and both synthetic safety jobs completed successfully; Windows full regression was still running at the time of this note. These CI checks do not execute the audit against the private workbook. Operator-PC rerun remains required. Privacy and operational acceptance remain NO.

Follow-up: GitHub Actions run `48990636777` completed successfully on code/test commit `19231ba1cfe7b181e6a8b5a12a7bd62c63e46400`; all four jobs passed, including Windows full regression. The later documentation-only commit does not change the tested script or tests.

## Follow-up — root-only XSD registration also fails (2026-12-12)

Operator reran the corrected audit at HEAD `dbc13fab5ee098daddb45334c9b3aca5297bbe47`. Git fast-forward and preservation checks passed, but the schema load still stopped:

```text
FAILURE_STAGE=add_spreadsheet_root_schema
EXCEPTION_CLASS=MethodInvocationException
ROOT_CAUSE_CLASS=XmlSchemaException
REASON_CODE=UNEXPECTED_METHOD_OR_RUNTIME_FAILURE
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
AUDIT_EXIT_CODE=2
```

This disproves the earlier duplicate-registration explanation as a sufficient fix. The failure is still before the candidate workbook package is opened. Do not treat it as a workbook finding or privacy clearance.

Added a narrowly scoped diagnostic around the public ECMA root XSD load. On the next run it reports only the public XSD source filename, line, position, and schema exception message, with local staging/private-root paths redacted. The private workbook is not opened until after this stage. No private workbook XML names or matched values are emitted. This is diagnostic instrumentation only; no change to the workbook, macros, journal, Apply/Restore, or acceptance gates.

Commits:
- `753a9c9025ad51a97fb6b67b17aac9bf8dfcfa33` — public-XSD-only failure detail.
- `74ee5c3b6c6fbc2a7ca8ff2d68993c8d25793f81` — regression test for safe diagnostics.

Next required evidence: rerun on the operator PC after fast-forward, then inspect the sanitized schema filename/line/message. Privacy and operational acceptance remain NO.

## 2026-12-12 — SpreadsheetML targetNamespace correction

Operator-PC diagnostic identified the exact public XSD loader defect:

```text
FAILURE_STAGE=add_spreadsheet_root_schema
EXCEPTION_CLASS=MethodInvocationException
ROOT_CAUSE_CLASS=XmlSchemaException
SCHEMA_DIAGNOSTIC_SCOPE=PUBLIC_ECMA_XSD_ONLY
SCHEMA_FAILURE_SOURCE_FILE=sml.xsd
SCHEMA_FAILURE_LINE=2
SCHEMA_FAILURE_POSITION=2
SCHEMA_FAILURE_MESSAGE=The XmlSchemaSet.Add targetNamespace argument was empty while sml.xsd declares http://schemas.openxmlformats.org/spreadsheetml/2006/main.
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
AUDIT_EXIT_CODE=2
```

Corrected the loader to:
- Read the root schema's declared `targetNamespace` from the official, hash-verified `sml.xsd`.
- Require exact match to the expected SpreadsheetML namespace `http://schemas.openxmlformats.org/spreadsheetml/2006/main`.
- Pass that explicit namespace to `XmlSchemaSet.Add()` instead of `$null`, which .NET treated as the empty namespace.

Updated static tests to require the explicit namespace and reject the previous null-namespace call.

Code/test commits:
- `1e955feeb032b264c62157a311151aaa9daa482a` — explicit namespace in loader.
- `7cc67e2396db149bdb1b338f3f05427d86037ac8` — initial regression assertions (two stale expectations caused CI-only test failures; no runtime behavior issue).
- `65ae2f85e6bdc2e4d156de91e54fef3525a3a7e1` — corrected the two stale assertions.

GitHub Actions run `48992198014` on commit `65ae2f85e6bdc2e4d156de91e54fef3525a3a7e1`: all four jobs passed (Windows + Ubuntu synthetic safety and full regression). Ubuntu full regression reported 3,644? tests must be taken from its log if needed; do not infer a total from earlier run. The workflow validates repository tests and PowerShell parsing only; the private workbook audit has not yet been rerun with the explicit namespace fix.

Next operator-PC action: fast-forward to the verified code/test HEAD and rerun the read-only ECMA audit. The next output should either show schema compilation success and proceed to worksheet-only validation, or provide a new public-schema diagnostic. No private workbook save or macro execution is authorized. All 21 XML findings remain unresolved until the audit and private review evidence support a disposition. Privacy acceptance and operational acceptance remain NO.

## Follow-up — ECMA audit interpretation and aggregate-only validation diagnostics (2026-12-12)

Operator-PC run at HEAD 4b7f7734ba13513d29a26743a51b3eafc370ab00 completed the XSD loader and worksheet scan:

```text
V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=COMPLETE
ECMA376_PART4_ARCHIVE_SHA256=VERIFIED
TRANSITIONAL_XSD_FILES_PREFLIGHTED=10
TRANSITIONAL_XSD_SCHEMAS_RESOLVED=10
WORKSHEET_PARTS_READONLY=25
MATCHED_FIELDS=21
ECMA_SCHEMA_DECLARED_AND_VALID=0
ECMA_SCHEMA_DECLARED_BUT_VALUE_INVALID=0
ECMA_SCHEMA_DECLARED_VALIDITY_UNKNOWN=0
NO_DECLARATION_OR_WILDCARD=21
SCHEMA_INFO_UNAVAILABLE=0
WORKSHEETS_WITH_SCHEMA_ERRORS=25
ALL_FINDINGS_REMAIN_NOT_CLEARED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
SOURCE_HASH_UNCHANGED=YES
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
AUDIT_EXIT_CODE=0
```

Interpretation: the selected ECMA-376 Transitional schema set did not provide a declaration or wildcard for any of the 21 matched attributes. All 25 worksheet parts also raised at least one schema validation error. Therefore this run does not establish that the 21 values are personal content, nor that they are harmless technical metadata. In particular, the presence of validation errors means the current aggregate SchemaInfo result must not be used as privacy clearance. All four private groups remain UNKNOWN_REQUIRES_REVIEW / NOT_CLEARED.

Added aggregate-only instrumentation to the same read-only audit. It records validation-event source classes (attribute / element / other-or-null), how many validation error events point directly at one of the 21 matched attributes, and broad namespace classes for the matched attributes (empty / SpreadsheetML / other OpenXML / Microsoft Office extension / other). It emits no XML names, namespace URIs, validation messages, file paths or values. This is intended to determine whether the 25 worksheet errors are directly associated with the 21 flagged attributes or with other unsupported worksheet markup.

Commits:
- 63e68a361948856adaaae096c8ec2b1c29a36a00 — aggregate-only diagnostics.
- 8a7f15c550406e5ac5fb5de4adad8f553060af97 — static regression contract.

GitHub Actions run 48993160499 on code/test HEAD 8a7f15c550406e5ac5fb5de4adad8f553060af97: all four jobs passed (Windows and Ubuntu synthetic safety; Windows and Ubuntu full regression). Ubuntu full regression: 3,645 passed, 1 skipped, 29 warnings. Windows full regression also passed. CI validates code, static safety contracts and PowerShell parsing; it does not execute the private workbook audit.

Next operator-PC action: fast-forward to the latest branch tip (including this documentation update), rerun the same read-only ECMA audit, and return only the aggregate console output. The workbook must remain unchanged, macros disabled/not run, and all privacy / operational acceptance gates remain NO.

## 2026-12-12 — Office extension namespace finding and Microsoft schema-catalog probe

Operator-PC result from the aggregate-only ECMA audit at the prior code checkpoint:

```text
SCHEMA_VALIDATION_ERROR_EVENTS_TOTAL=3169
SCHEMA_VALIDATION_WARNING_EVENTS_TOTAL=0
SCHEMA_VALIDATION_ERROR_SOURCE_ATTRIBUTE=3167
SCHEMA_VALIDATION_ERROR_SOURCE_ELEMENT=2
SCHEMA_VALIDATION_ERROR_SOURCE_OTHER_OR_NULL=0
SCHEMA_VALIDATION_ERRORS_ON_MATCHED_ATTRIBUTES=32
MATCHED_ATTRIBUTE_NAMESPACE_EMPTY=0
MATCHED_ATTRIBUTE_NAMESPACE_SPREADSHEETML=0
MATCHED_ATTRIBUTE_NAMESPACE_OPENXML_STANDARD_OTHER=0
MATCHED_ATTRIBUTE_NAMESPACE_MICROSOFT_OFFICE_EXTENSION=21
MATCHED_ATTRIBUTE_NAMESPACE_OTHER=0
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
SOURCE_HASH_UNCHANGED=YES
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
AUDIT_EXIT_CODE=0
```

Interpretation: all 21 distinct flagged worksheet attributes use Microsoft Office extension namespaces, outside the ECMA SpreadsheetML namespace currently loaded. There are 32 validation error events directly associated with the flagged attributes. The 3,169 total validation events are predominantly attribute-level and cannot be treated as 3,169 privacy findings; most relate to unsupported extension attributes outside the ECMA schema set. This does not clear the 21 findings. It explains why ECMA-only SchemaInfo did not resolve them.

External standard research found the Microsoft Open Specifications [MS-XLSX] Appendix A explicitly publishes W3C XML schemas for Excel SpreadsheetML extensions, including multiple Microsoft Office extension namespaces. The Appendix A index lists 45 schema namespaces; the [MS-XLSX] specification itself describes these as extensions to ISO/IEC 29500 SpreadsheetML and provides the extension schema catalog. Sources: Microsoft Learn MS-XLSX Appendix A (schema list and statement that full W3C schemas are provided) and MS-XLSX specification page (published version 31.0 dated 2026-11-18). The ECMA-376 audit did not include this Microsoft extension schema catalog.

Added a privacy-safe catalog-mapping stage to the same read-only audit. It compares each of the 21 matched attribute namespace URIs locally against the 45 public namespace identifiers from the MS-XLSX Appendix A index. Console output contains only opaque catalog IDs (MSXLSX_01 through MSXLSX_45), counts, and unmatched totals; it does not print private XML names, namespace URIs, values, or file paths. This is a namespace identification step only, not a declaration/type validation and not privacy clearance. Once the nonzero catalog IDs are known, the next diagnostic can be limited to the exact Microsoft extension schema(s) relevant to the flagged attributes.

Code/test commits:
- de19e932625a51c1f97c133f9ef2f861ce5b1181 — MS-XLSX 45-namespace catalog mapping.
- ccc3740f8415326d94a17ed5b21ae75360ba0766 — privacy-safe mapping test.

GitHub Actions run 48994540184 is validating the code/test change on Windows and Ubuntu. Ubuntu synthetic safety passed; Ubuntu full regression passed (3,646 passed, 1 skipped, 29 warnings). Both Windows jobs were still running when this note was prepared. Do not sync/run this updated probe until Windows full regression also passes.

Next operator-PC action after CI success: fast-forward to the verified branch tip and rerun the same read-only audit. Return the aggregate output including the nonzero MATCHED_MSXLSX_NN counts. Keep all four private groups UNKNOWN_REQUIRES_REVIEW / NOT_CLEARED. Workbook remains unchanged; no macros; privacy and operational acceptance remain NO.

## 2026-12-12 — MS-XLSX_15 maps to the data-validation UID definition

The operator-PC aggregate run confirmed:

```text
MATCHED_MSXLSX_15=21
MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_MATCHES=21
MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_GROUPS=1
MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_UNMATCHED=0
ALL_FINDINGS_REMAIN_NOT_CLEARED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
SOURCE_HASH_UNCHANGED=YES
PRIVACY_ACCEPTANCE=NO
OPERATIONAL_ACCEPTANCE=NO
AUDIT_EXIT_CODE=0
```

Public Microsoft specification research identifies MSXLSX_15 as the 2014 revision namespace. The Microsoft MS-XLSX definition of CT_DataValidation (section 2.6.5) says that its `xr:uid` attribute is an ST_Guid and specifies a unique identifier associated with that data-validation rule; its schema fragment explicitly references `xr:uid`. The global `uid` declaration is defined in section 2.5.10 and section 5.15. This is a strong candidate explanation for the 21 worksheet matches, but the private attribute local names, parent element contexts, and values have not yet been verified against that definition. Do not claim that all 21 are CT_DataValidation UIDs until the next local aggregate-only check confirms it.

Microsoft sources:
- MS-XLSX CT_DataValidation (section 2.6.5), especially target namespace, unique-identifier description, and schema reference to xr:uid: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/89029dfc-1ca8-4ff9-afe0-46f9454d09c6
- MS-XLSX uid (section 2.5.10), namespace and ST_Guid type: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90
- MS-XLSX section 5.15 full schema: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a

Added aggregate-only private diagnostics to verify (without printing any private names or values): count of attributes in the 2014 revision namespace whose local name is `uid`, count of those whose parent is the public CT_DataValidation element, count of other contexts, and count of UID values matching / failing the ST_Guid lexical form. It also reports how many UID values triggered each existing privacy detector. These checks are diagnostic evidence only; even a complete schema match does not by itself clear a persistent unique identifier for privacy purposes.

Code/test commits:
- `932a63d82278ad1e0fab7f6f0c56e5ccfa2b76a4` — aggregate-only revision UID semantic diagnostics.
- `db0f169220895ba1421877a70f923cfd7e3d00d5` — static regression contract.

GitHub Actions validation for these commits is pending at the time of this note. Do not ask the operator to sync or execute until Windows and Ubuntu synthetic-safety and full-regression jobs all pass.

Next step after CI green: rerun the same read-only audit at the verified branch tip and inspect only the new `MSXLSX15_*` aggregate counters. If the 21 fields are confirmed as `uid` on CT_DataValidation with valid ST_Guid lexical values, prepare an evidence-backed classification as standard Excel technical metadata / unique identifiers, while retaining a separate explicit privacy decision about persistence/linkability. No workbook edit, no macros, no privacy or operational acceptance.

## 2026-12-12 — UID semantic probe implementation and CI recovery

The first implementation attempt for the aggregate UID probe introduced a malformed PowerShell block and a malformed Python test string. CI caught these before any operator-PC execution. The PowerShell parser reported the errors; the script was then rebuilt from the known-good 592-line namespace-catalog version, with only the intended aggregate declarations, in-loop counters and output fields inserted. The final script is 650 lines and has no repeated audit body. The parser test now reports line/column if a future syntax error occurs.

Final code/test state:
- `fda98e869d43a1a15c6be17287a014b15ac2d192` — restored clean audit base plus aggregate MSXLSX_15 UID diagnostics.
- `2a022506190e17915c54229bda7805c28728bb40` — parser-test diagnostic string quoting fix.
- The current audit code is still read-only: it only counts the 2014 revision namespace, whether the attribute local name matches the public `uid` declaration, whether the parent is the public data-validation element, whether the value matches the ST_Guid lexical form, and overlap with the existing detectors. No private XML names or values are emitted.

GitHub Actions run `48996386946` completed all four jobs successfully:
- Ubuntu synthetic safety: PASS.
- Windows synthetic safety: PASS.
- Ubuntu full regression: 3,647 passed, 1 skipped, 29 warnings.
- Windows full regression: 3,648 passed, 30 warnings.

This CI run validates the code, tests and PowerShell parser only. It does not execute the private workbook. The next operator-PC action is to fast-forward to the verified branch tip and rerun the same read-only audit. Review only the new `MSXLSX15_*` aggregate counters. Expected evidence to confirm the hypothesis is: all 21 namespace matches have local name `uid`, all 21 are on the Microsoft `CT_DataValidation` element, and all 21 conform to the imported `ST_Guid` lexical type. Any mismatch remains unresolved. Do not clear the four groups automatically. Even if confirmed, classify them as standard Excel data-validation unique identifiers for review, and separately assess persistence/linkability. Workbook stays unchanged; no macros; privacy and operational acceptance remain NO.


## 2026-12-12 — Operator MSXLSX_15 UID result and specification reconciliation

Operator reported read-only audit exit 0: 25 worksheet parts; 21/21 matches in MSXLSX_15 revision namespace; 21/21 attribute local names are `uid`; 21/21 match the `ST_Guid` lexical pattern; 7/21 are attached to a `dataValidation` element in the 2009/9 extension namespace; 14/21 occur in other element contexts. Heuristic detectors flagged 20 phone-like and one identifier-like GUID strings, with no email-like matches. ECMA-only XSD validation still reports 3,169 error events, including 32 events sourced to matched attributes, consistent with the ECMA-only schema scope not including Microsoft extension declarations. Exit 0 confirms execution, not workbook approval.

Official Microsoft MS-XLSX specification evidence (reviewed 2026-12-12):
- [2014 revision `uid` attribute](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90): globally declared `uid` of `x:ST_Guid` type; referenced by `CT_DataValidation`.
- [Microsoft revision schema, §5.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a): confirms declaration of `uid` in the revision namespace.
- [CT_DataValidation](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/89029dfc-1ca8-4ff9-afe0-46f9454d09c6): describes `xr:uid` as the rule's unique identifier.

Evidence classification: the 21 matches now have strong public specification support for their **attribute name, namespace and GUID lexical shape**, and 7 have independently supported element context. **Do not silently reclassify the remaining 14 parent contexts as data validations.** They can be separately evaluated using the existing four-group private report and the public standard, ideally by a targeted *local-only* element-context check, rather than another generic privacy scanner. Do not copy private element names, values, worksheet paths, or private reports into chats/GitHub. A standards-described technical identifier does not prove that all other workbook XML, opaque parts, or VBA resource payloads contain no private data.

Current gates: 21 matches remain `NOT_CLEARED` pending formal policy/evidence disposition; all 23 other XML findings and 3 opaque parts remain unresolved; journal UserForm OLE guard remains blocked; `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO`, grouped save / Apply / Restore remain closed. No workbook modified, no macros run. Prioritize a limited, human-verifiable context classification and return to the functional demo roadmap, avoiding repeat of already-green audits.


## 2026-12-12 — Existing private CSV contextual review, no new workbook scan

To avoid yet another broad audit, added `Python/tools/review_private_v5_uid_parent_contexts_local.py`. It reads only the existing four-row reviewer CSV under the private directory through the already-established validator, and checks whether the 21 matches reconcile with the prior 7 data-validation parent-name candidates and 14 other-parent-context matches. It does not open the workbook or write any file. Without `--show-private-names`, stdout contains only aggregate statistics. The optional switch prints local-only XML name labels to the operator PC console, and that console output **must never** be pasted into ChatGPT, GitHub or elsewhere. The existing CSV lacks parent namespace information: even a `dataValidation` local-name match is only a candidate, not an independent namespace declaration proof. The previous native audit already counted the 7 full-context matches; this tool does not duplicate that level of evidence.

Added a single synthetic test `Tests/test_review_private_v5_uid_parent_contexts_local.py`. GitHub commits: tool `703930fe039c78cecbe3b17828be0da627e3eb9f`, executable bootstrap correction `f51f609a7d7cbe998ee47f33d030e03ea05510db`, test `1e29f7b4ad72da2fd7fcc46bf53e712a6e97a6a8`. At the time of writing, the GitHub workflow query for the test commit returned no push runs. **Do not call CI GREEN or local-PC verified.** Next action is to inspect CI when available and, only on the private operator PC, run this single focused tool if needed to identify the remaining element-local-name groups. It is not a new scan of the XLSM, is not privacy clearance, and must not obstruct parallel demo work.

Existing gates unchanged: 21/21 `NOT_CLEARED`, 23 other XML findings and 3 opaque parts unresolved, journal OLE proof blocked, privacy/operational acceptance NO, no Apply/Restore/Grouped Save.


## 2026-12-12 — V5 local UID context-review helper CI verified

The new local-only reader `Python/tools/review_private_v5_uid_parent_contexts_local.py` and its synthetic test are now covered by exact-head GitHub Actions run **49001229468**, commit `1e29f7b4ad72da2fd7fcc46bf53e712a6e97a6a8`: **4/4 jobs SUCCESS**. Full Python regression: Windows **3,649 passed / 30 warnings**; Ubuntu **3,648 passed / 1 skipped / 29 warnings**; synthetic safety passed on both OS. A follow-up documentation-only commit `85c1d63142cc3bff969edbab0ff62aece25bdcdf` also completed run **49001229468** successfully. This confirms source/tests and Windows parser/runtime compatibility; it does not run the tool against the private four-row CSV or inspect the private XLSM.

The helper reads only the existing private CSV. It validates aggregate reconciliation and, optionally, prints the local XML element/attribute labels to the operator's private console. Its default output is aggregate only. The CSV and any private-name console transcript must never be pasted or uploaded. Importantly, the existing CSV does not retain namespace URIs, so this helper cannot independently prove that a local-name `dataValidation` match belongs to the Microsoft extension namespace. The original native audit's 7/14 context split remains the stronger evidence. No privacy clearance is granted.


## 2026-12-12 — Metadata-only XLSM provenance inventory prepared for PC

Added `Python/tools/inventory_private_diomil_xlsm_metadata.py` and its synthetic tests. The tool hashes XLSM bytes and reports only basename, size, timestamp, root label and SHA-256; it does not open or parse any workbook, inspect cell values or VBA, launch Excel, or modify files. Optional PowerShell history inspection emits only the basename associated with the latest literal `--shell` argument.

Full CI at commit `1516ac397639a3c2e4f134f712e66d3351688fb1`, run **49010843141**, 4/4 SUCCESS: Windows 3,651 passed / 31 warnings; Ubuntu 3,650 passed / 1 skipped / 31 warnings; synthetic safety both OS SUCCESS. Final privacy-only output adjustment commit `84e2b640e88ee780d0327457bebdaf13f539b214`, run **49010979972**, Ubuntu full regression + synthetic safety both OS SUCCESS; Windows full regression pending at time of checkpoint. The helper is ready for one operator-PC metadata run after syncing.

Next: identify the actual `--shell` before any further V5 ledger source analysis. Do not assume V5 is the canonical intake. The handover file contains the exact PowerShell invocation. Await operator output only for this metadata inventory; do not request the XLSM or any clinical source.


## 2026-12-12 — V5 candidate history navigation native read-only GREEN

Operator result from `audit_private_v5_ui_navigation_readonly.py`: `V5_PRIVATE_NAVIGATION_READONLY=COMPLETE`; `EKAHISTORY_BACK_BINDING=GREEN`; `EKAHISTORY_MASTER_BINDING=GREEN`; source hash unchanged; workbook not saved; macros not executed; journal integration not attempted; exit 0. The evidence is limited to the two visible shape bindings on `THERAPIST_HISTORY_REPORT`. It does not close the UserForm/OLE journal blocker, prove ledger module identity, or grant privacy/operational acceptance.

The operator has already supplied the relevant XLSM candidates and two review CSV artifacts in the conversation. Do not request a broad private-folder inventory or further workbook uploads. The only outstanding provenance input is the basename of the exact `--shell` argument from the local PowerShell history for `prepare_real_data_practice_demo.py`, if a literal invocation exists. After that, inspect only the identified approved shell's ledger headers and embedded module source ReadOnly with macros disabled. No S–X comparison, VBA replacement, Save, Restore or Apply. Acceptance stays 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy/operational acceptance NO.


### 2026-12-12 — V5 candidate 546-line casefold proof, literal-sensitivity follow-up

Native ReadOnly macro-disabled PC diagnostic on hash-pinned \`DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm\` returned:
\`LEDGER_HEADERS_MODERN_A_L=YES\`, \`MODULE_PRESENT=modDailyChangeLedger\`,
\`MODULE_SOURCE_MATCH=NO\`, \`MODULE_SOURCE_CASE_INSENSITIVE_MATCH=YES\`,
546 actual/expected logical lines,
expected SHA256 \`073e2d7ee259cf76148019efcfe87b4080a306aafb12b58aa946485c4db691d4\`,
actual SHA256 \`5a109b4a3b84a323b432282b04a359590664d5344891d2375597507e07a4bb0d\`.
First difference line 24 was \`ws.Rows.Count\` vs \`ws.rows.count\`; context also showed \`.Value\` vs \`.value\`. No workbook Save or macro execution, exit 3 due to strict source identity mismatch.

This proves whole-source case-insensitive textual equality, NOT full VBA semantic equivalence, because string literals inside double quotes can have case-sensitive runtime meaning. Do not waive strict identity gate or claim full acceptance based on casefold alone.

New focused aggregate-only literal sensitivity diagnostic added in \`Python/tools/diagnose_h10_v5_ledger_module_readonly.py\` with tests in \`Tests/test_h10_v5_ledger_module_readonly.py\`. Reports \`MODULE_CHANGED_LINES\`, \`MODULE_QUOTED_LITERAL_CHANGED_LINES\`, and \`MODULE_QUOTED_LITERALS_EXACT\`, without printing any literal bodies beyond the already-existing first-difference context. Original strict SHA/source check stays unchanged. Source/test commit \`1f0d33bfd4e174b32d4c27cba7d0034339a7a6c7\`, CI not yet verified at entry creation. No workbook edits, no VBA replacements, no journal Apply or Restore; D01.1 IN_PROGRESS and 8/72 accepted; privacy/operational acceptance NO.


### 2026-12-13 — XML UID parent-context follow-up prepared (do not repeat earlier audits)

Source basis: uploaded conversation archive 046-2026-12-12-Συνέχεια ελέγχου XML.md records the native read-only ECMA/MS-XLSX result:
- 21/21 matches are the Microsoft MSXLSX_15 revision namespace's uid attribute.
- All 21 are lexically valid ST_Guid.
- 7 are on the specifically recognized Microsoft CT_DataValidation element.
- 14 are on other parent contexts; exact parent element contexts have not yet been classified.
- All 21 remain NOT_CLEARED; workbook hash unchanged, no Save, no macros. ECMA-only schema validation found no declaration/wildcard for all 21, as expected for this Microsoft extension namespace. Do not rerun ECMA/XSD or MS-XLSX namespace matching.

The four-group human local review was already completed in the earlier conversation: all four groups were marked UNKNOWN_REQUIRES_REVIEW, 21 fields, decisions saved locally. Do not ask the operator to repeat that review or paste any private XML names.

Added one distinct, read-only local utility: Python/tools/audit_private_v5_uid_parent_contexts_readonly.py, with synthetic tests Tests/test_audit_private_v5_uid_parent_contexts_readonly.py. It reads only the hash-pinned candidate's 25 worksheet XML parts, no Excel/COM, no cells as business data, no VBA, and prints only fixed aggregate buckets for parent element namespace and role. It emits no XML local names, namespace URIs, part paths, or attribute values. It verifies exact expected totals 21/7/14, GUID lexical validity, and source hash unchanged. It does not clear findings or grant privacy/operational acceptance.

Code commit f40525efade75c50d99a61581b0d303f5504b4f9; test commit 1d6b1ece9ca9c4508e1cfb56cdbb04988e7f812b. GitHub Actions run 49090136588: GitHub Actions run 49090136588 completed 4/4 SUCCESS: Windows full regression 3,666 passed / 31 warnings; Ubuntu full regression 3,665 passed / 1 skipped / 29 warnings; both synthetic safety jobs SUCCESS.

Next PC step after Windows job also succeeds: pull latest branch tip, verify local worktree safety while preserving all untracked files, then run only the new audit_private_v5_uid_parent_contexts_readonly.py against %USERPROFILE%\\Documents\\DIOMIL_PRIVATE. Do not rerun prior ECMA audit, UID audit, interactive 4-group review, VBA casefold comparison, navigation audit, OLE no-edit control, or journal builder. Return only aggregate output. Interpret namespace/role buckets against official MS-XLSX definitions before making any clearance decision. Journal/OLE integration remains separately blocked; acceptance 8/72; privacy and operational acceptance NO.


### 2026-12-13 — UID parent-context audit CI correction

The first scoped-audit CI run exposed a synthetic-test expectation error, not a production audit failure: `ext` and `extLst` are correctly bucketed as `EXTENSION_CONTAINER`, so only 10 of the 14 non-DataValidation examples belong in `SPREADSHEETML_ELEMENT`. Corrected the test to expect 10 SpreadsheetML element roles and 4 extension-container roles. Current commit: `ed881e8052c3c8ccd9a76e3794a348d9aa4ae237`. New CI run `49091392721`: Ubuntu full regression **3,666 passed / 1 skipped / 28 warnings**; synthetic safety Ubuntu and Windows both SUCCESS; Windows full regression still running at this checkpoint. The local private audit has NOT yet been rerun. Next: await Windows full regression; only if all four jobs pass, pull latest branch and run the corrected scoped audit once. No prior audit/review is to be repeated. All findings remain NOT_CLEARED; privacy/operational acceptance NO.


### 2026-12-13 — Private UID parent-context result reconciled with MS-XLSX

Operator completed the corrected, hash-pinned local audit on the private V5 candidate. Exact aggregate result: 25 worksheet parts; four previously reviewed private groups; 21 reviewed flagged fields; 7 `xr:uid` on the Microsoft 2009/9 `CT_DataValidation` element; 14 on other parents; all 21 parent namespaces/roles split as 7 `MSXLSX_04` / `DATA_VALIDATION` and 14 `SPREADSHEETML_MAIN` / `SPREADSHEETML_ELEMENT`; four distinct parent element contexts; zero invalid ST_Guid lexical values; all UID values unique; source hash unchanged; no Excel open/save/macros. All findings remain NOT_CLEARED; privacy and operational acceptance NO.

Official Microsoft MS-XLSX §2.5.10 defines the 2014 revision-namespace `uid` as an ST_Guid unique identifier and lists `CT_DataValidation` as its referencing type. The §5.15 schema declares the global `uid`; the `CT_DataValidation` complex type explicitly references it. This directly supports the 7 DataValidation occurrences. It does NOT document the other 14 SpreadsheetML-main parent contexts as references to this 2014 `uid`; therefore those 14 remain unresolved and must not be silently cleared as standard DataValidation metadata. Sources: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90 ; https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/89029dfc-1ca8-4ff9-afe0-46f9454d09c6 ; https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a . The 14 contexts remain locally private; do not print/paste their XML names or values.

Corrected code/test commit `ed881e8052c3c8ccd9a76e3794a348d9aa4ae237`; exact-head CI run `49091392721` completed 4/4 SUCCESS: Windows full regression 3,667 passed / 31 warnings; Ubuntu 3,666 passed / 1 skipped / 28 warnings; both synthetic safety jobs SUCCESS. Documentation checkpoint commit `8f05421fe7b3df99d0e0cc1022e9ece6da509ea5`, run `49091505179` also completed 4/4 SUCCESS.

No further UID/ECMA/MS-XLSX/XSD scan or four-group review is justified now. Close this narrow UID audit subtask as evidence-complete but not privacy-cleared. Return effort to the approved functional priority order: D01.1 Restore schema/ownership boundary first. The exact approved `--shell` supplied to `prepare_real_data_practice_demo.py` remains unproven; the private V5 candidate is not automatically canonical. Existing PSReadLine search returned DEMO_COMMAND=NOT_FOUND, so do not repeat it blindly or substitute a guessed shell. Next useful PC input is the basename of the approved empty intake shell from the original build record; if not recoverable, ask the operator to identify the intended shell before any workbook inspection. No private workbook to GitHub; no VBA edits, Save, Apply, Restore, Grouped Save or clinical writes. Acceptance remains 8/72, D01.1 IN_PROGRESS / NOT PASSED, privacy and operational acceptance NO.


## 2026-12-13 addendum — exact dual-schema Restore dispatch (source + CI GREEN; native proof pending)

The earlier source-level conflict is now addressed without migration or header rewriting. `Python/tools/restore_daily_replacement_fact.py::classify_daily_change_ledger_headers` accepts only either exact signature and returns an explicit immutable column map:
- Modern A:L (`daily_change_ledger_in_place_vba.HEADERS`): Status J/10, RestoredAt K/11, DisplayRow L/12.
- Legacy A:S (`LEGACY_DAILY_CHANGE_LEDGER_HEADERS`): Status L/12, RestoredAt Q/17, DisplayRow S/19.
Trailing blank cells are ignored; missing, reordered, mixed or extra non-empty headers fail closed. The legacy-only compatibility validator remains available for code that explicitly requires A:S.

Both restore paths now use the same exact classifier. Single restore `_mark_ledger_restored` discovers the last nonempty header cell and writes only the selected Status/RestoredAt columns. Bulk `_RestoreOutputBackend._validate_ledger_schema` stores the schema map before `_apply_master_projection` or any business write; `_mark_ledger_rows` refuses to write unless that preflight ran, then writes only the mapped columns. This is a source-level compatibility fix, not a schema migration and not proof that the embedded VBA module matches the selected schema.

Updated synthetic tests cover both exact signatures, the correct column mappings, trailing blanks, malformed/mixed schemas, duplicate ChangeID rejection, preservation of DisplayRow, and the requirement for prior preflight. Upgraded `Python/tools/diagnose_daily_restore_ledger_schema_native.py` to create three fresh fictional XLSX workbooks (modern, legacy, malformed), run the production classifier and production row writer through Excel COM, verify only owned Status/RestoredAt cells change, then Save/Close/ReadOnly-Reopen. It sets AutomationSecurity=3, does not invoke macros, and never opens an existing workbook. It is the next PC-native proof and has NOT yet been run.

Code/test/native-diagnostic commits: `f4f02da75e3d7fb3691bd9986f3f88a9cdc8ee08`, `e2f27f57bd4c866ff5091e6da81430ca64b6ac07`, `8ed56b8acf8ffe99db156a09a921d6eb4bee29bc`, `60c1bfce802d343d813608ce48dbe01ce90ceecf`, `bbe164842ebaab16740f00b3f948664d4309b013`, `a2b03f98b2520eb3ce5fce4456184f076a291199`, `fb0e2d5795458e7c8a17b09265e764c487c78dad`, `ac346aba1c317fbc3634b6c841bd598754f9a388`, `b5dfc81712ca8d4c307fbc50a41575a4586e8e17`. Final CI run `49092534884` completed 4/4 SUCCESS: Windows full regression **3,674 passed / 29 warnings**; Ubuntu **3,673 passed / 1 skipped / 26 warnings**; both synthetic safety jobs SUCCESS. No workbook was opened, no macros executed, and no Save/Restore/Apply performed by this source/CI work.

**Next PC step:** fast-forward to the current branch tip, verify tracked worktree is clean while preserving untracked files, then run only `Python/tools/diagnose_daily_restore_ledger_schema_native.py --output-dir Excel/previews/DIOMIL_LEDGER_SCHEMA_DISPATCH_NATIVE_<timestamp>` with a new unused output directory. Expected aggregate outputs: `LEGACY_A_S_ACCEPTED_AND_MAPPED=YES`, `MODERN_A_L_ACCEPTED_AND_MAPPED=YES`, `MALFORMED_SCHEMA_REJECTED=YES`, `OWNED_COLUMNS_ONLY=YES`, `SAVE_CLOSE_READONLY_REOPEN=YES`. This is synthetic Excel COM only. Do not run any real workbook Restore/Apply or re-run the older legacy-only diagnostic. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance remains 8/72; privacy and operational acceptance NO.


## 2026-12-15 — Source-level Journal Save-boundary finding (no further native retry)

Following the confirmed **missing `modDailyInputJournal`** Application Contract
on the new 2026-12-15 Ledger-only private XLSM, reviewed the actual provisioning
call chain, not just the old high-level checkpoint:

1. `build_private_v5_journal_completed_candidate_native.py::build` calls
   `provision_daily_input_journal(source, staged)` before importing the
   Journal standard module.
2. `provision_daily_input_journal` calls
   `ensure_daily_input_journal_sheet(workbook)` and **later** explicitly
   `workbook.Save()` before OLE/Designer verification.
3. `ensure_daily_input_journal_sheet` itself calls **`workbook.Save()`
   immediately after creating the new protected veryHidden worksheet**.
   Thus the provisioning path for a previously absent Journal worksheet
   contains **two native Excel Save boundaries before any new Journal
   standard-module import**. It is not a single-save comparison.
4. Any native Save can rewrite UserForm f/o streams even with no editing,
   already proven by the 2026-12-12 no-edit/no-edit control. The prior
   no-edit-vs-journal footprint mismatch remains valid and blocking.

**Bounded hypothesis, not proof:** multiple Save boundaries and worksheet
addition may contribute to the unequal source-relative OLE footprints.
The current comparison does not isolate first Save, second Save, new sheet
creation, and later standard-module installation. Do **not** infer these
revisions are harmless or that eliminating a Save makes the builder safe.
Removing the early Save without checking callers and crash durability would
be an unreviewed behavior change. Do not retry the old native Journal
installer or weaken `assert_form_storage_preserved`.

**Next engineering action, source-only:** inventory all
`ensure_daily_input_journal_sheet` callers and its save-dependent contracts;
design a staged one-save provisional pathway *only if* it preserves existing
callers' behavior and independent pre/post UserForm structural and OLE
acceptance, and maintain explicit no-production-apply guard. Any future
Windows native experiment must use newly created fictional private copies
and an independently approved diagnostic; the existing failed artifact is
preserved. The source finding alone does not close Journal, Application
Contract, privacy, or operational acceptance.


### 2026-12-15 — Deferred provisioning Save source fix (CI/native verification distinct)

Implemented the narrow source-side Save-ownership correction identified above:
- `daily_input_journal_sheet.ensure_daily_input_journal_sheet(workbook, *, save_after_create=True)`
  retains the prior **save-on-create default** for existing users.
- `provision_daily_input_journal_native.provision_daily_input_journal`
  supplies `save_after_create=False` and owns the one subsequent explicit
  `workbook.Save()` after the journal structural preflight. Existing
  journal rows are not cleared and missing/new journal keeps exact headers,
  protection and VeryHidden invariants.
- Focused tests added for deferred helper Save, retained legacy default,
  schema/protection, and single explicit Save within the provisioner.

Commits: `e850f6ad`, `84b9fdac`, `541909c3`, `ce1cf95a`.
This removes a redundant Save boundary **in source**, but does NOT establish
UserForm resource preservation, native success, or safe Journal integration.
The earlier OLE failure still applies to its original binary artifacts.
**DO NOT retry the Journal builder on the operator's private clinical XLSM**
based on this fix alone. CI result, native synthetic independent control and
source-relative OLE proof are each separate gates. Never change or waive
`assert_form_storage_preserved`; Apply/Restore remain locked. Privacy and
operational acceptance remain NO.


### 2026-12-15 — Independent single-save OLE comparative diagnostic prepared

The narrowed deferred-save source correction on the Journal provisioner
(`e850f6ad`, `84b9fdac`, `541909c3`, `ce1cf95a`) completed
GitHub Actions `49610851471` at commit `b2fbc6fd`: **4/4 SUCCESS**.
This is source/test validation only, not a native OLE clearance.

To isolate the previously untested single-save boundary, extended the existing
`Python/tools/diagnose_excel_journal_vs_noedit_ole.py` with explicit opt-in
`--single-save-journal`:
- Use **two fresh temporary copies** of the same workbook; first native
  control saves without edits, second creates an empty protected/veryHidden
  Journal with `save_after_create=False` then explicitly calls **one**
  `book.Save()`, following the updated provisioner.
- Existing legacy/default diagnostic behavior and all other fictional
  revision/handoff modes stay unchanged. The new flag rejects
  `--control-only`, fictional revisions, sequential and handoff options
  to avoid conflating Save counts.
- With `--designer-readback`, compare designer property trees before/after
  both saves and between copies. Continue strict source-relative OLE stream
  identity/footprint checking, no tolerance bypass and no patient data output.
- Added deterministic synthetic tests for one Save in each copy and
  rejection of incompatible diagnostic options.

Code `03b7c721`, tests `d0ec70e6`; **new exact-head CI and PC-native
result are still pending**. Only after CI GREEN may a **distinctly approved
disposable Windows native** experiment with the new flag be considered.
A positive footprint comparison is still **not UserForm byte preservation or
operational acceptance**, and would not authorize reinstalling the Journal
into the private working demo. Never call the old Journal completion builder
against the existing candidate based on this evidence alone.


### 2026-12-15 — SINGLE-SAVE JOURNAL OLE CONTROL NATIVE GREEN (operator evidence)

On the new private Ledger-only candidate
`DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_195616_020.xlsm`,
operator pulled source with `GIT_SYNC=GREEN` and ran
`diagnose_excel_journal_vs_noedit_ole.py --single-save-journal
--designer-readback`. Actual native result:

```text
EXCEL INDEPENDENT SAVE COMPARISON COMPLETED
Comparison: NO-EDIT vs JOURNAL
Journal Save boundary: ONE_EXPLICIT_SAVE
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
OLE_DIAGNOSTIC_EXIT_CODE=0
CANDIDATE_SHA256_UNCHANGED=True
SINGLE_SAVE_OLE_COMPARISON=COMPLETE
USERFORM_INTEGRITY_APPROVAL=NO
OPERATIONAL_ACCEPTANCE=NO
```

**What changed:** Previously, the two-Save Journal setup changed 17
streams relative to control's 20, and strict source-relative footprint
matching failed. With exactly one Journal Save, both copies change the
same twenty `f`/`o` UserForm streams and the cross-save designer
property trees are equal. This closes the **single-save comparative
footprint diagnostic** GREEN, not the original byte preservation gate.

**What did NOT change:** There are still 20 **byte-different streams
between the no-edit and journal copies**. Both may also be byte-different
from the unsaved original. `assert_form_storage_preserved` explicitly
requires exact original-stream digests and would still fail on a Save
that changes those streams. Do not equate equal changed-stream identities
with equal stream bytes, do not bypass the guard, and do not install
`modDailyInputJournal` in the operator private candidate. The builder's
full native AppContract remains blocked.

**Next engineering action:** investigate deterministic *semantic* and
resource-preservation assurance beyond VBE designer property trees and
opaque raw stream hashes, or a staged package strategy with independently
verified exact UserForm resource preservation. Avoid rerunning the
already GREEN single-save diagnostic; preserve privacy/operational
acceptance NO and 8/72.


### 2026-12-15 — Independent UserForm .frm/.frx export readback prepared (NOT YET NATIVE)

Beyond the already GREEN single-save OLE stream-identity comparison, the
native diagnostic now supports **`--resource-export-readback`** (opt-in).
After both independent disposable copies are saved and closed, it opens
each one separately **ReadOnly** with macros disabled, exports native
VBA components through the existing trusted `audit_vba_components`,
and counts cross-copy changes in original UserForms only:
`RESOURCE_FORM_CODE_CHANGED`, `RESOURCE_FORM_EXPORT_CHANGED`,
`RESOURCE_FORM_FRX_CHANGED`, and `RESOURCE_FORM_FRX_MISSING`.
UserForm names, actual source, export bytes, digest values, file paths,
or patient facts are never included in these counts. Form inventory must
match exactly; duplicate or missing forms stop the diagnostic.
The existing independent OLE footprint and designer verification remain
unchanged and strict. New implementation and scoped tests:
`7773d9ae`, `1ac3f3f5`.

**Important limitation:** VBE `.frm` and `.frx` export digests themselves
may vary because of Office serialization, exactly why prior native
`vba_semantic_audit` required a separate OLE preservation gate.
An identical export digest strengthens the evidence but does NOT prove
all runtime resources, OLE byte identity or clinical safety; a mismatch
remains unexplained, NEVER silently accepted. The strict
`assert_form_storage_preserved` guard remains unchanged.
Source/test CI and native operator result are pending; no fresh PC run
until source CI completes GREEN. No production workbook touched, no
journal module installed, no operational approval.


### 2026-12-15 — Native UserForm export resource audit: SOURCE/FRM GREEN, FRX DIFFERENT

Operator executed the new `--resource-export-readback` option on the
existing verified Ledger-only private candidate, with
`--single-save-journal --designer-readback`, after Git synchronization.
The two freshly created trial copies were independently reopened read-only;
original private source was not modified.

Actual output:
```text
GIT_SYNC=GREEN
EXCEL INDEPENDENT SAVE COMPARISON COMPLETED
Comparison: NO-EDIT vs JOURNAL
Journal Save boundary: ONE_EXPLICIT_SAVE
UserForms compared: 10
Designer structural readback: 10 forms matched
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
RESOURCE_FORM_CODE_CHANGED=0
RESOURCE_FORM_EXPORT_CHANGED=0
RESOURCE_FORM_FRX_CHANGED=10
RESOURCE_FORM_FRX_MISSING=0
USERFORM_RESOURCE_TEST_EXIT_CODE=0
CANDIDATE_SHA256_UNCHANGED=True
USERFORM_RESOURCE_DIAGNOSTIC=COMPLETE
USERFORM_INTEGRITY_APPROVAL=NO
OPERATIONAL_ACCEPTANCE=NO
```

Interpretation: All 10 UserForm **code digests** and **textual exported
.frm digests** matched across the no-edit and Journal disposable copies;
all 10 exported **binary .frx digests differed**. No `.frx` went missing.
The designer-readback structure/properties matched on all 10 forms.
Twenty internal f/o stream digests differ across copies, although the
source-relative changed-stream identity footprint matches. This is a
**completed diagnostic**, not a resource-integrity pass. Byte-sensitive
`assert_form_storage_preserved` still correctly rejects the changed
UserForm streams. `vba_semantic_audit` explicitly allows differences in
exported FRX *only after independently verifying embedded OLE streams*
as identical, a condition not met here. Do not waive that condition.

Do NOT repeat the single-save, FRX export, XML/UID, or no-edit controls
without a materially different validation hypothesis. No more aggregate
difference-count tests solve the fundamental integrity question.

Next engineering gate should be **a preservation strategy**, not a
third comparison on the same candidate: establish a safe, documented
method either to preserve the original UserForm binary resources exactly
while adding the new Journal module/sheet (with VBA-project/project-stream
coherence independently validated), or to prove equivalent resources via
a sufficiently complete MSForms/OLE parser plus controlled runtime
behavior checks on wholly fictional workbooks. Do not attempt raw
vbaProject.bin/OLE manipulation on the private candidate, or assume
VBE exports cover picture/list resources and event wiring. The first
approach is technically challenging and needs an independent reversible
synthetic proof before any private candidate build.

The new Journal module is still missing, full Application Contract is
still NOT PASSED, the current Ledger-only candidate remains intact,
8/72 accepted scope unchanged, privacy/operational acceptance NO.


### 2026-12-15 — Alternative binary restoration strategy examined; not suitable for Journal insertion

A previously implemented **`Python/tools/restore_disposable_vba_binary.py`**
was located and reviewed against the current Journal barrier. It has a
deliberately strict contract: the donor and candidate must have **identical
ZIP member inventories** and its output replaces the **entire**
`xl/vbaProject.bin` with the donor's original one. Its existing three
synthetic tests cover only replacing a VBA binary in an unchanged-package
topology; it does not merge VBA components or verify project code-name
mapping for a new sheet.

Therefore, **do not use that binary restoration helper as a shortcut to
preserve UserForms while adding Journal**. It would also replace the newly
added `modDailyInputJournal` with the donor's VBA project and could leave
new Journal worksheet/document-component identities inconsistent. The
existing exact-topology guard is correct and must not be weakened.

Confirmed constraints for a real integration method:
1. Keep the newly added protected VeryHidden Journal worksheet, its
   correct VBA document-component/code-name ownership and approved
   `modDailyInputJournal` source in the **same coherent VBA project**.
2. Preserve all original UserForm binary resource payloads/relationships,
   control bindings and component code, including resources not exposed
   via the designer and FRM textual export.
3. Prove a synthetic one-save staged artifact through independent
   binary/resource checks and native Excel reopen, compile and
   form-behavior checks without invoking production Apply/Restore.
4. Only then consider a new private candidate from the untouched source,
   subject to the existing strict privacy and operational gates.

Until there is a *real integration implementation satisfying these
conditions*, the Journal builder remains blocked. No experiments using
unverified direct OLE stream surgery or whole-project binary replacement
on the private XLSM. The previous native result is preserved:
`RESOURCE_FORM_CODE_CHANGED=0`,
`RESOURCE_FORM_EXPORT_CHANGED=0`,
`RESOURCE_FORM_FRX_CHANGED=10`, strict UserForm-byte preservation NOT passed.

This records a concrete excluded route; it is **not another native
diagnostic request** and does not change acceptance (8/72, privacy NO,
operational NO).


### 2026-12-15 — Journal installer destructive-replacement safety tightened

CI run `49614548668` for the preceding Application Contract Journal
module/sheet identity hardening finished **4/4 SUCCESS**. No private
workbook was opened. Inspection of `daily_input_journal_vba.py` found
that its standalone `install_daily_input_journal` helper previously
removed any existing component called `modDailyInputJournal` before
installing approved source. That was unsafe as an idempotency strategy:
it could silently delete unknown preexisting code or falsely treat a
VBE inspection/access failure as an absent component.

The helper now inventories VBComponents by indexed name first; it
**refuses to modify** a project with an existing Journal component
(case-insensitive), duplicate identities or inaccessible inventory.
It adds approved source only if the inventory proves the module absent.
No module removal is possible through this helper. Focused source tests
assert no Add/Remove on existing/duplicate/failing inventories and error
text redaction. Source/test commits `01b2d979`, `91ce0dcc`.
These changes do **not** solve the OLE/FRX integration blocker, do not
alter the staged native builder (which already checks absence before
`VBComponents.Add(1)`) and authorize no production/real workbook write.
Current change requires its own CI result. Native acceptance remains
NO, private Ledger candidate unchanged, accepted count 8/72.


### 2026-12-15 — Crucial native control: FRX exports differ with ZERO saves

Operator ran the existing independent
`Python/tools/diagnose_vba_export_repeatability.py` against the pinned
private Ledger-only candidate. It made **one disposable byte-copy**, opened
that copy **read-only**, and exported **the same 66 VBA components twice
from the same open, unmodified Excel instance**. There were no workbook
saves, no Journal, no macro invocation, and source SHA was unchanged.

Native result:
```text
VBA READ-ONLY REPEATABILITY PROBE COMPLETED
Components audited: 66
Two exports without saving identical: NO
Export comparison: Preexisting VBA component mismatch: missing=0 identity=0 code=0 export=0 resource=10
Source untouched: YES
No journal installed; no workbook saved; disposable copy deleted
VBA_REPEATABILITY_EXIT_CODE=3
CANDIDATE_SHA256_UNCHANGED=True
APPLY_RESTORE_INVOKED=NO
OPERATIONAL_ACCEPTANCE=NO
SAFETY STOP: Preserve diagnostic result
```

**Interpretation corrected:** The VBE-exported `.frx` binary byte output
is **non-repeatable on this same unchanged workbook without any Save**.
All 10 .frx export digests differed even in this controlled no-edit
condition, while VBA code and exported .frm text stayed identical.
Thus the earlier `RESOURCE_FORM_FRX_CHANGED=10` between no-edit and
Journal *does not establish* that Journal caused a resource change.
The exported FRX digest is not a trustworthy binary-preservation oracle
for this environment. It also does NOT establish that all resources
are safe, or explain the underlying OLE `f/o` differences.

`VBA_REPEATABILITY_EXIT_CODE=3` is the diagnostic's intentional
non-repeatable result, **not an accidental integration/test failure**.
Preserve this as a completed, informative negative control; do not
rerun or attempt to normalize arbitrary FRX bytes to force success.
The native source and temporary copy were preserved/deleted as intended.
Continue to require independent stable resource assurance before any
Journal module installation into a private workbook; leave
`assert_form_storage_preserved` strict. No accepted-count or privacy /
operational state change (8/72, NO/NO).


### 2026-12-15 — Demo-critical Journal integration decision after PIN prototypes

**Independent operator evidence received:** on exact HEAD
`9ef20acd0d3fad6bce668135ba4e309d8443411c`,
`Tests/test_report_operation_session_gate.py` completed
`7 passed in 14.00s`, `REPORT_SESSION_ELIGIBILITY_EXIT_CODE=0`,
`DIOMIL_REPORT_SESSION_ELIGIBILITY=GREEN`.
No XLSM, real PINs, macros or Windows service used. This closes
only the *synthetic report eligibility* gate and is not Journal or
operational acceptance.

**Delivery priority reset:** stop proliferating disconnected
role/PIN/report eligibility prototypes and repeated local synthetic
tests as a substitute for an integrated workbook demo. The actual
V5 demo blocker is still loss of strict UserForm binary identity during
native Excel Save. Existing read-only navigation controls, ledger
static-contract and five-adapter synthetic/native tests have already
passed in their stated scopes; do not repeat them.

**Existing code path checked:**
- `Python/tools/build_private_v5_journal_completed_candidate_native.py`
  still pins the **obsolete** `EXPECTED_INPUT_SHA`
  `fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a`,
  which belongs to an older V5 input, NOT the current private
  Ledger-only candidate `AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`.
  Even ignoring that identity stop would not make the builder safe.
  **Do not edit the pin merely to make the builder runnable.**
- The builder provisions a VeryHidden protected Journal sheet,
  imports a standard module, Saves/Reopens, then invokes strict
  native Application Contract. Provisioner's embedded OLE gate
  already fails against changed form streams. The existing
  `vba_form_storage.assert_form_storage_preserved` compares
  **complete UserForm stream sets and actual SHA-256 digests**, not
  superficial component names or designer controls.
- No-edit Saves rewrite form f/o streams. Native FRX exports differ
  even with ZERO Saves, thus exported FRX is unusable as a
  preservation oracle. Designer geometry/control equality does not
  verify pictures, embedded binary payloads, event bindings or all
  underlying UserForm resources. A matching change-footprint is
  diagnostic evidence only. The whole `xl/vbaProject.bin` donor
  restoration helper would discard the added Journal component
  and risk new-sheet VBA project inconsistency.

**Specific preservation-first integration strategy, in order:**

1. Build an **entirely fictional, newly created workbook fixture**
   with multiple nontrivial UserForms, nested controls, embedded
   pictures/resources and event-linked controls, then capture both
   original OLE storage inventory and behavioral expectations.
   This fixture must contain no real patient or staff facts and
   must be generated outside the real private candidate.
2. On disposable synthetic copies only, investigate an
   independently reviewed **component-aware VBA-project
   transformation** or another supported integration mechanism
   that adds both the exact Journal standard module AND the
   corresponding worksheet/document module coherently while
   preserving every baseline UserForm OLE stream byte-for-byte.
   No whole-project donor overwrite, direct unreviewed OLE
   surgery, or copying just form f/o streams is acceptable.
3. Accept the transformation strategy **only if** it passes:
   (a) exact original UserForm stream digests and complete stream
   inventory, (b) full VBA project/document-module and sheet
   code-name coherence, (c) approved Journal source/headers/
   VeryHidden/protected state, (d) native Save/Close/reopen,
   (e) isolated compile and form/control/resource/runtime
   behavioral checks with fictional data, (f) no unintended
   VBA/worksheet changes, no macros in the private candidate,
   (g) rollback/crash evidence. No single form-readback test
   substitutes for this independent bundle.
4. Only after an independently accepted synthetic method exists,
   design a **new**, hash-pinned private candidate workflow
   and obtain separate native read-only attestation. Keep the
   existing strict `assert_form_storage_preserved` enabled
   throughout. Do not retry the old builder or repeat prior
   NO-EDIT/OLE/FRX diagnostics without genuinely changed method.
5. The separate Windows service/PIN trust root is another
   necessary operational security gate, but passing its abstract
   role tests **cannot clear** the Journal preservation blocker.

**Present disposition:** no currently approved method can produce
a safely Journal-complete V5 XLSM under the established strict OLE
contract. Maintain the existing private Ledger-only candidate
unchanged. No real Apply/Restore/Grouped Save or Journal install.
D01.1 and D08 remain OPEN; acceptance **8/72**, privacy and
operational acceptance both **NO**. This decision is a documented
execution plan, not an accepted implementation or promise of
Journal readiness.
