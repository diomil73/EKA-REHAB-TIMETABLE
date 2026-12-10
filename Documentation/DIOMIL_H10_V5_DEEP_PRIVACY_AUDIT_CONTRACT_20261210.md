# DIOMIL H10 V5: deep private-package audit contract (source-only, 2026-12-10)

## Status and precedence

This document specifies the **next independent privacy gate** after the already-GREEN V5 selected-surface audit and intake preflight. It is an audit specification, not a passed test or permission to share a workbook. The **immediate PC gate remains the previously prepared read-only `diagnose_h10_v5_ledger_module_readonly.py`**. This privacy gate may be implemented source-only in parallel, but it must not be reported as executed against the operator's private V5 until the operator runs it locally.

Authoritative references:
- `DIOMIL_SESSION_START_HERE.md`, `DIOMIL_MASTER_CONTINUITY_GUIDE.md`, `DIOMIL_NEXT_SESSION_HANDOVER.md` (newest 2026-12-10 checkpoint prevails over stale historical instructions).
- `DIOMIL_DEMO_ACCEPTANCE_TRACKER_20261206.md`: D01.1 IN_PROGRESS, **8/72 accepted**.
- `DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md`: independent selected-surface audit GREEN; **PRIVACY_ACCEPTANCE=NO**, **OPERATIONAL_ACCEPTANCE=NO**.

## Threat model and coverage

An XLSM is an OPC/ZIP container, not just visible worksheets. Patient data may remain in formula caches, shared strings, hidden sheets, comments, notes, threaded comments, defined names, external link targets and cached data, pivot caches, chart series/caches, drawings and shape text, embedded/OLE objects, custom XML, document properties, connections, Power Query components, images or VBA strings. Absence of names in selected worksheet cell values is not proof of package-wide removal. Encryption, binary OLE/VBA payloads, and unsupported or malformed package members make full privacy approval **UNDETERMINED**, never GREEN.

The audit must distinguish (a) structural inventory and completeness, (b) validated negative findings in inspected text surfaces, (c) binary/opaque parts requiring an additional approved inspection method, and (d) operator/privacy-owner review. A text scan for previously known patient names cannot establish absence of other personal identifiers.

## Mandatory boundaries for the future tool

1. **Operator-PC only**: require an explicit existing `--workbook` path to the *private* V5 candidate under the operator's private directory, not the public repository. Reject missing file, symlinks/unsafe path traversal if applicable, unexpected extensions or an output path inside the public repository. Never read or upload the clinical H10 source as a comparison corpus.
2. **Read-only package access**: inspect XLSM ZIP members without saving or modifying the input. If native Excel COM inspection is separately needed, set `AutomationSecurity=3` and disable events before opening, use `ReadOnly=True`, and close with `SaveChanges=False`. Never invoke macros, Restore, Apply or Grouped Save.
3. **No raw clinical content in results**: console/log/JSON may report only predefined status codes, counts by surface class, opaque part identifiers that contain no private content, and digests. Never print patient names, cell values, snippets, formula text, VBA source, external-link targets, or XML content. Private evidence must stay outside GitHub; the public commit may contain only fictional fixtures, code and sanitized contract notes.
4. **Fail closed on unknowns**: reject corrupt ZIP/CRC, encrypted or inaccessible parts, duplicate normalized member names, unsafe member paths, invalid XML, unexpected relationships, unsupported binary personal-data surfaces, and incomplete traversal. No member may be silently skipped and counted as inspected. A scanner exception or incomplete inventory must never emit a privacy PASS.
5. **Explicit inventory categories**: worksheets (all visibility states), formulas and cached values, sharedStrings, charts and chart caches, drawings/shapes, comments and threaded comments, pivot tables/caches, defined names, external links/connections, custom XML, document properties, embedded/ActiveX/OLE parts, VBA project and other binary content, media and unknown parts. Detect relationship targets and package members, including orphans. Record category counts only.
6. **Independent authority**: scanner success establishes mechanical coverage for supported categories only. Full privacy acceptance requires a documented procedure for any opaque/binary or image contents and operator approval. Binary VBA/OLE *presence* is never privacy clearance. If complete coverage is not possible, return **REVIEW_REQUIRED** or **SAFETY_STOP** rather than a green privacy claim.
7. **Non-destructive output**: any optional report goes to a new non-existing private path, is sanitized, and may not overwrite earlier evidence. Verify input SHA-256 before/after. Never change the previously validated candidate to remediate a finding; prepare a separately named disposable revision under explicit scope.

## Suggested diagnostic state model

- `AUDIT_STATUS=SAFETY_STOP`: corrupt, unreadable, incomplete, unsafe or out-of-scope package.
- `AUDIT_STATUS=REVIEW_REQUIRED`: completed supported mechanical scan but opaque, binary or unsupported surfaces remain, or personal-data residues require private inspection.
- `AUDIT_STATUS=SCOPED_GREEN`: all enumerated supported text-based package surfaces inspected with no flagged residue, and a complete inventory produced. **Still set `PRIVACY_ACCEPTANCE=NO`** unless an explicitly separate, approved whole-package verification and privacy-owner acceptance is recorded.
- Never emit `PRIVACY_ACCEPTANCE=YES` solely from the scanner.

## Safe synthetic source tests before PC execution

- All expected package categories enumerated; all sheets including hidden/VeryHidden, relationship targets and orphaned parts represented.
- Synthetic fictional identifiers placed in sharedStrings, cached formula values, chart cache, comments, names, properties, drawing text, custom XML, and external-link text are detected without printing their bytes.
- Duplicate/unsafe ZIP paths, bad CRC, malformed XML, unknown/opaque parts, ZIP-bomb-like size or compression ratios, and unsupported containers reject or require review.
- A zero-finding synthetic workbook containing a VBA or OLE binary part must **not** become `PRIVACY_ACCEPTANCE=YES`.
- Tests demonstrate input byte/hash stability, no report overwrites, no patient-source path requirements, no macro execution, and no logs leaking synthetic identifiers.
- Source tests and CI may be GREEN while the private V5 remains **UNTESTED** for this gate.

## Dependency and order

1. **Current PC action**: synchronized read-only V5 modern A:L `modDailyChangeLedger` module identity diagnostic, no save. A mismatch stops the workflow; do not install or replace the module in place.
2. **Mobile-safe next implementation**: review existing V5 privacy tools, reuse their safe surfaces where possible, create an independent, fail-closed deep-package inventory/scanner with fictional synthetic tests. Do not invent a green result or repeat prior V5 build/preflight/native tests.
3. **Later PC action**: only after a source-only reviewed diagnostic is ready, run it once against the private V5 and review sanitized output plus opaque-surface exceptions privately.
4. **After both gates**: controlled, authorized Excel UI smoke only. No clinical writes and no Gate 2/Apply/Restore/Grouped Save.
5. Update the official guides and tracker only when new **verified evidence** changes acceptance. Current count stays **8/72**, D01.1 IN_PROGRESS, PRIVACY_ACCEPTANCE=NO, OPERATIONAL_ACCEPTANCE=NO.
