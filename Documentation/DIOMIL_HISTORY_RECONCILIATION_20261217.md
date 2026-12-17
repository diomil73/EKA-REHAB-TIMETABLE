# DIOMIL | Historical reconciliation and live continuation (17 Dec 2026)

> Scope: the operator-uploaded ChatGPT Markdown export (50 numbered conversation files, August–December 2026) and live repository inspection on the working branch. This is a navigational audit, **not** a claim of native operational acceptance or line-by-line human validation of every historical assertion. Historical checkpoints are evidence with dates, not instructions to repeat superseded work.

## Authority and direction

- Source of truth for current implementation: `work/afternoon-medical-scope-20261115`, not `main`, historical feature branches, or an earlier PowerShell transcript.
- Start at `Documentation/DIOMIL_MASTER_CONTINUITY_GUIDE.md`, especially chapter 4, and reconcile with the newest GitHub changes and `Documentation/DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`.
- Operator's central goal: a **working H10 demo** with all agreed core functions, eventually validated against separately authorized private current patient schedules. Synthetic tests establish code safety only; neither CI nor fictional workbooks count as clinical demo acceptance.
- Work autonomously through source-safe tasks and connected GitHub updates. Request operator input only for actual private-file/Windows Excel COM tests, clinical approvals, or genuinely needed decisions. Avoid repeated “OK?” turns and tests already green at the same exact SHA.
- Never commit identifiable patient data, private files, credentials, or patient-level evidence to public GitHub. Never alter original manual workbooks or protected production files merely for diagnosis.

## Chronological themes recovered from the export

| Period / exported conversations | Relevant design or implementation trajectory |
| --- | --- |
| Aug 2026 (001–002) | Adjacent quality-assurance and device-use analytics discussions; important project context but not a license to fold separate dashboards into the H10 daily-transaction acceptance. |
| Sep 2026 (003–004) | Excel/VBA rehabilitation timetable requirements: per-patient, per-day scheduling semantics; shared timeslots, absence/replacement handling, students, outpatient colours, workflow/UI, protected data and distinct permissions. |
| Oct 2026 (005–010) | Registration/navigation and weekly/daily mechanism regressions; preserve existing native workbook layout, formulas, VBA forms and links while repairing logic. |
| Nov 2026 (011–037) | H10 restoration, role/permission and PIN design, patient program grouped save, master schema, strict real-data provenance, and controlled native test gates. Historical green synthetic suites do not authorize real data import. |
| Dec 1–13 (038–049) | Cross-platform CI, shared-slot approvals, native adapters, schema and VBA diagnostics, restoration and rollback evidence, transition to a protected H10/V5 daily journal. |
| Dec 14–17 (050) | Four focused corrective changes accepted (36/36 tests at commit `22f22ea1`); replacement-level native rollback green, full-operation rollback and full journal lifecycle still pending; contract documented; native journal prefix and readback helpers added. |

The archive is an export of 50 conversations, not a proof that every tentative design idea was approved. For an exact requirement or earlier decision, reread its full original conversation and check later amendments before changing behavior.

## Operator-approved scope and role rules (historical requirements, not proof of implementation)

The 22 Nov operator's six allowed deferrals, in their original order, were: (1) UI polish; (2) exact colour polish; (3) patient/therapist statistics; (4) patient-progress and gender-related reporting visible to management; (5) specialty-specific field-edit separation; (6) patient medical-record linkage through the intranet. **All remaining core operations are expected to function in the demo.** Later discussions added security and permission integration requirements: always reconcile later explicit decisions and the acceptance registry rather than treating this list as the final security gate.

In the 2–3 Dec discussions: all users may print the views they are authorized to see; the commander/administrator can see patient progress and authorized management reports; the Superuser can see all sections, including patient and therapist statistics. Write permissions are narrower than view/print permissions. PIN change requires the old PIN, with Superuser PIN as the agreed authorized recovery override, not a bypass of role permission boundaries.

In September, daily timetable requirements include per-patient/per-day treatment ownership, therapist absences, patient absences, replacements that do not erase delivered therapy facts, and student capacity/priority rules. In October, outpatient patients must retain their agreed blue background, rather than inheriting inpatient yellow; this is a requirement to verify, not permission to cosmetically edit current native master sheets without tests.

## Verified technical checkpoints and boundaries

- `22f22ea184ba4c0781f95e5b407336a7ff5996ee`: operator reported 36/36 consolidated tests and push GREEN for four corrective changes; this is a source-test checkpoint.
- `6f39a56c9d381bfdf8901c51caf48c448f9e518e`: Journal/operation-level acceptance contract committed.
- `c0ad3a932de36ae01385b12a4873f3e135ba8b2e`: compare-before-stage native journal prefix guard.
- `417c1bc9`, `d7598718`: compatibility repair for older VBA patch tests without reinstating the obsolete renderer.
- `465e30ebb4e40f959f3b0d9bb3653726b78a8ebc`: compare complete journal history on a caller-supplied read-only reopened workbook; **the caller still must establish independent Excel reopen**.
- A later branch commit introduced evidence-bound staging but deliberately lacks trusted external attestation; the positive phase authorization boundary must therefore fail closed until an independently established trust root is available.
- `5d80fe274e7c494a042c37e8e09a44e887500a47` and `d97ff8cb899be0477b5abc785ed4e00cfdf28a25`: defensive handling and test for malformed evidence objects; check exact-SHA CI before declaring green.

### Still open: do not confuse source primitives with operational transaction

1. Obtain verified evidence for every durable transition: PREPARED, input+ledger, projections, operator decision when needed, replacements, archive, COMPLETE.
2. Make one outer operation responsible for saves, immutable snapshot and recovery ownership; nested adapters must not independently assert overall completion.
3. Prove an independent saved-bytes readback for all affected sheets and effects, including formulas, formats, suspensions, and the journal.
4. Inject faults at each phase, including delayed/incomplete operator decision, interruption/replay and no-replacement path; independently establish full rollback before a ROLLED_BACK claim.
5. Keep `DailyInputJournalApplyEnabled()` false and grouped Save disabled until corresponding native acceptance, permission and operator gates are satisfied.
6. Only after these gates, conduct separately authorized, non-destructive real H10 demo preparation with explicit private clinical identity/source approvals.

## Avoid recurring historical errors

- Do not use prior source hashes/line counts to overwrite a newer V5 module: identify its exact current source before patching.
- Do not recast current protected source or real patient records into a synthetic fixture for final operator demo.
- Do not interpret 'pytest green' as proof of native Excel COM/VBA persistence.
- Never silently replace an unsuccessful rollback with a success flag; preserve forensic artifacts and block further operation if independent restoration is not proven.
- Avoid new parallel handoff files as competing authorities. This reconciliation is subordinate to the central continuity guide and live code.

## Evidence classification

**Verified in live repository:** existence and contents of present Python journal primitives, working branch, documentation and referenced commit objects.

**Reported in conversation export:** operator's local PowerShell / native Excel outcomes. Treat those as dated operator evidence, not fresh local execution in this session.

**Not verified here:** native operation-level rollback, complete Journal lifecycle, real-data demo, live clinical operator acceptance.

**CI follow-up (17 Dec 2026):** Exact code/test commit `d97ff8cb899be0477b5abc785ed4e00cfdf28a25` completed GitHub Actions run `50135941995` with **4/4 SUCCESS**: Windows and Ubuntu full Python regression, plus both synthetic safety jobs. This confirms the malformed-phase-evidence regression at that commit, **not** native Excel/operation acceptance. Later documentation-only commits do not change these Python test files.

**Subsequent source checkpoints (17 Dec 2026):** `4fcea00928e7fb8f051983b9908f2d0f3832666f` completed CI run `50137604969`, **4/4 SUCCESS**, covering pre-save journal structural validation. `5033f1675c21f8e5c298011faa17522c3d7f5b42` completed CI run `50138056974`, **4/4 SUCCESS**, covering invalid candidate-operation rejection prior to mutation. Neither establishes native Journal lifecycle, operation-level rollback, or production Apply readiness.

## Next safe work

Check newest exact-commit CI; continue contract-based source tests and independent-verifier orchestration design without running production Apply. Update this audit or the central guide only when materially new evidence exists. Ask for local PC tests only when software-side work reaches a truly native or private-data boundary.
