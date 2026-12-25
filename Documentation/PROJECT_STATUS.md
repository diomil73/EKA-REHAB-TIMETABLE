> **25/12/2026 — R04C αποδεκτή στο εικονικό pilot (8/8).** Σύμφωνα με την τοπική έξοδο PowerShell, κρατάμε το `DIOMIL_FUNCTIONAL_PILOT_856371116bce.xlsm` και όλα τα αποδεικτικά του. R04B `d232e4263961` ανέπαφη. Διακομιδή 23/11 και αναβολή μίας ΦΘ 24/11, ανεξάρτητες επαναφορές και προσομοίωση μετάβασης στην Τρίτη. Χωρίς Apply ή αποδοχή παραγωγής. Συνέχεια από R04C χωρίς επανάληψη, με διάκριση επαναφοράς κελιού και γραμμής και διαχείριση απουσίας ΦΘ.

> **25/12/2026 — R04B (PT_MOVE_2) αποδεκτή στο εικονικό pilot.** Σύμφωνα με την έξοδο PowerShell του χειριστή, διατηρούμε το `DIOMIL_FUNCTIONAL_PILOT_d232e4263961.xlsm` και τα αποδεικτικά του. Επιτυχία 4/4 μετά το άνοιγμα, A5=10:45 και A6=11:30, αποδεκτή R04 `cabacc5574e7` ανέπαφη. Χωρίς εφαρμογή ή αποδοχή παραγωγής. Επόμενο θέμα οι απουσίες, χωρίς επανάληψη R01–R04B.

> **25/12/2026 — R04 (PT_TEAM_1) αποδεκτή στο εξελισσόμενο ΕΙΚΟΝΙΚΟ pilot · νεότερο σημείο συνέχειας.** Βάση: `DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm`, release 4, parent `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Ο χειριστής ανέφερε από το PowerShell ότι το υπάρχον `-exercise-accepted.json` συμφωνεί με το manifest και το SHA-256 του αποθηκευμένου XLSM, με πέντε βήματα (23/11 TODAY → 24/11 TOMORROW → 24/11 REFRESH → 25/11 WED → 23/11 TODAY), DatedViews/Refresh/EmptyDay/ReturnToday/FictionalOnly=True, ProductionAcceptance=False. Το source receipt γράφεται μετά από verify_saved/verify_events. Η καταγραφή συμφιλιώνει το αναφερθέν τοπικό αποδεικτικό, όχι νέα native εκτέλεση ή ανεξάρτητη ανάγνωση των τοπικών αρχείων από το GitHub. Το `--inspect-r04` αφορά το παλαιό μικτό R04, όχι το διορθωμένο PT_TEAM_1· δεν επαναλαμβάνουμε τις R01–R04, δεν παρακάμπτουμε τους ελέγχους και διατηρούμε και τις δύο εκδόσεις, τα manifest/receipts και όλα τα traces. Δείτε την πλήρη έκθεση και τα όρια στο [DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md](DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md), ενότητα 25/12. **Επόμενο στάδιο (προτεινόμενη ονομασία R04B):** χρονολογημένη αλλαγή συγκεκριμένης ημέρας χωρίς αλλοίωση του εβδομαδιαίου προγράμματος, απουσίες/ακυρώσεις ασθενών, απουσία/επιστροφή ΦΘ, με επαλήθευση όλων των ειδικοτήτων στο date-effective MASTER. Μετά R05, ελεγχόμενες προτάσεις/αποφάσεις αναπληρώσεων, εξιτήρια, κλείσιμο ημέρας και στατιστικά. Δεν υλοποιήθηκε ακόμη R04B/R05. Apply/Grouped Save/production gates παραμένουν κλειστά, 8/72 κλινικής/πλήρους αποδοχής αμετάβλητο. Η παλαιότερη ένδειξη «εκκρεμεί R04» παρακάτω είναι ιστορική.

> **LIVE CHECKPOINT POINTER — 2026-12-01:** For the operator's latest grouped Patient Program native evidence and exact limits, read `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. This is newer than the historical opening summary below. Reconcile it with the live `DIOMIL_SESSION_START_HERE.md` before action. The operator PC was last confirmed at `b64777b34a67e12481a7eb1789bb4e0b32df4006`; current live branch/code/test heads have advanced, so do not assume local synchronization. Grouped Save remains disabled; no eight-case native acceptance or real-data demo is established.

# Project Status


## ΕΝΑΣ ΕΠΙΣΗΜΟΣ ΟΔΗΓΟΣ ΣΥΝΕΧΕΙΑΣ, 17/11/2026

**ΠΡΩΤΗ ΑΝΑΓΝΩΣΗ:** [DIOMIL_MASTER_CONTINUITY_GUIDE.md](DIOMIL_MASTER_CONTINUITY_GUIDE.md). Τέσσερα πλήρη κεφάλαια μέσα στο **ίδιο** αρχείο. Όταν ο χρήστης γράψει «βρες το αρχείο οδηγό» ή «ψάξε τα 4 αρχεία με οδηγίες», διάβασε αυτό, επιβεβαίωσε current branch HEAD και συνέχισε χωρίς να επαναλάβεις πράσινα τεστ ή τις σκαναρισμένες 106/764 προτάσεις. Baseline actual source 61 holds, **15** collisions (11+4), PatientIDs confirmed 0, F/U/V=5/19/0, separate outpatient + native real-data DEMO + operator acceptance PENDING. Green 2.031 tests/OS ≠ αποδεκτό real XLSM.


## 2026-11-17 — Real-data duplicate admission regression GREEN at 2,031 tests

Added two fictional-only tests covering the actual observed class of four duplicate speech-therapy suggestions with the same source-cell provenance, including the scenario where the review overlap sheet is empty. Existing safe admission and weekly projection reject both; no silent deduplication and no clinical patient data embedded. GitHub Actions [43971456352](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/43971456352) at SHA `6669489d28945808fcac38f288c8950e7fb55b40`: **2,031 passed Windows + 2,031 passed Ubuntu, all 4 jobs successful**. Private actual-source evidence is read-only; 0 confirmed PatientIDs, 61 holds, 11 cross-specialty overlaps + 4 same-source speech-therapy duplicates, F=5/U=19/V=0, noncanonical outpatient auxiliary sheet, actual native private DEMO and operator acceptance still pending.



## 2026-11-17 — Detailed slot collision audit expands the known review holds

Private actual-source read-only scan found **15** candidate same-patient/weekday/normalized-time conflicts in 764 weekly rows: **11 cross-specialty** groups and **4 duplicate LOGOTHERAPY rows from identical source-cell provenance**. The review `ΕΠΙΚΑΛΥΨΕΙΣ` worksheet contains 11 rows and does not reflect the four additional same-specialty duplicates. These four cannot be automatically deduplicated or imported twice. Existing production `validate_weekly_entry_consistency` is fail-closed on all same-patient/day/time overlaps; correction/approval belongs to a new private review process, not the original manual or live workbook. No native demo or clinical approval was conducted. See `REAL_SOURCE_UPLOADED_PAIR_READONLY_AUDIT_20261117.md`.



## 2026-11-17 — Real uploaded source pair inspected read-only; original files intact

The original real manual plus matching 12 Nov identity proposal were **actually uploaded and opened read-only**, superseding prior filename-only access blocker. The exact manual has a double space after ΠΡΟΓΡΑΜΜΑΤΑ and a space before the .xlsx extension; this accounts for Windows `MANUAL_NAME_MATCH=False`. Aggregate independent check: **106/106** identities point to original source rows, **764** weekly Mon-Fri proposals, no source provenance errors; however **0 explicit approved PatientIDs**, **33 merely proposed old IDs**, **61 held review entries**, **11 overlap proposals**, **5 F reclining rows**, **19 historic U afternoon rows**, **0 V**. The original auxiliary outpatient sheet has **10 populated rows but noncanonical headers**, therefore no independent outpatient admission. Both uploaded original file hashes were unchanged after reading. No real XLSM DEMO was generated.

Privacy-safe full evidence: `Documentation/REAL_SOURCE_UPLOADED_PAIR_READONLY_AUDIT_20261117.md`. All outstanding approvals, source freshness check, Windows native Excel/COM/readback, and operator end-to-end acceptance stay red. Source/synthetic CI status pertains to code; it cannot approve the real clinical data.


## 2026-11-17 — Actual-input location gate pending, not a Python code regression

Read actual operator logs: exact filename scan outside Git found 0 manual A:V workbooks and 1 PatientID suggestion XLSX. Correct safety stop, then subsequent individually pasted Python commands received blank `--programme`, emitting argparse exit 2 before source read. This does **not** invalidate the 2,029 green synthetic regressions or count as a real-data clinical check.

Updated `REAL_DATA_DEMO_OPERATOR_CLI_20261116.md` with one atomically guarded Windows file selection block that must choose both workbooks and hash-check read-only audits; local code is already present. Still pending: find actual manual, source currency, confirm proposal PatientIDs, F/U/V approvals, separate outpatient source, clean native XLSM shell, real COM build, daily UI and operator acceptance. Do not claim actual source scan or demo delivery.



## 2026-11-17 — native operator local checkout recovered (real-source audits still pending)

Operator's actual Windows PowerShell output confirms `git fetch origin` + safe `git merge --ff-only` on `work/afternoon-medical-scope-20261115`, local commit **3b47567**, formerly 155 commits behind; both `audit_real_manual_specials.py` and `audit_trial_source_alignment.py` are now present (`Test-Path=True`). Prior `python can't open file` errors were local checkout drift only; the stray PowerShell `else` error did not block fast-forward. GitHub Actions run 43965793601 on 3b47567 is GREEN.

**Next:** Read-only clinic-approved private local input discovery and source-level F/U/V plus source/review alignment audits. No actual patient records have been examined, no confirmed ID/clinical or separate outpatient native admission, no output XLSM, no operator five-day acceptance. The named original 10 Nov Excel is historical; the named 12 Nov `ΠΡΟΤΑΣΕΙΣ` review is not signed-off identity approval. Do not redo Git sync or imply the script-presence test is a real-data audit.


## 2026-11-16 — Real-source candidate filenames identified, actual bytes not yet admitted

- Named manual: `ΠΡΟΓΡΑΜΜΑΤΑ ΘΕΡΑΠΕΙΩΝ ΑΣΘΕΝΩΝ 10-11-26.xlsx` (10 Nov 2026, historical snapshot).
- Named patient-ID proposal: `DIOMIL_ΕΛΕΓΧΟΣ_ΤΑΥΤΟΤΗΤΩΝ_ΠΡΟΤΑΣΕΙΣ_20261112.xlsx` (12 Nov 2026, candidate suggestions, **not assumed approved**).
- The exact XLSX files were **not available** in the connected conversation, available Library spreadsheet listing or public GitHub repository during this check; only their names were confirmed. No actual patient rows, sheet schema, hashes, F/U/V counts or approval statuses were inspected, and no real native XLSM was created.
- Operator next action: local read-only special-field inventory and source/review provenance alignment in an approved PRIVATE Windows directory, using the exact filenames; then explicitly confirm PatientIDs and obtain current manual/independent outpatient sources. The existing code-level integration stays GREEN (2,029 Windows and Linux, run 43809955230), which does not establish operator/native acceptance.
- Do not use the historical 10/11 snapshot as the current service-week truth without checking freshness. Preserve the manual, baseline, existing MASTER rendering and frozen H2-H10.


## 2026-11-16 — Dual-source real-data DEMO code gate GREEN (operator gate pending)

- Working branch: `work/afternoon-medical-scope-20261115`; tested SHA `70e1b88f6e3289bbc79fe411d4724e327622ff7f`. [CI 43809724956](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/43809724956): 2,029 pytest passed on Windows, 2,029 on Linux; 4/4 green.
- Separate approved outpatient source projection, cross-source unique PatientID gate, private SHA, exact weekday view, original OUTPATIENT_SCHEDULE native writer/readback, and unified daily schedule comparison are now implemented at source/test level.
- CLI accepts `--outpatients` for private read-only verification and requires it for native `--build`. Real clinic files remain off Git checkout and off GitHub. Existing MASTER rendering and daily VBA are preserved.
- Current real-data DEMO status: **NOT CREATED/NOT DELIVERED**. F/U/V admissions unresolved; actual manual/review/clinical/outpatients/private clean XLSM unavailable here; no real native COM or operator acceptance.
- Next gate: authorized operator runs local read-only F/U/V and outpatient audits with a fresh manual and approved review; address all source holds; produce new unique native Windows XLSM, complete original manual vs all appointments comparison, native UI flows and Save/Close/Reopen/restore. No false partial demo.


## Directly verified real-data DEMO gate — 2026-11-16

- Latest GitHub branch checked: `work/afternoon-medical-scope-20261115`, HEAD `b276f7b430c42cf1df46d791a122bfd2606dcf8f` before this documentation-only checkpoint.
- Verified [GitHub Actions run 43806683353](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/43806683353): 2,021/2,021 Windows tests, 2,021/2,021 Linux tests, all four jobs successful. Source/synthetic verification only.
- Existing daily VBA MASTER time/day/provider rendering: preserve, no identified need to repair it. Separate native bulk-seed rendering must be verified independently.
- Private current manual/review/clinical approval/empty shell and approved outpatient source: not reachable from the connected environment; no real-data importer execution claimed.
- F/U/V source admission (30-minute reclining, legacy afternoon not auto-importable, morning pool) and full separate outpatient merging remain explicit gates.
- Finalized operational pilot with real patients, 1:1 weekday parity and Save/Close/Reopen: **NOT DELIVERED**.
- Next: run private read-only special audit and independent outpatient source audit; resolve source holds and identity approvals; prepare an empty native XLSM; execute isolated build in Windows Excel/COM; test original programme parity and all previously approved operator workflows.
- Protect immutability of baseline, actual manual and H2-H10 proof. Never publish patient-identifying source, output or logs to the public repo.


## 2026-11-16 — Executable private real-source DEMO preflight

**New executable interface:** `Python/tools/prepare_real_data_practice_demo.py` and `Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md`. Default operation is **read-only full real-source validation** for an authorized current A:V manual XLSX, confirmed review XLSX, entirely empty application-ready VBA XLSM and independently approved private `clinical_approvals.json`. Uses the strict production source alignment, all-patient approved ID check, original weekday/time/provider reconciliation, unresolved F/U/V stop gates, existing native shell checks and SHA-256 stability of the clinical-approval JSON. Every input must remain off Git checkout. No real patient name, ID, room, doctor, MRN, source path or clinical exception content is emitted to stdout/stderr on handled errors. `--build --output <PRIVATE_*_DEMO_*.xlsm>` is an *explicit* Windows + native Excel/COM, exclusive-new-file second step and repeats the same approval gates. **No real source file has been run; no real-data XLSM exists, and end-to-end practical acceptance is still pending.** Previous synthetic/H8 workbook results do not count as the operator's comparison. First actual action is an authorized private preflight with current manual and approved clinical review, not a random synthetic seed. Native failure or changed approvals after a native operation requires freezing the candidate, not treating it as accepted. See the dedicated operator CLI runbook for exact commands/JSON schema.

**Current blocker:** F/U/V and independently sourced outpatient bookings remain unavailable to the current *inpatient-only* A:V admission bridge. If occupied, the complete real-data source fails closed, never silently drops treatments. Do not alter frozen H2-H10 evidence. Update all living handoff/status/test and delivery documents again with actual source-specific counts and results **only after** the first private native execution, without publishing PII.

## ΝΕΟ ΚΡΙΤΗΡΙΟ ΑΠΟΔΟΧΗΣ 2026-11-16: REAL-DATA DEMO

**Milestone:** ιδιωτικό **real-data evaluation DEMO** σε αντιπαράθεση με το πραγματικό χειροκίνητο. Κατάσταση: **NOT DELIVERED / NATIVE USER ACCEPTANCE PENDING**. Συνθετικό workbook δεν ικανοποιεί την αποδοχή. Code-only CI: 1.960/1.960 Windows και Linux GREEN, run `43769366651`; δεν είναι αποδεικτικό Excel native. Blockers: ενημερωμένη πραγματική πηγή + εγκεκριμένο review/clinical fields, ανοιχτές F/U/V semantics, clean εφαρμογικό shell, native COM validation, end-to-end καθημερινές πράξεις και ενεργό MASTER, save/restore. Πρώτη κατεύθυνση: ιδιωτικό read-only source-to-DEMO reconciliation χωρίς προσωπικά δεδομένα στο repo. Κύριο live report: `Documentation/REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md`.

Last updated: 2026-11-15

## Entry point

New developers and new contexts start from `Documentation/ONBOARDING.md`. This file tracks milestone state, risks and immediate roadmap only.

Branch: `work/afternoon-medical-scope-20261115`.

## Current continuation — 2026-11-15

Active milestone: **H10 native VBA ownership reconciliation, followed by the sanitized write-surface audit and synthetic integration planning**.

The native VBA inventory is complete for three distinct H10 candidate projects: 67, 67 and 66 components. The fourth candidate is byte-identical to the 66-component candidate. All three source hashes remained unchanged and no workbook was modified. Thirty named application components have preliminary tracked-source ownership; 37 generic/worksheet document components remain unresolved. The next operator gate is focused auditor tests, full source regression, then the sanitized read-only write-surface audit for the three distinct candidates. Do not begin blanket protection changes or synthetic workbook construction until this reconciliation is complete.

Detailed continuation: `Documentation/CURRENT_HANDOFF.md`. Component map: `Documentation/H10_VBA_OWNERSHIP_AND_WRITE_SURFACE_MAP_20261115.md`.

## Historical stage snapshot — 2026-11-12

The following H7 protection status is retained as a historical snapshot from the previous status update, not as the active milestone.

The operational scheduling/reconstruction and H2-H7 history/statistics functional slices have substantial native green evidence. H7's integrated toolbar, RefreshAll, patient and therapist report surfaces, report modes and previous-screen navigation were manually accepted on frozen disposable BF. The remaining immediate issue is not report functionality: the later BH protection audit exposed a patient-report installer protection regression. The source correction is committed, but the 33-test gate and fresh BI native proof are still pending.

CREATE is native green. The application-style outpatient manager, recurring edit/conflict handling and therapist workload visibility are treated as operationally green based on the documented native evidence. The global multi-absence assignment optimizer remains open.

Restore correctness is closed green. Restore performance is deferred.

## Latest confirmed checkpoints

- full regression checkpoint: **699 passed, 19 warnings**
- package relationship normalization + OOXML projection gate: **59 passed in 6.85s**
- latest direct restore backend profile: **16.509s total**
- `build_master_projection`: **0.089s**
- V87-V92 authoritative restore/reconstruction lifecycle: **native green**
- per-row / selected / restore-all in-session restore correctness: **native green**
- previous combined outpatient recurring smoke build: **native green**, trusted source unchanged
- outpatient recurring CREATE: **native green**
- outpatient manager: **native visible and usable**
- duplicate-fix focused gate: **45 passed, 4 warnings in 4.98s**
- collision/workload focused gate: **33 passed, 5 warnings in 4.60s**
- latest native outpatient collision + valid reassignment + workload scenario: **user reported it appears correct**
- THERAPIST_DAILY presentation cleanup gate: **27 passed in 3.09s**

Python 3.14 `ZipFile.__del__` teardown warnings remain non-blocking technical debt.

## Closed: restart-safe authoritative daily state

Operational truth is reconstructable from:

`recurring/base + DAILY_INPUT + ACTIVE DAILY_REPLACEMENT_FACTS -> DailySessionState -> statistics/views`

Replacement facts preserve immutable lifecycle history. Restore correctness, reconstruction and daily statistics parity are native green.

## Closed: Excel ledger authoritative restore correctness

`DAILY_REPLACEMENT_FACTS` is authoritative. `DAILY_CHANGE_LEDGER` is only a projection/audit view.

Primary restore UX keeps the workbook open, runs Python hidden/blocking, protects rollback, imports verified state in-session and avoids visible console / close-reopen behavior.

## Outpatient recurring management + therapist workload UI

Current technical path supports recurring outpatient creation/edit, application-style management, conflict popup/guard, stable same-row identity, daily projection cleanup, workload badges and automatic refresh after outpatient changes.

### Therapist workload strip contract

The workload strip shows one badge per therapist in the form `Όνομα n/6`, where `n` is the number of occupied timeslots in the current operational day. It intentionally counts occupied timeslots, not patient lines, so a legitimate shared slot consumes one capacity unit.

Color thresholds for the normal 6-slot therapist capacity:

- **0-4 / 6: green**,
- **5 / 6: yellow/orange**,
- **6 / 6 or above: red**.

Normal users must not see raw sheet/grid/tab navigation, worksheet row numbers or `outpatient:<row>` IDs.

## Closed source gate: THERAPIST_DAILY presentation consistency

Outpatient text no longer relies on a special font color for identity. The presentation layer keeps outpatient text neutral black while robotic treatment retains orange precedence. The focused gate is green at **27 passed in 3.09s**.

This cleanup is presentation-only and does not alter recurring storage, daily truth, row identity or workload counts.

## H2-H7 history/statistics functional slice — functionally accepted; protection hardening active

The core historical truth and the first user-facing reporting slice are implemented and operator-confirmed on frozen disposable native workbooks:

- **H2 close-day history:** native Z proof; finalized snapshot, therapist/day rows and append-only day event.
- **H3 day amendment:** native AB proof; v1 preserved as SUPERSEDED, v2 CURRENT_FINAL, linked version chain and atomic validation/readback.
- **H4 therapist history:** native AQ proof; daily, weekly, monthly and overall reports, based on CURRENT_FINAL history.
- **H5 patient history:** native AX/AY proofs; first close and v1→v2 amendment with patient-session history.
- **H6 contextual day-save UX:** native AZ/BB proofs; one contextual Save Day action routes first close vs amendment and is exposed on MASTER.
- **H7 combined reporting UI:** native BF manually accepted; integrated RefreshAll + therapist statistics + patient statistics toolbar, report modes and direct previous-screen navigation.

These artifacts are evidence, not production workbooks. Preserve them frozen. The current H7 protection follow-up is NOT yet accepted: BG and BH are failed/frozen; BH protected the therapist report but exposed that the patient-report installer left PATIENT_HISTORY_REPORT unprotected. Source corrections are committed, but the combined **33-test** gate has not yet been operator-run. The next candidate is a fresh **BI from trusted AZ**, only after all 33 tests pass and Excel is closed. Then perform a complete read-only audit before any manual clicks.

See `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md` for the exact gate and artifact rules.

## Active: final worksheet edit-protection hardening

The accepted BF audit found 23 worksheets: 18 with `ProtectContents=False` and five protected. Four technical history sheets are already protected and veryHidden; PATIENT_HISTORY_REPORT is protected in BF; THERAPIST_HISTORY_REPORT was not. The targeted therapist and patient report installation gaps are being corrected first.

No broad worksheet protection has been implemented. The full embedded VBA write-surface inventory has not yet been supplied/reconciled, and the intended human-edit zones are not yet established for every sheet. Do not blanket-protect or lock workbook structure until dynamic sheet creation, sanctioned form writes, external COM writers, macros, rollback and error paths are classified.

The source-derived partial map is `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`. Its remaining read-only VBA inventory command and the exact 33-test / BI gate are in the H7 recovery packet.

## Open: replacement quality under multiple therapist absences

Replacement lifecycle correctness is green, but global assignment quality remains open.

Required global behavior:

- enter all known therapist absences first,
- solve all displaced patients together,
- maximize placements / minimize unresolved orphans,
- protect unique viable slots from flexible patients,
- prefer original time when higher-priority constraints permit,
- preserve ΦΘ/reclining proximity where feasible,
- avoid significant provider-load imbalance,
- respect patient absences and other treatments,
- add persistent pool/robotic operating-hour configuration,
- treat 13:00 as a weak soft preference to avoid,
- permit double-booking/over-capacity only through explicit last-resort user approval.

Canonical scarcity example: A can use 09:00/10:00/11:00, B only 09:00, so protect 09:00 for B when a complete feasible solution exists.

This must be addressed before replacements are considered complete.

## Deferred: restore performance

Current end-user restore duration in the low-to-mid 20-second range is accepted for this stage. Do not resume performance work unless there is a regression or final-polish phase.

## Immediate roadmap

1. Close the H7 report-protection regression: run the 33 focused tests, create fresh BI from AZ only if green, perform the persisted read-only audit, then manually verify both reports and toolbar.
2. Finish the read-only workbook-embedded VBA write-surface audit and reconcile it with the tracked Python/VBA map.
3. Define per-sheet protection policy and approved human input ranges; preserve controlled macro/backend writes, dynamic sheet creation, save/rollback and report buttons.
4. Implement and natively prove final worksheet protection on fresh disposable workbooks. This is a mandatory production-release gate.
5. Implement the global multi-therapist-absence replacement optimizer and persistent pool/robotic operating-hour configuration before calling replacement quality complete.
6. Reconcile the broader product roadmap against current code: patient 15-day progress/evaluation, patient/therapist search and profiles, doctor assignment/history, archive/reactivation flows, quick lists, intranet links, and portable pilot/exhibition packaging.
7. Complete integrated regression, release packaging, backup/versioning and second-machine pilot validation.

The H2-H7 history/statistics core is not waiting to be designed; it is implemented and functionally accepted. The active work is the H7 protection correction and then broader worksheet hardening. Restore performance remains deferred unless it regresses or final release polish requires it.

## Locked daily rules

1. recurring/base schedule,
2. cancellations/no-shows release slots,
3. therapist absences,
4. identify displaced/orphan sessions,
5. apply surviving ACTIVE replacements,
6. unresolved orphans resolve through valid placement or treatment suspension,
7. only then expose capacity to new patients.

Capacity is timeslot-based. Existing displaced patients precede new patients. MASTER and THERAPIST_DAILY must agree.

## Safety constraints

- baseline `.xlsm` is immutable,
- preview/smoke workflows use fresh copies,
- preserve VBA and source hash,
- keep write zones narrow,
- bulk restore validates the entire requested set before mutation,
- no production/staging `.xlsm` save with openpyxl,
- no manual Save in independent smoke scenarios,
- Windows tests use `python -m pytest`.

## Documentation discipline

`Documentation/ONBOARDING.md` is the single front door. Specialist files keep their own source-of-truth roles. Meaningful changes must update the relevant specialist document in the same cycle, and ONBOARDING when the project-wide mental model changes.


## Latest milestone update — 2026-11-04

- H7 patient/therapist history/statistics: **source GREEN and native manual acceptance confirmed** on disposable BF.
- Integrated toolbar includes retained RefreshAll, therapist statistics, patient statistics, with direct return navigation from both reports.
- BF independent read-only integrated audit passed; BF remains frozen smoke evidence, not production.
- Next active milestone: final worksheet edit-protection hardening, beginning with a read-only protection inventory. No new sheet protection has yet been applied.
- Exact status and resume path: `Documentation/CURRENT_HANDOFF.md` and `Documentation/CHECKPOINT_H7_BF_MANUAL_ACCEPTANCE_AND_PROTECTION_NEXT_2026-11-04.md`.


## Protection milestone update — 2026-11-04 (BG failed; retry gated)

- BF remains accepted, frozen native smoke evidence. AZ remains trusted source. Neither was modified.
- Full BF protection audit completed read-only: 23 sheets; 18 unprotected, five protected; workbook unchanged.
- Targeted therapist report protection was added because the blank visible report sheet was unprotected in BF.
- BG integrated preparation failed at therapist report installation with a drawing-object protection verification failure. BG is frozen failed evidence and must not be repaired, reused or overwritten.
- A stale source-inspection test was corrected to inspect the persisted-audit helper. COM protection call was changed to explicit positional arguments, and failure output now reports actual `ProtectContents` / `ProtectDrawingObjects` state. Installer also verifies each report button binding and all four technical history sheets remain veryHidden.
- Current focused suite: 15 tests, not yet rerun after the latest corrections. Next gate is documented in `Documentation/CURRENT_HANDOFF.md`: pull, run `Tests/test_therapist_history_ui.py`, expect 15 passed. Only then create a new BH from AZ. Freeze BH on any error.
- No broad protection has been applied to the other 17 unprotected sheets. Do not expand protection until this targeted report path is native-green and all manual edit zones are classified.


Recovery entry point for the failed BG / pending BH therapist-report protection work:
`Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md`.
It records frozen artifacts, commit trail, the exact 15-test gate, next BH command, and cross-session read order. BF remains accepted/frozen, AZ trusted/frozen, BG failed/frozen. Do not create BH until all 15 focused tests pass.


## 2026-11-04 — therapist report protection test gate GREEN

Operator confirmed the latest focused suite: `15 passed in 4.11s`. The native BH smoke is now authorized from trusted AZ. BF remains frozen accepted evidence; BG remains frozen failed evidence; AZ remains unchanged. Follow the exact safety-checked commands and audit expectations in `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md`. Do not proceed to manual use or broader worksheet protection until BH's read-only audit confirms the narrow protection delta.

## 2026-11-04 — BH failed; patient-report installer regression isolated

The new BH native workbook was created from trusted AZ after the therapist-only 15-test gate passed. Its read-only protection audit confirmed therapist report protection (`ProtectContents=True`, `ProtectDrawingObjects=False`) and all four technical history sheets protected/veryHidden, but exposed an unintended regression: `PATIENT_HISTORY_REPORT` was unprotected. The accepted BF baseline had this report protected.

Root cause confirmed from source: `install_patient_report_components()` calls `report.Unprotect()` and clears the sheet, but does not re-protect the blank report before returning. The patient installer audit did not check this persisted state. The report VBA renderer only restores protection after a render, so previous manual use in BF masked the gap.

Source changes now committed:
- `81a8615`: two regression tests for patient report installer-time and persisted protection.
- `0fd7435`: protect blank patient report with `Protect("", False, True, True)`; verify contents protected and drawing objects unprotected.
- `61ebf11`: persisted patient report protection check in patient installer audit.

Operator test result is pending. BH is frozen failed evidence; do not repair/reuse. BF accepted/frozen; AZ trusted/frozen; BG failed/frozen. Next gate is 33 focused tests across therapist UI, patient UI, integrated toolbar/order and previous-screen navigation. Only after green create fresh BI from AZ and run read-only audit. No manual testing or broader sheet protection before the audit passes.

## Authoritative latest update — H7 33-test gate GREEN; BI next (2026-11-04)

Operator confirmed the combined source gate: **33 passed in 4.13s**. Current test-file breakdown verified from source: therapist UI 15, patient UI 7, integrated toolbar/patient-order 8, previous-screen navigation 3.

The next authorized action is a fresh BI native smoke from trusted AZ, followed immediately by the complete read-only workbook protection audit. BI must not be manually used unless that audit passes. AZ and BF remain frozen; BG and BH remain frozen failed evidence. Exact commands and acceptance criteria are in `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md` and the final section of `Documentation/CURRENT_HANDOFF.md`.

This supersedes the older pending-test statement above. No broad worksheet protection is authorized yet.


## Latest operator evidence — BI integrated install and protection audit GREEN (2026-11-07)

The operator supplied the actual PowerShell output for fresh `Excel/previews/UNIFIED_PATIENT_HISTORY_H7_20261104_BI.xlsm`, built from trusted `UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm` after the `33 passed in 4.13s` gate. The output is chronological: an older BH audit is followed by the new BI build and audit; do not confuse the BH failure with the current BI result.

BI preparation reported:
- `H7 INTEGRATED COPY VERIFIED`
- `UNIFIED DAY SAVE UI INSTALL OK`; persisted VBA reopen verification OK
- `THERAPIST HISTORY UI INSTALL OK`
- `H7 PATIENT HISTORY UI INSTALL OK`; retained/styled RefreshAll and aligned two statistics buttons
- `Persisted VBA reopen verification: OK`
- `H7 INTEGRATED UI INSTALL OK`
- `Source unchanged; fresh destination installed`

The complete separate BI read-only audit reported:
- `ReadOnly: True`; `Worksheet count: 23`; `ProtectStructure: False`; `ProtectWindows: False`
- `PATIENT_HISTORY_REPORT`: Visible=-1, ProtectContents=True, ProtectDrawingObjects=False, ProtectScenarios=True
- `THERAPIST_HISTORY_REPORT`: Visible=-1, ProtectContents=True, ProtectDrawingObjects=False, ProtectScenarios=True
- `FINALIZED_DAY_SNAPSHOTS`, `THERAPIST_DAY_HISTORY`, `PATIENT_SESSION_HISTORY`, `DAY_HISTORY_EVENTS`: Visible=2 (veryHidden), ProtectContents=True, ProtectDrawingObjects=True
- The remaining 17 sheets preserve their expected unprotected baseline; no broad protection was attempted
- `Workbook unchanged: True`
- `WORKBOOK PROTECTION AUDIT COMPLETE`

**Disposition:** BI source gate + native install/persisted-state + read-only worksheet protection audit **GREEN**. The BH patient report regression is resolved at persisted worksheet-state level. This does NOT yet prove that the protected report buttons work when actually clicked, or that a report-mode refresh under protection succeeds. Native manual acceptance is the next and only current H7 step; BI is the accepted audit candidate, not yet overall H7 hardening completion.

### Next manual acceptance, BI only

Open the already-built BI in Excel, macros enabled. Verify the existing application/THERAPIST_DAILY toolbar and RefreshAll. From THERAPIST_DAILY open therapist statistics and check daily, weekly, monthly, overall and the previous-screen button back to THERAPIST_DAILY. Repeat for patient statistics. Confirm both protected reports remain read-only to manual cell edits, buttons remain clickable and four technical history sheets remain hidden. Use the normal report UI only; no production data edit, day-close, amendment or unrelated workflow in this smoke.

If any button/mode fails, stop immediately, record exact visible error, affected report/mode and workbook state; freeze BI as failed evidence, do not patch/retry on BI. If all pass, record the operator's actual manual results and freeze BI as green accepted evidence. Move next to the broad worksheet protection write-path classification; do not lock other 17 sheets until the full VBA inventory is reconciled.

Artifact ledger: AZ trusted/frozen; BF functionally accepted/frozen; BG and BH failed/frozen; BI install/audit GREEN, manual acceptance PENDING.

## 2026-11-07 — BI operator UX acceptance findings; H8 dashboards prioritized

BI had green 33-test source gate and native installation/protection audit, but manual operator review identified major **product-level** gaps, so BI is **not UX accepted** and full worksheet hardening is paused. Requests: RefreshAll at most one terminal success dialog or remove if unnecessary; patient full names; explicit finalized-history coverage and period labels; prominent therapist workload and actual recorded absences with safe provenance; patient participation percentages and denominator; overall and per-person legible charts. Existing therapist daily/weekly/monthly/overall aggregators are implemented and may agree with only one finalized day; existing planned/actual utilization exists in wide table; absence source needs investigation. See detailed requirements, source findings, tests and safety gates in `Documentation/H8_STATISTICS_DASHBOARD_OPERATOR_FEEDBACK_2026-11-07.md`. Continue source investigation and H8 development before any new native smoke or broad protection. BI preserved unchanged as UX-gap evidence.

## Source checkpoint — 2026-11-07 H8 implementation (native gate pending)

Operator requested implementation without further approval. Tracked source commits have now changed the patient TSV and VBA renderer to show registry names and `Συμμετοχή %` (performed/scheduled), with strict duplicate-ID rejection, safe unknown-name fallback and zero denominator as empty; both patient outcome and therapist planned/actual slot overview native charts have been added to report VBA with single named chart deletion/rebuild on mode switch. Therapist report explains its finalized-day coverage. Existing related tests have been aligned to the changed schema/layout, and a new `Tests/test_h8_patient_names_and_participation.py` covers these source contracts.

The source checkpoint and exact next PowerShell source-test gate are in `Documentation/H8_STATISTICS_DASHBOARD_OPERATOR_FEEDBACK_2026-11-07.md` (latest section). **No tests have been reported after this source edit and no native H8 workbook exists.** BI is frozen diagnostic evidence, not an installation target. Further requirements still open: RefreshAll subordinate dialog diagnosis/remediation, full patient/therapist per-person charts, absence source/provenance, multi-period tests and acceptance. Do not claim H8 complete or authorize general protection.

## Operator's authoritative native RefreshAll dialog audit (2026-11-07)

The operator ran `Tests/test_h8_refresh_dialog_audit.py`: **3 passed in 0.68s**. Then the read-only tool inspected frozen BI and reported `ReadOnly: True`, `Workbook unchanged: True`, `H8 REFRESH DIALOG AUDIT COMPLETE`. The exact candidate success dialogs:
- Module3:17 `RefreshAll`: `MsgBox "Όλα ενημερώθηκαν.", vbInformation` (the only desired terminal success).
- Module1:380 `RefreshTherapistDaily`: `MsgBox "Το THERAPIST_DAILY ανανεώθηκε.", vbInformation`.
- Module2:229 `RefreshTherapistAttendanceAndConflicts`: `MsgBox "THERAPIST_ATTENDANCE και CONFLICT_LOG ανανεώθηκαν.", vbInformation`.
- Module4:217 `BuildReplacementSuggestions_V4`: `MsgBox "Οι προτάσεις αναπλήρωσης v4 δημιουργήθηκαν.", vbInformation`.
- Module4:336 nested `AddReplacementButtonsV4`: `MsgBox "Κουμπιά που δημιουργήθηκαν: " & createdCount, vbInformation`.
- Module10:68 `RestoreReturnedTherapists`: `MsgBox "Ολοκληρώθηκε ο έλεγχος επαναφοράς.", vbInformation`.

All six expected operational refresh procedures and nested call candidates were found; these are **candidate sites**, not proof each one triggers in every execution. The remaining non-message delegates `ColorInfectiousInMaster` and `ColorReplacementMarks` were found. Frozen BI was not edited.

## Source-only RefreshAll remediation checkpoint

New commits:
- `8b1f148` `Python/tools/install_h8_single_message_refresh.py`: pure preflight exact contract validation of original six-call `Module3.RefreshAll`; adds a public scoped flag `EKA_SilentRefreshSuccess`, one terminal success, one error handler with Excel session state restoration; wraps the five exact delegate-success dialogs only while the total refresh is underway, preserving independent success messages and other `vbCritical` messages. Fails closed if VBA procedure text or exact dialog occurrences differ. Installs only into a fresh disposable destination, followed by read-only persisted VBA source equality verification.
- `b4828fd` `Tests/test_h8_single_message_refresh.py`: source contracts and fail-on-drift, duplicate messages and reinjection.
- `46cbd0e`, `6debc43` `Python/tools/prepare_h8_dashboard_smoke.py`: one-shot fresh XLSM builder using trusted AZ via the existing H7 installer chain and then the H8 refresh installer. Does not patch frozen BI.
- `c496c82` `Tests/test_h8_dashboard_smoke_builder.py`: sequencing / refuse-overwrite / freeze-on-failure tests.

**Important:** These code changes have NOT passed a new operator test gate. None has been run in native Excel yet, and the H8 workbook has NOT been created. The existing 52-pass gate occurred before these commits. Do not claim verified single-dialog UX or broader dashboard acceptance before a new source test and native smoke. No change to historical store, clinic data, or frozen files was made.

### Next source gate

With Excel fully closed, from repo root:

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

python -m pytest `
  Tests/test_h8_single_message_refresh.py `
  Tests/test_h8_dashboard_smoke_builder.py `
  Tests/test_h8_refresh_dialog_audit.py `
  Tests/test_h8_patient_names_and_participation.py `
  Tests/test_patient_history_ui_h7.py `
  Tests/test_patient_history_reports_h7.py `
  Tests/test_h7_patient_mode_switch_and_toolbar_fix.py `
  Tests/test_therapist_history_ui.py `
  Tests/test_h7_integrated_toolbar_and_patient_order.py `
  Tests/test_h7_history_previous_screen_navigation.py -q

if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 source regression tests failed" }
```

Only after this gate is green may a **fresh one-shot** candidate be created as `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BJ.xlsm` from frozen trusted `Excel/previews/UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm`, provided `BJ` does not already exist. The new builder is `python Python/tools/prepare_h8_dashboard_smoke.py --source ... --output ...`. After new build, repeat full independent `audit_workbook_protection.py`, `inspect_h7_integrated_ui.py`, and new `audit_h8_refresh_dialogs.py` (the latter lists lexical dialog candidates still present, intentionally under scoped flags). Freeze BJ on any failure; do not retry/patch an existing BJ. No manual interaction until audit passes. During native manual smoke, test RefreshAll **once** (six functions must execute), both reports across all four modes, names, KPI, aggregated and selected-person chart, mode switching, button placement, protection and return.

**Open H8 acceptance gaps**: final therapist absence provenance KPI and full longitudinal individual trend visualization remain to be built. First H8 chart release is still a trial, not full product acceptance. Full worksheet protection of the other 17 sheets remains unauthorized.

## Operator source gate GREEN — 2026-11-07; BJ native proof authorized

The operator confirmed the exact combined H8/H7 test command after the guarded RefreshAll installer and one-shot builder commits: **63 passed in 5.63s**. This supersedes the previous pending-test status for that source gate.

**Disposition:** H8 source regression gate GREEN. Authorize one fresh native candidate `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BJ.xlsm`, created only once from trusted frozen AZ using `Python/tools/prepare_h8_dashboard_smoke.py`. BI and earlier evidence remain untouched. This is **not** native VBA or chart success and not final H8 acceptance.

Exact one-shot PowerShell command (close Excel first):

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

$source = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm"
$output = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H8_20261107_BJ.xlsm"
if (!(Test-Path -LiteralPath $source)) { throw "SAFETY STOP: AZ source missing" }
if (Test-Path -LiteralPath $output) { throw "SAFETY STOP: BJ already exists; do not overwrite or reuse" }

python .\\Python\\tools\\prepare_h8_dashboard_smoke.py --source $source --output $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BJ build failed; freeze BJ and do not retry" }

python .\\Python\\tools\\audit_workbook_protection.py $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BJ protection audit failed; freeze BJ" }

python .\\Python\\tools\\inspect_h7_integrated_ui.py $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BJ integrated toolbar audit failed; freeze BJ" }
```

Expected native build: H7 copy and installation sequence verified; `H8 REFRESH ONE-MESSAGE INSTALL OK`, `Persisted VBA reopen verification: OK`, `H8 DASHBOARD PREPARATION OK`. Protection audit must report both patient and therapist report `ProtectContents=True`, `ProtectDrawingObjects=False`; all four technical history sheets protected/veryHidden; `ReadOnly=True` and `Workbook unchanged: True`. Toolbar audit should confirm canonical RefreshAll and two statistics buttons, no overlaps or missing macros. No manual button clicks or Save/Exit until the complete read-only output is reviewed.

If any step fails, do not re-run against the same BJ; report full terminal output. If BJ existed before this command, stop at the safety gate and preserve it. After audit GREEN, manually smoke test native charts, report modes and one terminal RefreshAll success only (failure messages retained). Charts and success-dialog behavior have **not** yet passed native proof.

Open H8 scope remains genuine therapist absence provenance, clinical denominator policy, and longitudinal individual trends, as well as broad worksheet protection. Do not conflate source green with delivery acceptance.

## 2026-11-07 — H8 BJ native creation and read-only audits GREEN; manual UX pending

Operator evidence confirms fresh BJ (`UNIFIED_PATIENT_HISTORY_H8_20261107_BJ.xlsm`) from frozen AZ was built successfully, including H7 integrated installation and H8 one-message RefreshAll install; persisted VBA reopen verification OK. Independent workbook protection audit: 23 sheets; both reports contents-protected/drawing objects unprotected; four history technical sheets protected+veryHidden; 17 baseline sheets still unprotected; `ReadOnly=True`, `Workbook unchanged=True`, audit complete. Independent integrated toolbar audit: canonical RefreshAll and both statistics buttons aligned and macros present, `H7 INTEGRATED AUDIT OK; workbook not changed`. Previous source gate was `63 passed in 5.63s`. **No actual manual chart or refresh-click result yet; do not mark H8 accepted or run broader sheet hardening.** BJ now authorized for one controlled manual smoke (reports, overview/selected-person charts, names, completion %, period switches/navigation, one RefreshAll click); freeze on any anomaly. See latest section of `Documentation/CURRENT_HANDOFF.md` for exact state, stops, and artifact ledger.

## 2026-11-07 — BJ manual acceptance GREEN; H8 visual refinement source staged

The operator explicitly reported **«όλα λειτουργούν»** after native manual checks of BJ `UNIFIED_PATIENT_HISTORY_H8_20261107_BJ.xlsm`. This is the affirmative operator result for the previously requested BJ report/chart/mode/navigation/RefreshAll smoke. Together with prior BJ native install/read-only protection/integrated UI audits, freeze **BJ as native manually accepted baseline**. Do not edit, overwrite or reinstall BJ. This acceptance applies to the BJ functionality that was actually tested; it does not mean future refinements or all outstanding analytics scope are finished.

The operator then specified a new follow-up slice:

- Daily/weekly/monthly/overall report buttons must show a clearly distinct **selected active mode** color.
- Therapist patient-count scale: **6 red, 5 orange, 3–4 yellow, 1–2 green**, and 0 neutral gray; other than daily, use average **distinct patients per finalized therapist-day** with clear non-integer thresholds (>=5.5 red, >=4.5 orange, >=2.5 yellow, >0 green). Do not confuse delivered sessions with distinct patients or occupied time slots. Report remains version-safe CURRENT_FINAL only.
- **Three compact same-row therapist panels**: actual patients/day on a 0–6 reference scale; scheduled-vs-completed treatment sessions; and therapist absences vs working days. All should be clearly visible near the top.
- Patient overview/selected-person chart should stay visible when scrolling to rows near the end of the long patient list.

Tracked source implementation since BJ acceptance:
- `c7ec124`: patient active-mode button colors (dark-blue selected, light inactive) and freeze top 22 rows so chart remains visible while patient table scrolls.
- `873e55e`, `26c4d6b`: therapist active-mode colors, 3 native compact dashboard panels in columns A:D / E:H / I:M, load traffic light, 0–6 reference axis, one named chart each, refresh without chart stacking, chart captions legible.
- `e18d020`: therapist TSV exporter now derives distinct delivered patient IDs per therapist/date from `read_current_patient_session_history_rows` (CURRENT_FINAL), protects against duplicate current-final session keys, calculates average across therapist finalized reported days; adds `UniquePatientsPerDay` column. This deliberately distinguishes unique patients from sessions and occupied slots.
- `55e6a84`, `685deed`: workbook renderer displays and traffic-colors `Ασθενείς/ημέρα` in column N and uses this derived KPI for the 0–6 first plot.
- `f4c8ade`, `bed39a2`, `e71c431`: aligned affected existing regression source tests with new 15-column TSV and sticky chart.
- `06061b1`, `17346ed`: new focused source tests for mode selection, sticky chart, 3-panel layout, distinct patient counts, failure safety.

**Important limitation:** The current finalized therapist/day workload schema does not persist authentic dated therapist absence/working-day facts. The append-only `DAY_HISTORY_EVENTS` currently enumerates only finalization/amendment event types, not daily staff attendance. The **third chart is deliberately an empty-data panel titled «Παρουσίες / απουσίες» with an explicit visible label «Μη διαθέσιμο ιστορικό απουσιών / εργασίμων»**. Never show missing data as 0 absences, never infer days absent from gaps in snapshots or from current editable `THERAPIST_ATTENDANCE`. Authentic absence days / expected-working-day history require a separate durable finalized source and agreed holiday/leave policy. Do not describe third panel as a populated quantitative chart until that source exists.

**Status:** BJ manually GREEN and frozen; new visual-refinement source changes committed but **NOT TESTED OR NATIVE INSTALLED**. New one-shot workbook must use a fresh suffix (e.g. BK) from trusted AZ using existing H8 builder; must not overwrite BJ. Broad worksheet protection remains unauthorized.

### Next source gate (Excel closed)

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

python -m pytest `
  Tests/test_h8_dashboard_visual_navigation.py `
  Tests/test_h8_unique_patient_workload.py `
  Tests/test_h8_single_message_refresh.py `
  Tests/test_h8_dashboard_smoke_builder.py `
  Tests/test_h8_refresh_dialog_audit.py `
  Tests/test_h8_patient_names_and_participation.py `
  Tests/test_patient_history_ui_h7.py `
  Tests/test_patient_history_reports_h7.py `
  Tests/test_h7_patient_mode_switch_and_toolbar_fix.py `
  Tests/test_therapist_history_ui.py `
  Tests/test_h7_integrated_toolbar_and_patient_order.py `
  Tests/test_h7_history_previous_screen_navigation.py -q

if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 visual-refinement source gate failed" }
```

If source gate fails, fix source/tests before building anything. On green, create one fresh BK from AZ via `Python/tools/prepare_h8_dashboard_smoke.py`, full read-only protection and H7 integrated UI audits before opening, then one native manual smoke of active-mode colors, chart placements/sticky scrolling, unique patient workload/color thresholds, selected person chart, report protection and RefreshAll. Freeze any failed BK without repeat/repair. Source tests do not prove VBA chart COM or Excel freeze-pane behavior.

## H8 visual source-test regression failure and fix — 2026-11-07 late evening

Operator ran the prescribed 12-file visual regression suite and reported **71 passed, 1 failed in 7.17s**. The failing assertion in `Tests/test_therapist_history_ui.py::test_therapist_report_has_idempotent_workload_chart_above_history_table` expected the old single-chart text `series.Values = Array(plannedSlots, actualSlots)`. That expression was intentionally replaced in H8: the first of three native charts now uses `series.Values = Array(loadPerDay)` based on unique patients/day and a traffic-light color, while the second uses `series.Values = Array(plannedSessions, actualSessions)`; the third is absence history explicitly unavailable. **No evidence of a runtime failure, source-code failure or native Excel failure from this assertion.** PowerShell subsequently threw the expected `SAFETY STOP: H8 visual tests failed`. This stop is required and prevents creating BK.

Source fix commit **`61c3c99`** updates only the stale test assertion to check both new chart payloads, color mapping and third panel removal contract; it does not change VBA or the frozen BJ.

**Current status:** FIX COMMITTED, **green rerun pending**. Do not claim 72 pass or build BK until a fresh operator gate succeeds.

Next, Excel closed, run:

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git pull failed" }

python -m pytest Tests/test_therapist_history_ui.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: therapist regression still failed" }

python -m pytest `
  Tests/test_h8_dashboard_visual_navigation.py `
  Tests/test_h8_unique_patient_workload.py `
  Tests/test_h8_single_message_refresh.py `
  Tests/test_h8_dashboard_smoke_builder.py `
  Tests/test_h8_refresh_dialog_audit.py `
  Tests/test_h8_patient_names_and_participation.py `
  Tests/test_patient_history_ui_h7.py `
  Tests/test_patient_history_reports_h7.py `
  Tests/test_h7_patient_mode_switch_and_toolbar_fix.py `
  Tests/test_therapist_history_ui.py `
  Tests/test_h7_integrated_toolbar_and_patient_order.py `
  Tests/test_h7_history_previous_screen_navigation.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 visual source regression still failed" }
```

If any failure persists, freeze the next native step and investigate the new traceback, without retrying or overwriting existing frozen XLSM. Only a green source gate authorizes fresh uniquely named BK native smoke and independent protection/integrated audits. Previous BJ manual pass remains valid and frozen.

## Operator H8 visual-regression source gate GREEN — 2026-11-07

The operator reran tests after commit `61c3c99` fixed the obsolete single-chart assertion:
- Focused `Tests/test_therapist_history_ui.py`: **17 passed in 2.76s**.
- Complete H8 visual/H7 12-file regression suite: **72 passed in 5.03s**.

This resolves the preceding **71 passed, 1 failed** source-only gate. The active-mode colors, CURRENT_FINAL distinct-patient/day color bands, therapist 3-panel renderer, sticky patient chart and earlier H8 source regressions now pass the specified tests. **This is source-test evidence, not native Excel behavior.** The old BJ remains frozen and manually accepted. No BK build result is reported yet.

**Authorized next native step:** from trusted frozen `Excel/previews/UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm` create exactly one fresh `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BK.xlsm` via `Python/tools/prepare_h8_dashboard_smoke.py` with Excel closed, refusal if BK already exists, no retries on any failed native install. After success: `audit_workbook_protection.py` and `inspect_h7_integrated_ui.py` read-only gates. If all green, operator tests four active-mode colors, 1–2 green / 3–4 yellow / 5 orange / 6+ red using distinct patient counts and period coverage, three side-by-side panels (absence panel must state unavailable, not invent zero), sticky patient overview when selecting final rows, selected-person charts, clickability/protection and one-message RefreshAll. If any check fails, freeze BK as diagnostic and report exact step/message. Do not overwrite AZ/BJ/BK or modify production. Authentic therapist working-days/absence metrics require a new durable source and are not silently inferred.

Exact next build with Excel closed:

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

$source = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm"
$output = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H8_20261107_BK.xlsm"
if (!(Test-Path -LiteralPath $source)) { throw "SAFETY STOP: AZ source missing" }
if (Test-Path -LiteralPath $output) { throw "SAFETY STOP: BK already exists; do not overwrite" }

python .\\Python\\tools\\prepare_h8_dashboard_smoke.py --source $source --output $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BK build failed. Freeze BK and do not retry" }

python .\\Python\\tools\\audit_workbook_protection.py $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BK protection audit failed. Freeze BK" }

python .\\Python\\tools\\inspect_h7_integrated_ui.py $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BK toolbar audit failed. Freeze BK" }
```

## Operator BK native build and audits GREEN — 2026-11-07

The operator pasted the full native PowerShell transcript for `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BK.xlsm`, fresh from trusted frozen AZ and after prior **17 passed / 72 passed** regression gates. The transcript was provided as an attachment when the UI did not display the preceding response.

Native one-shot installation all successful: `H7 INTEGRATED COPY VERIFIED`, `UNIFIED DAY SAVE UI INSTALL OK`, `THERAPIST HISTORY UI INSTALL OK`, `H7 PATIENT HISTORY UI INSTALL OK`, `H7 INTEGRATED UI INSTALL OK`, `H8 REFRESH ONE-MESSAGE INSTALL OK`, `H8 DASHBOARD PREPARATION OK`, and `Persisted VBA reopen verification: OK`. No source or frozen evidence was changed.

Independent read-only protection audit reports **23 worksheets**, both `PATIENT_HISTORY_REPORT` and `THERAPIST_HISTORY_REPORT` `ProtectContents=True`, `ProtectDrawingObjects=False`, `ProtectScenarios=True`; four finalized-history technical sheets `Visible=2` and fully protected; 17 baseline sheets remain unprotected (expected, general protection gate paused), `ReadOnly=True`, `Workbook unchanged: True`, `WORKBOOK PROTECTION AUDIT COMPLETE`.

Independent integration audit: `ReadOnly=True`, `MASTER SaveOperationalDay` present, canonical `RefreshAll` button left=170, top=563.6, caption `ΑΝΑΝΕΩΣΗ`; both statistics buttons at left=270 and 424 on same row, correct macro bindings, all four expected VBA modules present, both reports visible, technical history veryHidden; `H7 INTEGRATED AUDIT OK; workbook not changed`. No audit failure or `SAFETY STOP`.

**Disposition:** BK native creation/installation/persisted verification/protection/toolbar audits GREEN, **manual Excel functional UI acceptance pending**. BJ stays separately frozen and accepted. Do not re-run installer or overwrite BK.

Next authorized native manual test: open BK only with macros enabled, check selected-mode color across all four modes in both reports; patient overview remains visible while scrolling to bottom, individual selected-row graph; therapist three compact side-by-side panels, distinct-patient/day color thresholds (1–2 green, 3–4 yellow, 5 orange, 6+ red) on report samples, planned vs actually performed therapies; third absence panel must explicitly report missing historical attendance/working-day data, not falsely display zero; back navigation; protected report buttons still clickable; RefreshAll once and terminal message only. Do not finalize/amend day or change production. Stop and freeze BK diagnostic on any error/unexpected metric, save output/screenshot, no reinstall/retry. Missing therapist-absence historical source is a known incomplete functional requirement, not a failure of BK installation.

## 2026-11-07 — BK operator manual feedback and follow-up source fix

Operator reported BK **«κατά τα υπόλοιπα όλα δείχνουν σωστά»**, with two precise visual changes requested:
1. Patient charts (both overall and selected patient) must show exactly **Προγραμματισμένες, Πραγματοποιημένες, Απουσίες**. Prior version instead showed completed, absences, cancellations. Cancellations remain in the patient history table and denominator; they are not erased or confused with patient absences.
2. The therapist load chart title should not contain **«(0-6)»**. Keep the numeric axis scale and traffic-light thresholds unchanged; use **«Ασθενείς ανά ημέρα»**.

Changes committed after BK:
- `273396a`: patient VBA aggregates scheduled=TSV fields(5), performed=fields(6), absences=fields(7), and renders all three categories for the overview. Selected-row chart maps columns E/F/G to the same categories. Does not alter underlying history or cancellation data.
- `4ae2882`: therapist chart title `Ασθενείς ανά ημέρα`; actual scale remains.
- `fb85c82`, `bc6177c`: regression source contracts updated and two focused expectations added.

**Status**: BK native install/protection/navigation audits GREEN; operator manual feedback is *generally positive*, but BK does not satisfy the two revised visualization labels/data. Preserve BK as frozen manual feedback artifact and BJ as previously accepted frozen baseline. **No new source-test results since these changes**, no next native workbook built. Future real data may reveal the need for further adjustment. Third therapist attendance panel remains marked unavailable, until trustworthy working-day/absence history exists. Do not label it as populated.

Next, with Excel closed:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

python -m pytest `
  Tests/test_h8_dashboard_visual_navigation.py `
  Tests/test_h8_unique_patient_workload.py `
  Tests/test_h8_single_message_refresh.py `
  Tests/test_h8_dashboard_smoke_builder.py `
  Tests/test_h8_refresh_dialog_audit.py `
  Tests/test_h8_patient_names_and_participation.py `
  Tests/test_patient_history_ui_h7.py `
  Tests/test_patient_history_reports_h7.py `
  Tests/test_h7_patient_mode_switch_and_toolbar_fix.py `
  Tests/test_therapist_history_ui.py `
  Tests/test_h7_integrated_toolbar_and_patient_order.py `
  Tests/test_h7_history_previous_screen_navigation.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 patient visualization regression failed" }
```

Only if this gate passes, build one fresh new native preview with a previously unused suffix (e.g. `BL`) from immutable trusted AZ using the one-shot H8 builder. Run read-only protection and integrated UI audit on BL before manual functional use. On any failure freeze BL, do not reinstall or overwrite. Preserve all historic proofs.

## 2026-11-07 — operator source gate 74 GREEN; one-shot BL native smoke next

The operator reported **74 passed in 4.55s** from the 12-file H8/H7 regression gate run after commits `273396a` (patient charts now scheduled/performed/absences), `4ae2882` (therapist load title omits "(0-6)"), `fb85c82` and `bc6177c` (updated regression tests). Thus this specific source gate is GREEN, not native chart/UX proof.

Preserve frozen BJ (previously manually accepted) and BK (native audits and mostly positive UX feedback, two subsequent visual changes requested). Neither should be rebuilt, repaired, or overwritten.

Authorize exactly one new native preview **`Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BL.xlsm`**, from trusted frozen `Excel/previews/UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm` using `Python/tools/prepare_h8_dashboard_smoke.py`, with Excel fully closed. Stop if source missing or BL already exists. After one successful creation, independently audit with `audit_workbook_protection.py` and `inspect_h7_integrated_ui.py`, both read-only. On *any* failure, freeze BL and do not retry/reinstall it; no manual Excel interaction before audits green.

Expected native state mirrors BK: both report sheets contents-protected with drawing objects unlocked; all four finalized-history technical sheets protected and veryHidden; only existing 17 sheets remain outside broad protection; read-only reports and integrated toolbar present. Once native green, manually test patient chart triple values in both overall and selected patient, new therapist title with unchanged scale and color bands, active period buttons, 3 compact therapist panels with absence history explicitly unavailable, sticky patient chart while scrolling, navigation and one terminal RefreshAll success. Do not falsify working-day or absence metrics. Preserve clinical history and source of truth; mark BL manually accepted only on actual operator observation.

## Operator BL native creation and read-only audits GREEN — 2026-11-07

The operator provided full terminal output for `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BL.xlsm`, created from frozen trusted AZ after the prior **74 passed in 4.55s** H8 source regression gate. This is an authoritative native installer/audit result, not yet manual UX acceptance.

- Build: `H7 INTEGRATED COPY VERIFIED`, `UNIFIED DAY SAVE UI INSTALL OK`, `THERAPIST HISTORY UI INSTALL OK`, `H7 PATIENT HISTORY UI INSTALL OK`, `H7 INTEGRATED UI INSTALL OK`, `H8 REFRESH ONE-MESSAGE INSTALL OK`, `Persisted VBA reopen verification: OK`, and `H8 DASHBOARD PREPARATION OK`. Both old source/evidence and frozen BJ/BK remain untouched.
- Independent read-only worksheet protection audit: `ReadOnly: True`, `Worksheet count: 23`, `Workbook unchanged: True`, `WORKBOOK PROTECTION AUDIT COMPLETE`. Both `PATIENT_HISTORY_REPORT` and `THERAPIST_HISTORY_REPORT` are visible and `ProtectContents=True`, `ProtectDrawingObjects=False`, `ProtectScenarios=True`; four history sheets `FINALIZED_DAY_SNAPSHOTS`, `THERAPIST_DAY_HISTORY`, `PATIENT_SESSION_HISTORY`, and `DAY_HISTORY_EVENTS` are `Visible=2` (veryHidden), fully protected. The remaining 17 sheets continue at the prior unprotected baseline. Their audit `SAFETY FINDING` lines reflect the previously deferred general protection project, **not a newly failed H8 gate**.
- Independent integrated toolbar audit: `ReadOnly: True`, canonical `RefreshAll` caption `ΑΝΑΝΕΩΣΗ` on `THERAPIST_DAILY`, therapist/patient report buttons aligned, `Module3`, `modUnifiedDaySave`, `modTherapistHistoryReport`, `modPatientHistoryReport` present; reports visible and history sheets veryHidden; `H7 INTEGRATED AUDIT OK; workbook not changed`.

**Disposition:** BL native creation, persisted VBA verification, protection and toolbar audits GREEN. **Manual Excel testing is not yet reported**. BL must remain single-use, no installer retry, overwrite or repair. Open BL with macros enabled solely for controlled manual testing: patient overall and selected-patient chart shows `Προγραμματισμένες / Πραγματοποιημένες / Απουσίες`, therapist load chart title `Ασθενείς ανά ημέρα` without the text `(0-6)`, unchanged traffic scale and three compact panels (therapist absence/working-day panel intentionally says missing history), four active-mode colors, sticky patient chart with late-list rows, both report protections, navigation and one final `RefreshAll` message. Stop and freeze diagnostic on any failure, record exact symptom; no data/day close or production changes. BJ and BK remain frozen.

Current H8 unfinished clinical-data scope: real therapist-absence-to-working-day ratio requires durable provenance/leave/holiday facts. Source tests and no-history placeholder do not establish real absence measurements.

## 2026-11-08 — BL manual operator acceptance GREEN

The operator explicitly confirmed **«όλα καλά»** after being asked to manually verify `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BL.xlsm` in native Excel. This confirms the previously pending BL manual smoke, in addition to its earlier successful build/persisted VBA and independent read-only protection and integrated-toolbar audits, and the 74 passed in 4.55s source regression gate.

**Disposition: BL ACCEPTED for the tested H8 dashboard UI scope and FROZEN.** The accepted scope includes the new patient chart categories **Προγραμματισμένες / Πραγματοποιημένες / Απουσίες** in overview and selected-patient views, cleaned therapist chart title **Ασθενείς ανά ημέρα**, active period-button styling, sticky patient chart scrolling, side-by-side therapist panels, navigation, report protection and single terminal refresh success. This is the operator's concise acceptance, not an independently captured click-by-click replay; do not overstate deeper longitudinal data validation.

**Do not modify/rebuild/reinstall BL, BK or BJ.** Trusted AZ remains immutable. No new workbook or broad worksheet-protection roll-out is authorized by this acceptance alone. Any future change requires new suffix, source tests, fresh one-shot build, independent audits and operator acceptance.

**Open follow-up (not included in BL completion):** historical therapist presence/absence against valid working days remains unavailable from the current finalized therapist/day schema. Third chart intentionally identifies missing data instead of inventing zero absences. Future work must first design and persist authentic therapist-day availability/absence facts, working-day/holiday policies, reason provenance, correction/amendment behavior, and tests before drawing quantitative attendance ratios. Current reports should be revisited as more real finalized-day data accumulate; no new requirements have yet been confirmed.

## 2026-11-08 — H9 historical therapist attendance domain contract started

After operator accepted and froze H8 BL and agreed to continue, a read-only review confirmed that existing `THERAPIST_DAY_HISTORY`, `FINALIZED_DAY_SNAPSHOTS` and `DAY_HISTORY_EVENTS` do not store proven therapist presence/absence facts with valid expected-working-day denominators. The live `THERAPIST_ATTENDANCE` projection must not be treated as immutable history, and missing sessions are not equivalent to a staff absence.

New source-only commits:
- `0a77e13`: `Python/rehab_core/therapist_attendance_history.py` pure validated attendance facts and fail-closed summary requiring explicit verified calendar, presence/absence evidence, reason, source provenance and current-final snapshot link.
- `a0ac130`: seven focused pure-domain unit tests covering valid numerator/denominator, missing dates, superseded versions, duplicate days, missing provenance/reason, nonworking-day exclusion, no-data ratio.
- `f98ddad`: `Documentation/H9_THERAPIST_ATTENDANCE_HISTORY_CONTRACT.md` explains audited limitations, completion dependencies and the next source gate.

**Status:** contract committed but **NOT TESTED by operator**; no runtime Excel changes, no H9 installer, no new native preview. BL/BK/BJ and trusted AZ remain frozen/unchanged. Attendance chart still honestly shows missing data. Operator next:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_therapist_attendance_history_contract.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H9 attendance-domain source gate failed" }
```
Next implementation step only after source green and explicit business rules for scheduled working days, holiday and leave handling, provenance, versioned persistence and amendment. No H9 native workbook is authorized by the domain test alone.

## 2026-11-08 — H9 attendance contract source gate GREEN

Operator ran the first focused H9 pure-domain source gate after commit `a0ac130` and reported **7 passed in 0.98s**. This validates only the model/contract: explicit attendance and expected-working-date facts, provenance, absence reasons, duplicate and missing dates, superseded versions and nonworking-day safeguards.

**Current authorized next development:** Implement a strictly read-only workbook attendance history schema reader that rejects missing/malformed source data (never treats absent sheet as zero absences) and validates links against CURRENT_FINAL snapshot IDs. Do not modify Excel files or create a new H9 preview. Storage writes, actual roster-calendar provenance, holiday/leave policy and close-day integration remain separately gated. The accepted BL remains frozen. Next check must cover both the seven green contract tests and any new read-only-store tests, with no claim of native Excel proof.

## 2026-11-08 — H9 source-only read-only historical attendance layer, operator tests pending

Operator confirmed initial H9 domain gate **7 passed in 0.98s**. Continuing autonomously, added:
- `cb3c652`: read-only `Python/rehab_excel/therapist_attendance_history_store.py` for future version-linked `THERAPIST_ATTENDANCE_HISTORY` schema, with strict missing-source safety, CURRENT_FINAL selection, mandatory independent expected-working-date calendar, and no workbook writes.
- `11b392b`: six synthetic-workbook regression tests for source absence, immutable reads, superseded corrections, missing evidence, invalid source and duplicates.
- `c5b7d85`: expanded `Documentation/H9_THERAPIST_ATTENDANCE_HISTORY_CONTRACT.md`.

**Status:** New source files committed, **new six tests have not been executed by the operator**. Run:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_therapist_attendance_history_contract.py Tests/test_therapist_attendance_history_store.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H9 attendance history read-only gate failed" }
```
No H9 native Excel workbook, sheet writer, chart data, or generalized protection changes yet. The accepted BL stays frozen. If the gate fails, fix source and rerun; never patch a frozen workbook. If green, next task is explicit finalized working-day roster and attendance provenance/write-path design, with calendar/leave business rules, before any UI figures can be trusted.

## 2026-11-08 — H9 read-only gate GREEN, fresh H8 illustrative history generator staged

Operator confirmed **13 passed in 8.33s** for \`Tests/test_therapist_attendance_history_contract.py\` + \`Tests/test_therapist_attendance_history_store.py\`. This supersedes their previous pending gate. H9 domain/read-only source gate is GREEN, **not** real Excel attendance capture.

New request: populate the entirely synthetic/random-name Excel test environment with varied **multiweek historical data** for compelling end-to-end daily/weekly/monthly/overall chart tests, without modifying any accepted frozen Excel.

Commits:
- \`b415d25\`, \`7174b19\`: \`Python/tools/seed_h8_synthetic_history.py\`, deterministic synthetic history for 2026-09-21..2026-10-23 weekdays; existing patient/therapist IDs; internally consistent CURRENT_FINAL snapshots, per-session outcomes, therapist workload, append-only finalization events and H9 synthetic roster facts. Excel COM bulk write to fresh \`_DEMO_\` workbook, read-only reopen verification, stop-on-mismatch.
- \`41097f9\`: \`Python/tools/prepare_h8_synthetic_demo.py\` one-shot wrapper using existing H8 native installer then seed, output refusal/no retry.
- \`53ec37e\`: \`Tests/test_h8_synthetic_demo_history.py\`, source-only deterministic/multiperoid reconciliation, absence and identifier integrity and filename safety tests.
- \`8752118\`: \`Documentation/H8_SYNTHETIC_HISTORY_DEMO_PLAN.md\`, complete command procedures/contingencies and explicit demo-only data semantics.

**Current state:** Generator/source tests committed but **NOT YET EXECUTED**, and **no BM workbook created**. BL/BK/BJ/AZ untouched and frozen. Seeded H9 staff attendance is expressly illustrative; third H8 therapist graph remains an unavailable-source placeholder and is not quietly populated from a demo sheet.

The prescribed next source-only gate (Excel closed):
\`\`\`powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h8_synthetic_demo_history.py Tests/test_therapist_attendance_history_contract.py Tests/test_therapist_attendance_history_store.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Synthetic demo source tests failed" }
\`\`\`
After source GREEN only, create a **single** fresh \`Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BM.xlsm\` from trusted AZ using \`prepare_h8_synthetic_demo.py\`; do not rerun/reinstall/overwrite on any failure, freeze that output and pick a different unused suffix after code-level correction. Follow with read-only \`audit_workbook_protection.py\` and \`inspect_h7_integrated_ui.py\`, then manually test multi-period visualization. Complete operator recipe and expected 24-sheet audit in the specific plan. Do not infer native success from source tests.

## 2026-11-08 — synthetic multiweek history source gate GREEN

The operator ran the prescribed five-file synthetic-history/H9/H8 source regression gate after commits `b415d25`, `7174b19`, `41097f9`, `53ec37e`, and confirmed **30 passed in 3.70s**. Thus the deterministic cross-month fixture, in-memory history integrity checks, guarded builder and H9 pure/read-only contracts pass the requested source test selection. **This is not native Excel proof** and there has not yet been a native BM workbook build or chart/manual review.

**Authorize ONE fresh candidate:** `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BM.xlsm` based on trusted frozen `Excel/previews/UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm`, with all Excel windows closed. The one-shot `Python/tools/prepare_h8_synthetic_demo.py` builds existing H8 native UI then seeds synthetic CURRENT_FINAL days plus H9 demo attendance data. Never overwrite or retry on a failed BM, and never change AZ/BJ/BK/BL or production.

Native sequence:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

$source = ".\Excel\previews\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm"
$demo = ".\Excel\previews\UNIFIED_H8_DEMO_HISTORY_20261108_BM.xlsm"
if (!(Test-Path -LiteralPath $source)) { throw "SAFETY STOP: AZ source missing" }
if (Test-Path -LiteralPath $demo) { throw "SAFETY STOP: BM already exists; no overwrite" }

python .\Python\tools\prepare_h8_synthetic_demo.py --source $source --output $demo
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BM native seed failed; freeze BM and do not retry" }

python .\Python\tools\audit_workbook_protection.py $demo
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BM protection audit failed; freeze BM" }

python .\Python\tools\inspect_h7_integrated_ui.py $demo
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BM toolbar audit failed; freeze BM" }
```

Expected additional `THERAPIST_ATTENDANCE_HISTORY` demo technical sheet means 24 sheets, not BL's 23. The H8 third therapist absence/working-day chart is **not integrated**; its honest unavailable-state remains. For BM native build SUCCESS expect `H8 SYNTHETIC HISTORY SEED OK`, `Persisted current-final readback: OK`, `H8 SYNTHETIC DEMO PREPARATION OK`; if any check fails, freeze with full logs and do not repeat on same BM. Only once both independent read-only audits pass may operator open the demo and verify distinct periods and visual charts. The seed is DEMO ONLY and must never be transferred to production.

## 2026-11-08 — BM synthetic seed native SAFETY STOP (operator transcript)

The operator executed the one-shot BM build after the **30 passed in 3.70s** source gate. H8 native UI build completed successfully, but **synthetic history seed failed and BM is permanently frozen diagnostic evidence**:

```
SAFETY STOP: FinalizedDaySnapshotStoreError:
FINALIZED_DAY_SNAPSHOTS row 28: SnapshotId is blank
Freeze candidate; never repeat or repair seed in same XLSM.
SAFETY STOP: DemoPreparationError: Synthetic finalized history seed failed with exit 2.
```

The operator's subsequent, independent read-only audits still returned `WORKBOOK PROTECTION AUDIT COMPLETE` and `H7 INTEGRATED AUDIT OK; workbook not changed`. They reported 24 worksheets and protected/veryHidden technical sheets, including `THERAPIST_ATTENDANCE_HISTORY` and partially added synthetic records in `FINALIZED_DAY_SNAPSHOTS` through used row 28, `THERAPIST_DAY_HISTORY` through row 183, `PATIENT_SESSION_HISTORY` through row 683, `DAY_HISTORY_EVENTS` through row 29. **These audits do NOT establish semantic validity or native demo success.** `H8 SYNTHETIC HISTORY SEED OK` and persisted-history readback did not occur. The builder must not be rerun on BM; never use BM for manual chart acceptance or production. The exact cause of partial blank ID on row 28 is **not yet verified** (possible COM range write shape / last-row offset / malformed trailing row). Avoid attributing cause without read-only evidence.

To diagnose instead of blind patching, added `Python/tools/inspect_h8_synthetic_seed_failure.py` via `bc998660`: read-only openpyxl report of actual data-row counts, missing SnapshotId rows, last six snapshot rows, and SHA256 unchanged check. It never writes or repairs the workbook and accepts only `_DEMO_` filename.

**Next operator step with all Excel windows closed:**
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python .\Python\tools\inspect_h8_synthetic_seed_failure.py --workbook ".\Excel\previews\UNIFIED_H8_DEMO_HISTORY_20261108_BM.xlsm"
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BM read-only diagnosis failed" }
```
Report exact diagnostic output. Then fix and regression-test generator; build **fresh previously-unused BN** only after test gate green. AZ/BJ/BK/BL remain unchanged. No retry, repair, or overwrite of BM.

## 2026-11-08 — BM read-only diagnosis confirms malformed native COM matrix write; source fix staged

Operator ran `inspect_h8_synthetic_seed_failure.py` on frozen BM, with `Workbook unchanged: True`. Exact diagnostic:
- `FINALIZED_DAY_SNAPSHOTS`: max_row 28, nonempty_rows 3 (baseline only), row 28 all six displayed cells None, missing SnapshotId.
- `THERAPIST_DAY_HISTORY`: max_row 183, nonempty_rows 33, row 183 blank SnapshotId.
- `PATIENT_SESSION_HISTORY`: max_row 683, nonempty_rows 161, row 683 blank SnapshotId.
- `DAY_HISTORY_EVENTS`: max_row 29, nonempty_rows 4, row 29 blank EventId.
- `THERAPIST_ATTENDANCE_HISTORY`: max_row 151, nonempty_rows 1, row 151 first five cells None, **sixth cell contains DEMO-H8-20260921-V1**.

These observations demonstrate that the previous nested Python tuple-of-tuples `Range.Value` COM assignment *did not produce a rectangular table*, and apparently displaced a value into a bottom-right cell while expanding UsedRange. The exact COM marshaler internals are not independently proven, but the write method is demonstrably unsafe. BM remains permanently frozen and ineligible for chart smoke; a protection/toolbar audit succeeding earlier does not overrule this fatal data-integrity finding.

Source mitigation commits:
- `ddbec123`: `Python/tools/seed_h8_synthetic_history.py` now calls `write_rows_verified()` to write **each scalar via Cells(row,col).Value2**, with record-width and nonblank identity validation, and **every cell read back immediately** before Save. Deliberately favors correctness over bulk COM speed.
- `dc41a4a`: three regression tests: exact scalar-row/column placement, dropped COM write triggers fail-fast mismatch, blank snapshot ID rejected before write. These tests replace the earlier untested bulk-write optimization; do not re-enable bulk COM without explicit native proof.

**New source gate not yet run**, no BN created. With all Excel windows closed:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h8_synthetic_demo_history.py Tests/test_therapist_attendance_history_contract.py Tests/test_therapist_attendance_history_store.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: fixed demo source tests failed" }
```
Expect 33 passes if the original 30 and three new tests all pass. Only after GREEN build a **new unused BN**, e.g. `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BN.xlsm`, from trusted AZ using `prepare_h8_synthetic_demo.py` and independent protection + integrated UI audits; never reuse/overwrite BM and never mutate BL/BK/BJ/AZ. If any step fails, freeze BN and diagnose read-only. The eventual `H8 SYNTHETIC HISTORY SEED OK` must be backed by successful persisted readback, not just VBA/protection audit.

## 2026-11-08 — operator BM fix gate GREEN; pre-BN empty-COM safety enhancement

Operator reported **33 passed in 5.29s** on the five-file source regression gate after the BM scalar-COM-write mitigation, including its three new regression tests. This confirms the source gate, **not** native Excel seeding.

A final pre-native review identified one additional fail-closed mismatch: Excel `Range.Value2` can read an assigned empty string as `None`. Historical event/session rows include legitimate empty optional columns, and the earlier strict readback would incorrectly stop on the first such field. New commits:
- `3c71f01`: `write_rows_verified` permits only `None` or `""` for *explicitly expected blank optional fields*, while every nonblank value remains exactly verified after a scalar cell write.
- `d83e758`: one focused mock regression reproducing native Excel's empty-string-to-None readback behavior.

Because code changed after the **33-pass** report, do **not** infer the new test passes. **Run the source gate again before creating BN**:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h8_synthetic_demo_history.py Tests/test_therapist_attendance_history_contract.py Tests/test_therapist_attendance_history_store.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BN demo source gate failed" }
```
Expected **34 passed** if the 33 existing and one new case all pass. Only when GREEN, authorize **one fresh** `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BN.xlsm` from trusted AZ with `Python/tools/prepare_h8_synthetic_demo.py`, then independent `audit_workbook_protection.py` and `inspect_h7_integrated_ui.py`. If any step fails, freeze BN and diagnose read-only; do not retry/overwrite BN. BM remains permanently frozen malformed COM-write diagnostic; BL remains accepted H8. This enhancement is source-only, no workbook was changed.

## 2026-11-08 — corrected BN source gate GREEN (34/34)

The operator ran the five-file source regression gate after the Excel COM optional-empty-cell normalization fix `3c71f01` and regression `d83e758` and confirmed **34 passed in 5.02s**. The previously confirmed **33 passed in 5.29s** was on the earlier scalar-cell write/readback version. This new operator result clears the **source-only** BN generator gate, not native Excel persistence.

**Next authoritative one-shot native test** with all Excel instances closed: `git pull --ff-only origin work/history-statistics-rebuild`; build previously nonexisting `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BN.xlsm` from immutable `Excel/previews/UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm` using `Python/tools/prepare_h8_synthetic_demo.py --source ... --output ...`, then ONLY on success independently run read-only `Python/tools/audit_workbook_protection.py` and `Python/tools/inspect_h7_integrated_ui.py`. Reject output if already exists. If *any* stage fails stop, freeze BN and do not retry, reinstall or repair it. Diagnostic BM remains frozen (malformed native COM matrix write). BJ/BK/BL stay accepted/frozen. H9 production attendance capture and third H8 chart data integration remain unfinished; synthetic attendance data is illustrative only.

Expected native success lines: `H8 SYNTHETIC HISTORY SEED OK`, `Persisted current-final readback: OK`, `H8 SYNTHETIC DEMO PREPARATION OK`; 24 sheets (23 baseline + synthetic attendance history), both report sheets protected, five technical history sheets veryHidden/protected, `Workbook unchanged: True` in read-only protection audit, `H7 INTEGRATED AUDIT OK; workbook not changed`. Audits alone cannot override a failed seed. Only once both independent audits green may operator manually inspect BN synthetic daily/weekly/monthly/overall charts. No live clinical/production workbook changes.

## 2026-11-08 — repeated 34-pass source confirmation; BN native outcome still pending

Operator reported **34 passed in 3.14s** following the prior **34 passed in 5.02s** source gate. This is an additional green source regression run, **not evidence of native BN creation**. No `H8 SYNTHETIC HISTORY SEED OK`, `Persisted current-final readback: OK`, or independent BN native audits have been reported. Do not mark BN accepted or built.

Next action, once all Excel windows are closed: use previously authorized one-shot source AZ -> new nonexisting `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BN.xlsm` via `Python/tools/prepare_h8_synthetic_demo.py`, with strict `$LASTEXITCODE` checks; only if seed succeeds run `audit_workbook_protection.py` and `inspect_h7_integrated_ui.py`. Freeze BN on any error, no retry/overwrite. Source tests need not be rerun unless code changes. BM stays frozen failed diagnostic and BL stays accepted.

## 2026-11-08 — BN native seed SAFETY STOP, Excel date serial coercion; no native success

Operator provided an extended console transcript. Confirmed source tests `34 passed in 3.14s`, then one-shot fresh `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BN.xlsm` build. H8 VBA/UI installation succeeded, but native history seed **failed fast at the first synthetic service date**:

```
SAFETY STOP: DemoHistoryError:
FINALIZED_DAY_SNAPSHOTS: COM readback mismatch at row 4 col 2:
46286.0 != '2026-09-21'
Freeze candidate; never repeat or repair seed in same XLSM.
SAFETY STOP: DemoPreparationError: Synthetic finalized historyseed failed with exit 2.
```

Excel coerced ISO 2026-09-21 into native numeric date serial 46286.0 during `Value2` storage. The subsequent independent read-only audits still showed successful protection/toolbar state, but worksheet count **23**, original four history tables unchanged at pre-seed max rows (snapshot 3, therapist 33, patient 161, events 4), and `H7 INTEGRATED AUDIT OK`. No H9 attendance demo sheet. This explicitly proves the **native demo is NOT complete**; protection/toolbar audits cannot overrule fatal seed safety-stop. User rightly flagged the red failure output. **BN now frozen diagnostic**, just like BM; never retry or repair BN, and never open it as a demo. Trusted AZ and approved BJ/BK/BL unchanged.

Source-only remediation (native outcome still untested):
- `450588a`: in `write_rows_verified`, set each new string cell `NumberFormat = "@"` **before** writing ISO dates/times, snapshot IDs, codes, patient IDs, timestamps via scalar Excel COM `Value2`. This avoids native automatic numeric/date inference. Preserve true numeric fields.
- `fd6fe03`: regression for coercing `2026-09-21` into 46286.0 and for preserving zero-padded IDs as exact text.
- `6a7a32b`: Excel COM numeric Value2 often returns integer values as double (1.0 rather than 1). Compare expected numeric fields numerically while keeping string fields strict, and accept `None` only for expected empty optional fields.
- `4020f59`: regression for double numeric readback and for rejection of a coerced date serial when an ISO string is expected.

**New source gate pending**; no BO created. After `git pull --ff-only origin work/history-statistics-rebuild`, run:
```powershell
python -m pytest Tests/test_h8_synthetic_demo_history.py Tests/test_therapist_attendance_history_contract.py Tests/test_therapist_attendance_history_store.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BO regression source tests failed" }
```
Expected **38** if previous 34 tests plus four additional targeted regression tests pass. Do not infer the new tests passed. Only once green create a fresh previously absent `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm` from immutable AZ via the same guarded `prepare_h8_synthetic_demo.py`, then independent protection and toolbar audits, stopping and freezing BO on any error. BM/BN are never reused. No real production attendance integration/chart enabled. Record and prioritize the native seed result before any downstream read-only audit output.

## 2026-11-08 — BO corrected source gate GREEN (operator 38 passed in 5.11s)

Operator ran the exact five-file demo source suite after BN coercion fixes (`450588a`, `fd6fe03`, `6a7a32b`, `4020f59`) and confirmed **38 passed in 5.11s**. This verifies source-only regression coverage, including strict text formatting for ISO dates/identifiers, numeric COM double readback, and prevention of malformed BM-style matrix writes. **No BO native build has yet been reported; do not mark native success.**

**Authorize precisely one new candidate:** `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm` from immutable trusted `Excel/previews/UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm`, with all Excel windows closed. Fail if output already exists; build and seed only once via `Python/tools/prepare_h8_synthetic_demo.py`; **only after `H8 SYNTHETIC HISTORY SEED OK`, `Persisted current-final readback: OK` and `H8 SYNTHETIC DEMO PREPARATION OK`** run independent read-only protection and integrated UI audits. If any command fails freeze BO and do not retry, repair or overwrite. A successful VBA/protection/toolbar audit does not override missing seeded-history success. Expect 24 sheets if successful. Then operator manually verifies diverse time periods and charts in this disposable test-only workbook; synthetic H9 staff attendance remains not connected to third H8 graph.

Run from repository root:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
$source = ".\Excel\previews\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm"
$demo = ".\Excel\previews\UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm"
if (!(Test-Path -LiteralPath $source)) { throw "SAFETY STOP: AZ source missing" }
if (Test-Path -LiteralPath $demo) { throw "SAFETY STOP: BO exists; never overwrite" }
python .\Python\tools\prepare_h8_synthetic_demo.py --source $source --output $demo
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BO native seed failed. Freeze BO; no retry." }
python .\Python\tools\audit_workbook_protection.py $demo
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BO protection audit failed. Freeze BO." }
python .\Python\tools\inspect_h7_integrated_ui.py $demo
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BO toolbar audit failed. Freeze BO." }
```
Diagnostics on previously failed BN and BM are already recorded. Both remain frozen, and accepted BL/BK/BJ and AZ must remain untouched.

## 2026-11-08 — operator end-of-session BO preliminary positive

After the operator reported **38 passed in 5.11s** and received the guarded one-shot BO instructions, operator said **«δείχνει οκ. αλλά κλείνουμε...»** ("looks OK, but stopping"). Record this only as **informal preliminary positive feedback**, not complete native seed proof, independent audit success, or manual report/chart acceptance: no exact BO stdout, persisted-history readback, sheet count or audit log was supplied in this turn. Do **not** claim that BO passed any unreported native gate.

Session ends here. **Do not trigger extra workbook operations or ask user to run another command now.** When work resumes, request/review any already-generated BO build/read-only audit outputs (avoid rerunning or overwriting BO), then verify multi-period patient/therapist report behavior in existing BO if all native gates are actually green. If BO native seed had failed, freeze it immediately even if interface appears correct. Immutable AZ/BJ/BK/BL remain untouched; BM/BN remain frozen failed diagnostic evidence. H9 real staff attendance source/chart integration still unfinished.

## 2026-11-08 — resumed without operator OK; strict BO historical-data verifier staged

Operator resumed work and specifically instructed autonomous progress, requesting consultation only when a substantive choice is required. Previously BO was described as **«δείχνει οκ»** (preliminary user impression), but no exact native stdout or full chart acceptance was supplied. Do not promote BO to fully accepted solely from this.

Proactive source-level work completed:
- `51facf4`: new `Python/tools/verify_h8_synthetic_history.py` accepts only an existing `_DEMO_*.xlsm` workbook. It reads snapshot headers, patient-session history, therapist-day workload, H9 synthetic attendance, finalization events and current patient registry. Verifies September/October demo days, exactly six therapist and attendance facts per date, matching current-final snapshot keys, snapshot totals vs per-session outcomes, original/effective therapist workload counts, released/suspended/replacement totals, unique day session and patient IDs, valid registry IDs, no unresolved therapist absence, explicit synthetic staff absence vs delivered treatment, event/source provenance, and stable cohort. Asserts SHA256 unchanged in finally even if verification fails; prints `H8 SYNTHETIC HISTORY CROSS-SHEET VERIFICATION OK` only after all checks. Neither runs COM/Excel, installs VBA, seeds history nor touches the workbook.
- `0f41a5f`: new `Tests/test_h8_synthetic_history_verifier.py`, six tests based on synthetic openpyxl temporary workbooks, including successful unchanged verification, corrupted finalized counts, missing staff fact, wrong therapist delivered count, orphaned finalization event, and refusal of non-demo workbook.

**New tests not yet run.** Strict next local source gate:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h8_synthetic_history_verifier.py Tests/test_h8_synthetic_demo_history.py Tests/test_therapist_attendance_history_contract.py Tests/test_therapist_attendance_history_store.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BO verifier source gate failed" }
```
Expected **44** if earlier 38 and six new tests all pass. If this gate succeeds, run ONE **read-only** proof on existing `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm`:
```powershell
python .\Python\tools\verify_h8_synthetic_history.py --workbook ".\Excel\previews\UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm"
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BO synthetic history verification failed; do not modify BO" }
```
If read-only verification fails, inspect exact message before creating any new workbook; keep BO unchanged and do not rerun native seed. If green, complete already-built BO report/chart manual comparisons (daily/weekly/monthly/overall) and distinguish demo data from real attendance. Continue work autonomously without waiting for OK; native operator-only validation is necessary only when source is green. Legacy AZ/BJ/BK/BL immutable, BM/BN frozen failures.

## 2026-11-08 — BO strict read-only cross-sheet verification GREEN

Operator provided exact result from `Python/tools/verify_h8_synthetic_history.py` on BO:

```
H8 SYNTHETIC HISTORY CROSS-SHEET VERIFICATION OK
days: 25
patients: 522
therapist_days: 150
attendance_facts: 150
finalization_events: 25
Workbook unchanged: True
Source: SYNTHETIC DEMO ONLY, not real attendance history
```

**Meaning:** BO successfully passed the independent read-only semantic cross-sheet proof. Its synthetic CURRENT_FINAL snapshots, patient-session outcomes, therapist-day workload, demo staff attendance and finalized-event history reconcile, and the verification made no workbook changes. BO is **suitable for manual historical-report demonstration**, but this alone does not validate chart rendering/period selectors or a real staff-attendance capture feature. Previous operator feedback was informal `δείχνει οκ`; formal chart UI smoke still pending. Do not classify BO as fully end-to-end accepted yet.

The operator did **not** provide the six-file pytest count from the preceding source-only gate in this reply; do not invent `44 passed`. The independent BO verification green is authoritative only for its stated scope.

Next user-facing manual UI smoke on existing BO only (no rebuild/seed/reinstall):
1. Open BO with macros enabled and navigate to patient and therapist statistics.
2. Compare daily, weekly, monthly, overall periods; verify distinct charts/summary counts, patient scheduled/performed/absences, therapist varying workload and selection changes, buttons stable.
3. H8 therapist attendance third panel should still say no trustworthy historical absence/working-day KPI; the H9 attendance ledger is synthetic and **not wired to H8 third panel**.
4. On any discrepancy, report exact sheet, filter, selection, and symptoms without editing history or frozen files.
5. If all good, record BO as accepted **synthetic demo UI** while preserving BL as the established H8 reference, AZ immutable source, BM/BN frozen failed diagnostics.

No new native file or changes to BO authorized by this checkpoint.

## 2026-11-08 — H10 simplified therapist UI prototype, user wants to judge it visually

User requested a **visual trial first** before finalizing therapist workload/reporting semantics. They strongly prioritize a compact, immediately understandable manager-facing overview; complex clinical/operational distinctions should remain in source/audit history rather than crowd the main dashboard. The user also asked whether our project experience helps architect the broader rehab-center system: yes, the project has established consistent operational contracts, although local decisions and clinical workflows still need user expertise. **No new business-rule decision was requested yet**.

H10 source-only prototype commits:
- `c7d6d7d`: updates `Python/rehab_excel/therapist_history_report_vba.py` with a 22-row frozen header, matching the patient history's sticky chart surface; active row blue conditional-format highlighting keyed by hidden `P1`; new selected row macro and VBA event support; comparison bars for selected therapist vs same-period averages, with per-day patient mean weighted by reported days. Preserves H9 staff-attendance **unavailable** placeholder.
- `10a7796`: makes the table's three report-mode groups use plain-language `Απουσίες/αναβολές`, `Αναστολές θεραπείας`, and display `Ασθενείς/ημέρα` consistently. NOTE: Both historical cause counts are still retained in the detailed table in this **prototype** for transparency. Do not claim the underlying business-rule redesign or exact free-slot utilization model has been implemented; in particular, do not interpret existing "released" as verified final empty capacity.
- `61eee84`: `Python/tools/prepare_h10_therapist_simple_demo.py` is a guarded **one-shot native** BO -> previously nonexistent BP `_DEMO_.xlsm` copy that updates **only** the therapist report VBA module and its report worksheet selection-change handler, preserving BO's verified synthetic historical technical sheets and VBA. It refuses existing BP, wrong names or source, no overwrite. Native persisted reopen checks expected new VBA and report protection and keeps 5 historical technical sheets veryHidden/protected. It does not change seed/production histories or install H9 real attendance.
- `257fade` and `b680adf`: `Tests/test_h10_therapist_simple_demo.py` with six source regression tests: frozen panes to row 22, selection highlight, same-period benchmark arithmetic/labels, plain-language headers, BO/BP naming/overwrite guard, persisted VBA marker/event structure.

**Status:** These new H10 tests have NOT been run yet, BP has NOT been created. BO remains previously verified synthetic historical source (25 days, 522 patient sessions, 150 therapist-day rows, 150 synthetic attendance facts, 25 events), unchanged. Accepted BL and frozen AZ/BJ/BK plus failed BM/BN unchanged.

Before any BP native Excel operation, the user should run with Excel closed:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h10_therapist_simple_demo.py Tests/test_h8_synthetic_demo_history.py Tests/test_h8_synthetic_history_verifier.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H10 prototype source tests failed" }
```
No green claim is valid until operator reports results. If green, first **read-only** verify existing BO using `Python/tools/verify_h8_synthetic_history.py`; if green, run one-shot `prepare_h10_therapist_simple_demo.py --source Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm --output Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BP.xlsm`, with explicit absent-target check and STOP on error. Run read-only `verify_h8_synthetic_history.py` again on BP, plus independent native protection and toolbar audits. Do not retry on same BP after any failure; freeze and inspect. Manual compare BP's daily/weekly/monthly/overall charts, active row, benchmark comparison, and sticky panes. Explicitly preserve staff-attendance placeholder and clarify that patient-side reasons are a later independent improvement.

## 2026-11-08 — H10 source gate 37 passed; project-wide architectural intent clarified

Operator reported **37 passed in 12.25s** for the requested H10 / H8 synthetic and chart suite. The source gate is GREEN. **The H10 BP native installer has NOT been run or verified**; don't claim BP or its live charts accepted.

Operator corrected the framing: the question about accrued expertise refers to the **whole multi-component rehabilitation-center operational system**, not just therapist reports. Its interdependent scope includes recurring and daily therapy schedules, therapist/patient absences, automatic and manual replacements, conflicts, student placement management, review/confirmation, daily close/amendment, rollback/restore and durable historical/statistical reporting. Answer and future design must take the total architecture and interactions seriously, distinguish currently implemented/vetted behavior from intended/in-progress functionality, and favor manager-readable presentation with faithful operational semantics. The user authorizes ongoing autonomous progress without repetitive OK; ask only for substantive business decisions or hands-on native Excel verification.

**Next guarded native H10 demonstration**, only if BO still has previously verified cross-sheet history and BP does not exist: with Excel fully closed, `git pull --ff-only origin work/history-statistics-rebuild`, then `python Python/tools/verify_h8_synthetic_history.py --workbook Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm`; upon GREEN, `python Python/tools/prepare_h10_therapist_simple_demo.py --source Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm --output Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BP.xlsm`; upon native success, independently verify BP history, protection and H7 UI, then manually compare sticky charts, active row and period benchmarks. Stop/freeze BP on any failure, never retry/overwrite or patch frozen BO; no production changes. Current H10 UI is a visual prototype; no unproven free-slot KPI and no real attendance third chart.

## 2026-11-08 — BP H10 native COM SAFETY STOP; freeze BP, diagnose empty VBIDE module

Operator ran the one-shot H10 native BO -> BP installer and reported:
```
SAFETY STOP: com_error: (-2147352567, 'Παρουσιάστηκε εξαίρεση.',
(0, '', 'Invalid procedure call or argument',
'C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\1032\\VbLR6.chm',
1000005, -2147024809), None)
Freeze BP; do not retry, repair or overwrite candidate
```
**BP is failed and frozen.** Later commands in the pasted transcript (operator executed after failure rather than stopping) confirm read-only semantic history **25 days/522 patient sessions/150 therapist-day/150 synthetic attendance/25 events, Workbook unchanged=True**; protection audit **24 worksheets** and H7 integrated toolbar audit passed. These checks *do not* override native H10 installer failure and do not establish the new VBA event/rendering works. No native H10 acceptance; BO remains verified immutable source. No BP repair or reuse.

Source inspection identified a plausible error-5 origin: the installer called `CodeModule.Lines(1, CodeModule.CountOfLines)` on the previously empty worksheet VBA code module. In VBIDE, `Lines(1,0)` is invalid. The failed BP traceback lacked a stage, so this is a **hypothesis**, not a proven exclusive cause. We also added stage-specific error messages to reveal any other failing VBA operation.

New source-only remediation:
- `006b8c7` introduces `_safe_module_lines` that skips `Lines(1,0)`; new candidate is guarded **BQ**, not BP; adds native operation stage to failed install/read-only verify messages.
- `912ecb9` normalizes VBA newline differences for reliable persisted event inspection.
- `8d6ed61` restores exact `VBProject` Excel property spelling after a mechanical name replacement.
- `03ce8c7` updates BQ source tests and adds three tests for zero-line worksheet module, normal VBIDE Lines range and exact VBProject spelling.
- New H10 source tests **NOT yet run**. Prior H10 source gate 37 passed on previous pre-fix code, **not** on BQ patch.

Next source gate:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h10_therapist_simple_demo.py Tests/test_h8_synthetic_demo_history.py Tests/test_h8_synthetic_history_verifier.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BQ source gate failed" }
```
Expected **40** if former 37 tests + 3 new regressions all pass. If green, close all Excel, verify frozen BO (read-only), ensure `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BQ.xlsm` does not already exist, and build new BQ via `Python/tools/prepare_h10_therapist_simple_demo.py --source Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm --output Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BQ.xlsm`; only after `H10 THERAPIST SIMPLE DEMO INSTALL OK` check BQ read-only history, protection and toolbar. Freeze BQ on any failure; no retry. If all pass, manually smoke sticky chart pane (top 22 rows), selected blue row, period benchmark, unchanged synthetic history and third attendance placeholder.

Keep user direction: manager-readable simplified overview, preserve hidden source/audit nuance and do not invent a final empty-slot count from released/suspension counts.

## 2026-11-08 — BQ fatal native gate, frozen; BR staged

Operator's **BQ** fresh H10 native install failed at the newly instrumented stage:
```
SAFETY STOP: H10DemoError: BQ install failed at verify installed VBA and protected history sheets:
Therapist row-selection event not persisted
Freeze BQ; do not retry, repair or overwrite candidate
```
**Freeze BQ permanently**, alongside BP (earlier native error). This failed *before Save*, at an in-memory VBIDE event-code comparison; it is **not proof that the event was absent from Excel**, only that the verifier did not recognize the entire exact literal block. Do not use BQ to judge visual reports. The unchanged, independently verified BO remains the safe demonstration source; all accepted/frozen predecessors stay untouched.

Code inspection showed `_verify_native` compared the complete literal `EVENT_CODE` to `CodeModule.Lines()` (after normalizing CRLF only). VBIDE may normalize whitespace, spacing or code formatting, which makes raw-block equality overly brittle. Rather than disable verification, source commit `83f6842` replaces this with a strict ordered statement-by-statement contract: ignores indentation/case/repeated spaces and newline format while requiring one exact `Worksheet_SelectionChange` declaration, all safety guards and the expected body including `End Sub`. Includes mismatch line/count in failure report. Next new one-shot native file is **BR** only, not failed BQ. Source commits `1eeca69` and `86dccad` update destination safety regression and add four specific VBIDE event-contract tests (tolerated formatting, missing guard, duplicate event and absent event). Previous three zero-line VBA module regressions are retained. **Fresh source suite not yet run**. Prior source 37 and 40 reported? Only **37 passed** before BQ changes was user confirmed. Do not fabricate revised count.

Operator next gate with all Excel closed:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h10_therapist_simple_demo.py Tests/test_h8_synthetic_demo_history.py Tests/test_h8_synthetic_history_verifier.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BR source tests failed" }
```
If source gate GREEN, verify existing immutable `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm` in read-only mode and ensure BR does not yet exist. Then run `Python/tools/prepare_h10_therapist_simple_demo.py --source ...BO.xlsm --output Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BR.xlsm` **once**. If the new native event validation or any step fails, freeze BR, do not retry. Only after `H10 THERAPIST SIMPLE DEMO INSTALL OK`, independently audit BR history, workbook protection, and H7 toolbar before visual inspection. Do not derive true vacant slots by subtracting cancellations or suspensions; H9 real attendance chart remains placeholder.

User preference: autonomous forward progress without repetitive OK, but local Windows Excel operations must be done by operator; all fatal safety stops prevail over read-only audits.

## 2026-11-08 — BR H10 native installation GREEN, independent post-install gates pending

Operator reported exact fresh BR build stdout:
```
H10 THERAPIST SIMPLE DEMO INSTALL OK
Fresh BR only; BO and archived previews unchanged
Sticky therapist charts, selection highlight, period benchmarks installed
Synthetic data is demonstration only; no production attendance KPI
```
This is the **first confirmed native H10 installer success** after BP/BQ failures. Installer itself has saved the BR VBA modification and reopened it read-only to check code/worksheet protection; operator's output confirms only that scope. It does **not** establish independent post-install cross-sheet history preservation, full workbook protection/toolbar audits, or manual chart behavior. Never claim complete visual acceptance until the independent checks and hands-on smoke are green. BR path: `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BR.xlsm`, immutable source BO `Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm`. BP and BQ remain frozen failed candidates, no overwrite or retry.

Next strictly **read-only**, with all Excel windows closed:
```powershell
$br = ".\Excel\previews\UNIFIED_H10_DEMO_THERAPIST_20261108_BR.xlsm"
if (!(Test-Path -LiteralPath $br)) { throw "SAFETY STOP: BR missing" }
python .\Python\tools\verify_h8_synthetic_history.py --workbook $br
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BR cross-sheet history verification failed" }
python .\Python\tools\audit_workbook_protection.py $br
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BR protection audit failed" }
python .\Python\tools\inspect_h7_integrated_ui.py $br
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BR toolbar audit failed" }
```
Expected history 25 dates, 522 patient sessions, 150 therapist days, 150 synthetic attendance facts, 25 finalization events and `Workbook unchanged: True`. Protection audit should show 24 worksheets; audit may contain expected `SAFETY FINDING` for deliberately unprotected operational sheets: do not treat its final COMPLETE as blanket proof of all sheets protected. H7 integrated toolbar audit should end `H7 INTEGRATED AUDIT OK; workbook not changed`. If any independent audit fails, stop and freeze BR, no repairing it. If green, manually launch BR and examine therapist statistics daily/weekly/monthly/overall; frozen 22-row graph pane, selected-row blue highlight, same-period benchmark bar labels, and actual chart redraw. Staff-attendance third chart remains **unavailable**, not synthetic operational data. User requested clear manager-friendly presentation and reserves approval until they see live UI.

No further native edits or new candidate needed while awaiting read-only audits and visual smoke.

## 2026-11-08 — BR visual feedback: averages as lines, combined therapist statistics

Operator opened BR and reported generally working behavior, with two manager-facing requests: (1) mean comparisons MUST be **distinctive horizontal reference lines**, never extra column bars; prefer a hue absent from red/yellow/orange/green workload colors; (2) wants an easily visible statistic for **all therapists combined**, distinct from `Συνολικά` which aggregates the full historical period *per therapist*. No complete chart visual acceptance claimed.

H10 source-only revisions:
- `e0da523`: each therapist bar chart now overlays purple (RGB 112,48,160) mean references using Excel combo chart `xlLine` series on the original categories, with zero marker and dashed lines; first patient/day chart has one horizontal benchmark, second chart has separate planned/actual horizontal benchmarks with differing dash styles. Removes mean columns; actual therapist values remain column bars, third attendance panel remains an explicit unavailable-source placeholder.
- `4a03e61`: concise `ΟΛΟΙ ΟΙ ΘΕΡΑΠΕΥΤΕΣ | Προγραμματισμένες: N | Πραγματοποιημένες: N` line on report row 20. The values sum current selected same-period cohort; without a selected therapist, sums the currently visible mode's reporting rows. `Συνολικά` still means the full available time span **per therapist**; in overall mode, combined line is a whole-team all-history total. No unproven `vacant slots` count is shown, and therapist percentage rates are not added as though additive.
- `89bf31e`: one-shot installer `Python/tools/prepare_h10_therapist_simple_demo.py` now strictly accepts a previously absent **BS** `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BS.xlsm` from verified BO (not accepted BR), and adds new line markers to native persisted VBA validation.
- `c5321ca`/`685e3d8`: corresponding regressions for chart benchmarks as line series, strict BS output guard, simple combined dept totals.

**SOURCE TESTS NOT YET RUN** on this revision. Native **BS NOT CREATED**. BR remains operator-tested reference; do not overwrite it. BO verified immutable source; BP/BQ failures frozen. Stage tests:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_h10_therapist_simple_demo.py Tests/test_h8_synthetic_demo_history.py Tests/test_h8_synthetic_history_verifier.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BS source gate failed" }
```
Then with Excel closed confirm BS absent, read-only history verify BO, one-shot native BS from BO using `prepare_h10_therapist_simple_demo.py --source ...BO.xlsm --output ...BS.xlsm`. On **native success only** independently verify BS cross-sheet history/protection/H7 toolbar, and manually inspect actual mean horizontal lines plus department summary across daily/weekly/monthly/overall and selected therapist. On any fatal stop freeze BS, no retry or overwrite. Distinguish source/new VBA from proven native chart behavior.

**Product scope**: The prototype's new combined line is a brief same-period total, not yet a full department dashboard with unique patient counts, date breakdown and department utilization policies. Do not invent denominator or imply that group distinct patients = sum of individual patient counts. Manager-friendly output should remain uncomplicated.

## 2026-11-08 — BS native H10 simplified average-line UI install GREEN, read-only audits pending

Operator confirmed exact one-shot native install output for `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BS.xlsm`:
```
H10 THERAPIST SIMPLE DEMO INSTALL OK
Fresh BS only; BO and archived previews unchanged
Sticky therapist charts, selection highlight, period benchmarks installed
Synthetic data is demonstration only; no production attendance KPI
```
Installer completed native save and independently reopened persisted VBA for read-only verification, and reports BO/archived previews unchanged. This is positive **native installation proof**, NOT independent history/protection/toolbar audit nor chart visual acceptance. BS includes source revisions `e0da523` (purple horizontal reference series), `4a03e61` (simple all-therapists planned/delivered same-period total) and BQ/BR preexisting sticky-chart/selection highlights. Charts have not yet been visibly verified in native Excel. Do not claim line reference visually approved until manual smoke. H9 real attendance remains unconnected to third chart. BO immutable verified synthetic base; BR prior visually inspected, BP/BQ frozen failed.

Next operator-only **read-only gates** with Excel closed:
```powershell
$bs = ".\Excel\previews\UNIFIED_H10_DEMO_THERAPIST_20261108_BS.xlsm"
if (!(Test-Path -LiteralPath $bs)) { throw "SAFETY STOP: BS missing" }
python .\Python\tools\verify_h8_synthetic_history.py --workbook $bs
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BS history verification failed; freeze BS" }
python .\Python\tools\audit_workbook_protection.py $bs
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BS protection audit failed; freeze BS" }
python .\Python\tools\inspect_h7_integrated_ui.py $bs
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BS integrated UI audit failed; freeze BS" }
```
History expected: 25 days, 522 patient sessions, 150 therapist-day rows, 150 synthetic attendance facts, 25 finalization events; unchanged SHA256. Audit expected 24 sheets and H7 integrated toolbar OK; expected preexisting safety findings on deliberately unprotected operational sheets are diagnostic and not total audit failure. Stop on any error. After all pass, operator opens **only BS** and checks monthly/weekly/overall/daily: purple horizontal mean lines (not bars), selected-row highlight, chart fixed when scrolling, and all-therapists plain total. User decides whether design is understandable; do not pre-approve visual layout. Keep overall-mode per-therapist historical table distinct from the combined department KPI. No rerun installer, no overwrite.

## 2026-11-08 — BS independent H7 integrated toolbar audit GREEN

Operator supplied final output from `Python/tools/inspect_h7_integrated_ui.py` for `UNIFIED_H10_DEMO_THERAPIST_20261108_BS.xlsm`: `ReadOnly: True`, MASTER SaveOperationalDay and exit placement verified; THERAPIST_DAILY RefreshAll and both therapist/patient history navigation buttons present; VBA `Module3`, `modUnifiedDaySave`, `modTherapistHistoryReport`, and `modPatientHistoryReport` present; both report sheets visible and history technical sheets all veryHidden; ends `H7 INTEGRATED AUDIT OK; workbook not changed`. This independent **toolbar/UI structural audit is GREEN**. Operator also quoted `SAFETY FINDING` on `_PY_LISTS` and `DAILY_INPUT` during workbook protection audit, which is a diagnostic finding (non-protected operational sheets) and not by itself a failed exit gate. No `WORKBOOK PROTECTION AUDIT COMPLETE` nor `H8 SYNTHETIC HISTORY CROSS-SHEET VERIFICATION OK` from the BS post-install run has been provided in this particular exchange; do not invent their pass. H10 purple mean line rendering and combined-department display still require operator visual approval. No new build, no overwrite of BS or frozen BO.

## 2026-11-08 — BS full protection and H7 UI read-only audit log independently GREEN

Operator supplied full 365-line console attachment for `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BS.xlsm`. Confirmed `WORKBOOK PROTECTION READ-ONLY AUDIT` with `ReadOnly: True`, **Worksheet count: 24**, protected + veryHidden FINALIZED_DAY_SNAPSHOTS, THERAPIST_DAY_HISTORY, PATIENT_SESSION_HISTORY, DAY_HISTORY_EVENTS, THERAPIST_ATTENDANCE_HISTORY; both report sheets protected; unchanged hash `Workbook unchanged: True`; ends `WORKBOOK PROTECTION AUDIT COMPLETE`. Existing operational and helper sheets including `_PY_LISTS`, `DAILY_INPUT`, `PATIENT_PLANNER`, `MASTER_SCHEDULE` have `ProtectContents=False` and receive `SAFETY FINDING` diagnostic lines: this is **not** evidence that protection was newly disabled, nor a failed exit gate. Avoid claiming every sheet protected.

Same supplied log confirms independent H7 integrated UI audit on BS: ReadOnly=True; MASTER save and exit, THERAPIST_DAILY RefreshAll, therapist/patient report navigation; Module3/modUnifiedDaySave/modTherapistHistoryReport/modPatientHistoryReport present; technical sheets all veryHidden; ends `H7 INTEGRATED AUDIT OK; workbook not changed`.

Thus BS **native installer + standalone protection audit + integrated toolbar audit GREEN**. The provided attachment does NOT include separate `H8 SYNTHETIC HISTORY CROSS-SHEET VERIFICATION OK` command/result for BS; do not infer complete history semantic audit from 24-sheet presence. Its **visual acceptance** (purple horizontal means and combined therapist planned/delivered totals across modes) also remains pending. No repairs/reinstalls on BS; keep BO immutable. Next observe actual BS visual smoke; if source-history confirmation needed, invoke existing read-only verifier once with closed Excel. No reason to create another candidate solely from these logs.

## 2026-11-08 — End-of-session BT prototype: completion percentage + minimal mean markers

User confirmed final manager-facing refinement and asked to finish coding and stop for the day.

**Requested exact behavior:** department summary `ΟΛΟΙ ΟΙ ΘΕΡΑΠΕΥΤΕΣ | Προγραμματισμένες: 434 | Πραγματοποιημένες: 359 | Υλοποίηση: 82,7%` (computed from full counts, not average of therapist percentages; 1 decimal). Mean in therapist bar charts must NOT appear as separate bars, thick dashed chart lines or full-width series. Draw a **thin, solid, short horizontal reference marker** centered on each relevant bar, slightly exceeding its width to left/right. Default RED `RGB(225,0,30)`; on a RED patient-load bar specifically, change marker to fluorescent GREEN `RGB(57,255,20)`. Keep third attendance graph unavailable and do not change source/audit histories.

Source-only edits applied:
- `ed56ccd` changes `Python/rehab_excel/therapist_history_report_vba.py`: new `AddTherapistMeanMarker` uses a `Chart.Shapes.AddLine` anchored to inside plot coordinates with one horizontal line per respective category; solid, 1.25 pt, half-width 0.28 category slot, dynamically positioned at numeric mean y-value. Patient-load marker red normally and fluorescent-green if bar uses red traffic color; planned and completed treatment markers red. Removes formerly separate `xlLine` series. Department summary adds calculated one-decimal `Υλοποίηση` percentage (zero planned yields em dash placeholder, avoids division by zero).
- `38ebeed` reserves **fresh BT** only in `Python/tools/prepare_h10_therapist_simple_demo.py`, from unchanged, previously validated BO, requiring persisted mean-marker VBA and percentage markers. `BS` remains frozen for comparison and never overwritten.
- `80e542b` and `820c280` update regression tests for BT guard, thin solid chart-local reference markers and color rule, denominator-safe department percentage and label.

**Status: source edits only, source tests NOT run, BT NOT created or native-validated.** Do not claim live Excel line marker appearance verified. Already accepted prior BS has green installation/protection/H7 UI audits, but end-user requested further refinements. User wants to close after this programming handoff, so no additional local tasks tonight.

Next session: with all Excel closed, `git pull --ff-only origin work/history-statistics-rebuild`, run `python -m pytest Tests/test_h10_therapist_simple_demo.py Tests/test_h8_synthetic_demo_history.py Tests/test_h8_synthetic_history_verifier.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q`. STOP on any failure and repair source only; do NOT create BT if source gate red. If green, read-only verify BO; guard absence of `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BT.xlsm`, then ONE SHOT `python Python/tools/prepare_h10_therapist_simple_demo.py --source Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm --output Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BT.xlsm`; on error freeze BT, never repair/retry it. On success read-only history, protection and H7 toolbar audits, then manual Excel inspection of chart-local shape overlay and team percentage. Note chart-local reference markers are not yet native proven, which may require a fresh follow-up candidate if Excel COM rejects Shape.AddLine or geometry. BO remains reference historical source; BM/BN/BP/BQ frozen failures, BL prior accepted, BR/BS visually compared previews. Staff attendance third graph is NOT production-ready. Project-wide directive: user authorizes autonomous source work without repeated OK but needs local Excel for native proof, and requests manager-friendly comprehensibility.

## 2026-11-08 — USER REQUESTED DOCUMENTATION-ONLY FREEZE / NEXT SESSION READ-FIRST

The user explicitly requested «σημείωσε τι έχω ζητήσει. η αλλαγη των χρωματων ειναι δοκιμαστικη . φτιαξε αρχεια οδηγους μη χαθει η συνομιλια μας! τα υπολοιπα θα τα κανουμε μαζι μετα». Treat as **stop implementation now** and preserve exact requirements, distinctions, and follow-up decisions; no new code, no new Excel candidate or tests triggered by this request.

Created authoritative detailed guide: `Documentation/H10_THERAPIST_CHARTS_USER_REQUIREMENTS_20261108.md` (commit `42568d578e6c2372e682c93b7b3204ab8c5ed7bf`).
Created short read-first next-session checklist: `Documentation/H10_NEXT_SESSION_READ_FIRST_20261108.md` (commit `58174490140bdcb1a7e9f3327bd637bd5f919a25`).

**Highlights**: shared y-axis scale for all therapist charts within same view and comparable period based on global maximum (Argentos vs Kalyviotis example); mean as short, thin, solid horizontal marker, default red / fluorescent green on red bars; team totals plus count-based one-decimal fulfillment percentage; fixed chart area and selected therapist row; additional small stock-like sparkline trend zone beneath each main chart with comparable scaling and time bounds to be jointly defined; third therapist attendance KPI unavailable until verified live provenance; simple, manager-readable design. User's proposed colors `#FFF200 #5BFA74 #FFB400 #FF0303 #3FA8F5` are **TRIAL ONLY**; prior mapping from assistant is not approved. User has NOT yet approved specific stock-sparkline timeframe or metric. Keep accepted rules separate from visual proposals and pending decisions.

**Important status**: BT already has source-only changes for a short mean indicator and department percentage, but tests have not been confirmed and no native BT created. BU was suggested only; no implementation. BO trusted synthetic source, BS prior green native install/audits, BM/BN/BP/BQ frozen failures; never overwrite or repair a candidate. No user request for additional code in this turn.

**Next action** (only when user resumes): read BOTH guides before modifying anything; inspect/verify current source; implement shared y-scale and trial palette with proper regression tests; co-design sparkline semantics on real historical data; use new safe one-shot native Excel candidate after source gate; operator conducts native proof. Do not re-ask established requirements or claim new work complete.

## 2026-11-08 evening resumed from H10 two guides — shared therapist axes and trial palette SOURCE ONLY

User explicitly resumed implementation from `Documentation/H10_THERAPIST_CHARTS_USER_REQUIREMENTS_20261108.md` and `Documentation/H10_NEXT_SESSION_READ_FIRST_20261108.md`. Both reread from GitHub before changes. Keep the user-authorized **trial** status of colors explicit.

Progress in branch `work/history-statistics-rebuild`:
- `d8c06fc`: `Python/rehab_excel/therapist_history_report_vba.py` now scans ALL therapist rows within selected mode/period cohort and calculates **common chart scale** `cohortMaxPatients`, `cohortMaxSessions` (planned and delivered together), `cohortAxisPatients`, `cohortAxisSessions`. Both charts use these axis maxima independently of chosen therapist. This addresses the observed unfair comparison (Αργέντος apparently 0–80 while Καλυβιώτης 0–100+). RoundUp to whole load or nearest ten session count; axis minimum=0. If selection switches to a different period, cohort/scale naturally updates; within the same period it is identical.
- `a9defaf`: provisional five exact HEX values for workload: 0 = #3FA8F5, >0 and <2.5 = #5BFA74, 2.5–<4.5 #FFF200, 4.5–<5.5 #FFB400, ≥5.5 #FF0303. Planned/delivered session bars for trial blue/green respectively. These are **NOT approved** thresholds/color mappings. Mean marker adapts fluorescent on new red #FF0303 bars. The user must review native color rendering before approval.
- `f93eabd`: static contract/regression tests for common cohort axes and exact trial colors; reassign candidate checks from old unbuilt BT to fresh BU.
- `318c783`: `Python/tools/prepare_h10_therapist_simple_demo.py` now allows **BU** only, source frozen BO, requires persisted VBA markers for common scale/trial palette/percentage. BT remains source-only historical design; not built. No native Excel tests yet. **Source tests have not been executed, green must not be claimed.**

**Still pending:** stock-sparkline trend panels below each chart, with date window and metric decisions. The user explicitly wanted to jointly decide details; do not fabricate historical attendance or treat synthetic H9 as production. Full BU demo including sparklines is **not** yet ready for native install. Before requesting an Excel run, finish mini-trend implementation or agree on targeted interim gate. Native safety: never overwrite BO, BS, BT, BU if existing; do not claim chart COM behavior without user-side Excel proof. Existing BS was last green native candidate, next BU source currently incomplete and not native-proven.

Potential implementation issue to verify: `AddTherapistMeanMarker` chart-local `Shapes.AddLine` needs Excel COM native test; cohort common-axes calculations currently checked by static tests only; no live VBA executed. Continue with regression tests when operator ready.

## Νεότερη απόφαση χρήστη — δύο σειρές θεραπειών / αμετάβλητη σημασία χρωμάτων
Ο χρήστης επέλεξε ρητά: **ΜΠΛΕ = ΠΡΟΓΡΑΜΜΑΤΙΣΜΕΝΕΣ, ΚΟΚΚΙΝΟ = ΠΡΑΓΜΑΤΟΠΟΙΗΜΕΝΕΣ**. Η μικρή ιστορική τάση **κάτω από το γράφημα θεραπειών** πρέπει να έχει **δύο γραμμές**, μία από κάθε πλήθος συνεδριών (όχι μία γραμμή ποσοστού, ούτε μία μόνο σειρά πραγματοποίησης). Η ίδια χρωματική σημασία θα ισχύει στις δύο κύριες μπάρες θεραπειών για συνεπή ανάγνωση. Συγκεκριμένα, προτεινόμενες ακριβείς υφιστάμενες χρωματικές τιμές: planned `#3FA8F5`, delivered `#FF0303`. Αυτό είναι χρήστης-επιλεγμένη **σημασιολογική αντιστοίχιση**· παραμένει δοκιμαστική η γενική πεντάχρωμη παλέτα **φόρτου** και τα όριά της.

Source-only commits: `9beeba3` άλλαξε τα 2 βασικά σημεία `series.Points` στο `Python/rehab_excel/therapist_history_report_vba.py`, `a58ea7b` προσαρμόζει regression assertions. **Δεν έχει ακόμα υλοποιηθεί το μικρό ιστορικό δίγραμμο trend**, ούτε έγιναν tests/native Excel σε αυτή τη φάση. Δεν αλλάζει το frozen BO/BS. Προς υλοποίηση: πραγματικές περιοδικές μετρήσεις planned/delivered από verified finalized history, δύο σύντομες lines με ίδια κοινή κλίμακα θεραπευτών· μηδενισμοί/κενά και χρονική οριοθέτηση να χειρίζονται τίμια. Μη δηλώνεται έτοιμο μέχρι να περάσουν tests και native.

## 2026-11-08 — BU source mini trends implemented, awaiting source tests and native Excel proof

Operator directed `μη με περιμενεις, προχωρα`. Continued **without confirmation prompts**. Implemented source and tests on `work/history-statistics-rebuild` only. No preview workbook was created, repaired or overwritten.

**Feature**: two slender historical mini charts beneath main therapist charts, within their A:D / E:H horizontal bounds, sourced **only** from finalized daily therapist history and CURRENT_FINAL patient facts:
- `b558d45`, `2c5c838`: `Python/tools/export_therapist_history_ui.py` preserves existing 15-field report TSV and optionally exports `--trend-output` as UTF-8-SIG 5-column `Date/Therapist/Planned/Delivered/UniquePatients` TSV, ISO-date sorted. Same-source collisions stop before writing, no interpolation or synthetic attendance masquerading as real.
- `df08dd1`, `f771eef`, `fbd0ce9`, `6141339`, `d39810e`: `Python/rehab_excel/therapist_history_report_vba.py` now requests both TSVs in the same exporter call, validates header and records, clears prior hidden Q:U daily trend cache, stores sorted finalized facts, retains current mode in hidden P2, and hides P:U. On selection rebuilds TWO compact charts beneath corresponding bar charts. First: daily distinct patient load; second: **two lines BLUE `#3FA8F5` = programmed sessions, RED `#FF0303` = delivered**. Lines reflect finalized fact dates and chart caption shows earliest/latest available period; fewer than two recorded days → no fabricated line and an insufficient-data label. Trial bars and shared primary axes preserved. Daily mode through selected date, weekly selected week, monthly selected month, overall all finalized history; no selected therapist shows all finalized dates and an aggregated team series; time windows are **provisional design choices** for review.
- Trend y-axis for selected therapists is based on the maximum values among **all therapists within the same time scope**, not selected person's own data; group aggregate view can expand its session axis to fit group totals. Blue/red meaning also applies to the main treatment bars.
- `782d0f8`: short mean markers are red by default; fluorescent green ONLY when the reference line falls on a RED filled bar, including delivered bar and workload bar, not merely because a bar is red.
- `78e725b`, `f46e2fe`, `532486d`, `e4e4845`: update visual, selection/marker and trend contract regressions to distinguish data trends from prohibited full-chart mean reference lines.
- `9c9df4e`: new `Tests/test_h10_finalized_trend_export.py` checks actual sorted daily TSV, uniqueness, unchanged main TSV and collision safety through mocked daily report facts.
- `b85c481`: BU native installer proof contract requires persisted new trend VBA markers; source BO frozen / BU fresh-only gate as before.

**Do not claim source tests or Excel native success.** The GitHub PR-specific workflow status for a recent commit returned no workflows and the assistant environment cannot directly execute Windows Excel. The repo is not locally accessible here for pytest. Need to run on Windows after fast-forward pull: `Tests/test_h10_therapist_simple_demo.py`, `Tests/test_h10_finalized_trend_export.py`, `Tests/test_h8_synthetic_demo_history.py`, `Tests/test_h8_synthetic_history_verifier.py`, `Tests/test_h8_dashboard_visual_navigation.py`, `Tests/test_h8_unique_patient_workload.py`. **If any source fail, STOP; fix source and never create BU.** If green, BO read-only verifier; ensure BU file absent, one native `Python/tools/prepare_h10_therapist_simple_demo.py --source ...BO.xlsm --output ...BU.xlsm`, stop and freeze on any failure, then verify BU read-only history/protection/toolbar, lastly manually inspect monthly/overall/daily/weekly charts, common scale and line color/length alignment. No retroactive overwrite of BS or BO. The 3rd attendance chart stays explicitly unavailable until real history.

**Potential native risk:** Excel COM VBA Chart.Shapes.AddLine and compact mini-chart geometry/axis label behavior have not been proven in Excel. If failure, freeze BU and prepare next fresh candidate; no second attempt. Exact color thresholds for **workload** remain trial only; blue planned/red delivered are explicit user-selected semantics. The mini time-window rules were not specifically user-approved; evaluate in visual trial.

## 2026-11-08 — ΕΠΕΙΓΟΥΣΑ ΣΥΝΕΧΕΙΑ ΜΕΤΑ ΑΠΟ ΕΙΚΟΝΑ BU ΚΑΙ ΝΕΕΣ ΑΠΑΙΤΗΣΕΙΣ ΧΡΗΣΤΗ

**Ο χρήστης ζήτησε ρητά να διασωθεί η συνομιλία ώστε στην επόμενη σελίδα/συνομιλία να συνεχίσουμε αυτομάτως, χωρίς επανάληψη ερωτήσεων ή «οκ». Αυτή η ενότητα έχει προτεραιότητα από παλιότερες σημειώσεις.**

### Επιβεβαιωμένα από native screenshot BU
- Ο χρήστης άνοιξε `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BU.xlsm` και έδειξε screenshot σε mode **«Συνολικά»** με θεραπευτή **Αργέντος**. Δήλωσε: **«όμορφο καθαρό και φωτεινό»**. Screenshot στον προηγούμενο διάλογο (δεν θεωρούμε ότι υπάρχει στο επόμενο εκτός αν ανεβεί).
- Τρία βασικά panel: ασθενείς/ημέρα (αριστερά), θεραπείες (μεσαίο), μη διαθέσιμο ιστορικό παρουσιών (δεξιά). Κάτω από τα δύο πρώτα υπάρχουν πράγματι πολύ χαμηλά mini-trends. Δεύτερο trend μπλε προγραμματισμένες και κόκκινες πραγματοποιημένες.
- Η μπλε συνοπτική γραμμή έγραφε **ΟΛΟΙ ΟΙ ΘΕΡΑΠΕΥΤΕΣ | Προγραμματισμένες: 551 | Πραγματοποιημένες: 444 | Υλοποίηση: 80,6%**. Αυτό αφορά **συνθετικό demo**, όχι παραγωγική πραγματικότητα. Οι τιμές **434/359** ήταν προηγούμενο παράδειγμα, όχι τρέχον BU mode.
- BU H7 read-only audit operator-proven `H7 INTEGRATED AUDIT OK; workbook not changed`; ο χρήστης δεν έδωσε όλες τις άλλες εξόδους gates, μην εφευρίσκεις.
- Screenshot: τελικό κύριο θεραπειών Μ.Ο. προγραμματισμένων 91,8 / πραγματοποιημένων 74,0, αλλά ο χρήστης παρατήρησε ότι σε κάποιες ημερήσιες κορυφές του **mini trend** το κόκκινο βρίσκεται πάνω από το μπλε. Χρειάζεται πραγματική σημασιολογική διασταύρωση.

### ΑΚΡΙΒΕΙΣ ΝΕΕΣ ΑΠΑΙΤΗΣΕΙΣ ΧΡΗΣΤΗ, εγκεκριμένες για υλοποίηση
1. **Mini trends πρέπει να αποκτήσουν οριζόντιες διαγραμμίσεις (gridlines) με αριθμημένη y κλίμακα**, για να φαίνεται πραγματική μεταβολή.
2. Πιο ψηλά/ευανάγνωστα τα trends. Το αριστερό «Ασθενείς/ημέρα» μπορεί **να μικρύνει αρκετά ή ακόμα και να αφαιρεθεί αν κερδίσουμε χρήσιμο ύψος**. Για αριστερό διατηρούμε 0–6, βήμα 1 όπου καλύπτει τις πραγματικές τιμές. Για δεξί «θεραπείες» θέλει **διαιρέσεις ανά 1 όπου πρακτικά γίνεται** και να είναι σαφές ότι οι αριθμοί αφορούν **μοναδιαίες συνεδρίες, ΟΧΙ αόριστο ×10**. Αν το συνολικό εύρος είναι μεγάλο, η ομαδοποίηση των ticks πρέπει να είναι εμφανώς σημασμένη.
3. **Συγκεντρωτικό γράφημα «ΟΛΟΙ ΟΙ ΘΕΡΑΠΕΥΤΕΣ» μέσα στην ίδια σελίδα**, **κάτω από τη γραμμή του εκάστοτε τελευταίου θεραπευτή**, δυναμικά αφού ο αριθμός θεραπευτών αλλάζει. Να απεικονίζει τους συγκεντρωτικούς αριθμούς για Ημερήσια/Εβδομαδιαία/Μηνιαία/Συνολικά ανά mode. Προσοχή: το «Συνολικά» mode και το άθροισμα όλων των θεραπευτών σε μία περίοδο είναι διαφορετικές έννοιες.
4. **ΞΕΧΩΡΙΣΤΟ, καθαρό, ΑΣΦΑΛΩΣ ΚΟΙΝΟΠΟΙΗΣΙΜΟ φύλλο διοίκησης** με ΜΟΝΟ τους συγκεντρωτικούς αριθμούς/μπλε γραμμή/γραφήματα, κουμπιά Ημερήσια/Εβδομαδιαία/Μηνιαία/Συνολικά. Να μπορεί να αποσταλεί **ΜΟΝΟ ΑΥΤΟ**, χωρίς στοιχεία ατομικών θεραπευτών, ασθενών, τεχνικών φύλλων, κώδικα/VBA/hidden δεδομένα. **Απλή αποστολή ολόκληρου .xlsm με ένα ορατό «ΔΙΟΙΚΗΣΗ» φύλλο δεν είναι ασφαλής**. Πρέπει να υλοποιηθεί εξαγωγή σε ΞΕΧΩΡΙΣΤΟ αρχείο αποκλειστικά με whitelisted συνοπτικά δεδομένα και οπτικά στοιχεία, π.χ. standalone .xlsx/PDF, κατόπιν ελέγχου διαρροών. Το απλό νέο φύλλο για θέαση ΔΕΝ είναι από μόνο του export privacy proof.
5. **Εξήγηση γιατί κόκκινο > μπλε κάποιες ημέρες:** επαληθεύτηκε στα Python report μοντέλα ότι `planned_sessions` = αρχικός προγραμματισμός, `final_active_sessions` = τελικές πραγματοποιημένες ενεργές συνεδρίες. Το `TherapistDailyReport.session_delta` είναι `final_active_sessions - planned_sessions`. Μπορεί νόμιμα να είναι θετικό λόγω πρόσθετων/εγκεκριμένων μεταβολών, αλλά **δεν έχει γίνει ελεγκτική ανά ημέρα επαλήθευση των συγκεκριμένων σημείων Αργέντος**. Μην «μακιγιάρεις» τα γεγονότα ούτε ισχυριστείς ως αποδεδειγμένο ότι τα συγκεκριμένα σημεία είναι σωστά. Οι ετικέτες/legend θα λένε **«Αρχικά προγραμματισμένες» (μπλε)** και **«Τελικά πραγματοποιημένες» (κόκκινο)** και θα εμφανίζεται εξήγηση όταν actual > planned. Αν χρειάζεται νέα metric «τελικά προγραμματισμένες», πρώτα ορίζουμε/τεκμηριώνουμε από ποια δεδομένα θα παράγεται.
6. **Παλαιότερες απαραίτητες προδιαγραφές εξακολουθούν:** κοινός άξονας y ανά θεραπευτή, ανά ίδιο mode/period από μέγιστο ολόκληρης ομάδας, thin short mean marker κόκκινο/νεον πράσινο πάνω σε κόκκινη μπάρα, blue selected row, sticky charts, πεντάχρωμη παλέτα ΦΟΡΤΟΥ ΜΟΝΟ ΔΟΚΙΜΑΣΤΙΚΗ. Attendance chart unavailable χωρίς πραγματικό validated attendance/calendar.

### Κατάσταση κώδικα αυτή τη στιγμή (χωρίς υπερβολές)
- Στο `work/history-statistics-rebuild` έχει γίνει source-only commit **`fc5ad04119ea09795776c3d36fee29fc2d292511`** στο `Python/rehab_excel/therapist_history_report_vba.py`: mini-trend gridlines, λίγο μεγαλύτερο ύψος τάσης 90 αντί 72, κύρια charts 100 αντί 108 για να χωρέσουν, ορατά axis tick labels, βήμα 1 για αριστερό, βήμα συνεδριών έως περίπου 8 διαιρέσεις για δεξί, Q ISO date column ως text.
- Η επόμενη προγραμματισμένη αλλαγή για συγκεντρωτικό γράφημα **ΔΕΝ ΕΙΧΕ ολοκληρώσει tool call/commit όταν ο χρήστης παρενέβη με αίτημα διαφύλαξης ιστορικού**. **ΜΗΝ** ισχυριστείς ότι υπάρχει ήδη `BuildDepartmentAppendix` ή `MANAGEMENT_SUMMARY` πριν ελεγχθεί πραγματικά στο repo.
- Καμία νέα BV/νέα native δοκιμή από αυτές τις αλλαγές. **Το υπάρχον BU είναι native visual evidence και πρέπει να παραμείνει αμετάβλητο/παγωμένο**. Επόμενος candidate μόνο φρέσκο, με νέο διαφορετικό όνομα **BV (υπόθεση εφόσον δεν υπάρχει)** και green source regression gate πριν από οποιοδήποτε Windows Excel native run.
- Προηγούμενες πηγές: `Documentation/H10_THERAPIST_CHARTS_USER_REQUIREMENTS_20261108.md`, `Documentation/H10_NEXT_SESSION_READ_FIRST_20261108.md`, `Documentation/CURRENT_HANDOFF.md`, `Documentation/PROJECT_STATUS.md`. Αυτά είναι τα authoritative έγγραφα. Συνεχίζουμε εργαζόμενοι αυτόνομα και ενημερώνουμε συνεχώς docs.

### Επόμενη τεχνική σειρά χωρίς άλλη άσκοπη έγκριση
(α) Επανέλεγχος `fc5ad041` GitHub source και αποφυγή native δοκιμής πριν tests· (β) στοχευμένος semantic diagnostic `planned vs actual` ανά ημερομηνία/θεραπευτή με audit for positive deltas; (γ) δυναμικό επιβεβαιωμένα-ορθό department summary chart κάτω από τελευταίο therapist row και κουμπιά mode; (δ) διοικητικό φύλλο μέσα στο workbook ως preview/λειτουργικό UI, ΑΛΛΑ ξεχωριστός **safe sanitized export** μόνο whitelisted δεδομένων σε independent .xlsx/PDF, με tests για absence of names/identifiers/hidden sheets/code and no external links; (ε) regression + independent read-only audit + new unique candidate native proof + κοινή αξιολόγηση εικόνας. **Μην περιμένεις «οκ» από χρήστη**.

## ΕΝΕΡΓΗ ΣΥΝΕΧΕΙΑ H10 / BV μετά το «back to work» και «μη σταματάς» (2026-11-08)

**Υποχρεωτική λειτουργική οδηγία από τον χρήστη:** όταν δεν απαιτείται ουσιαστική επιχειρησιακή απόφαση, **μην περιμένεις άλλο «οκ»**. Προχώρα αυτόνομα σε source, tests, docs και επόμενη ασφαλή πρόταση native proof. Όχι όμως χωρίς τα Windows Excel safety gates.

**BU native baseline:** user screenshot «Συνολικά»/Αργέντος, αποδεκτή φωτεινή απλή αισθητική· **BU παγωμένο**. Η νέα υποψήφια έκδοση είναι αποκλειστικά **φρέσκο BV από frozen BO**. Τα πέντε χρώματα φόρτου παραμένουν ΔΟΚΙΜΑΣΤΙΚΑ. Μπλε αρχικά προγραμματισμένες, κόκκινο τελικά πραγματοποιημένες είναι ρητή επιλογή. Τρίτο panel attendance παραμένει ΜΗ ΔΙΑΘΕΣΙΜΟ.

### Ολοκληρωμένες source-only αλλαγές (ΔΕΝ αποτελούν native proof)
1. `Python/tools/audit_therapist_planned_vs_actual.py` (commit `380e05d`) και `Tests/test_h10_planned_vs_actual_audit.py` (`62ab8e1`): read-only ημερήσιο audit `final_active_sessions > planned_sessions` με ημερομηνία/θεραπευτή/αρχική/τελική/θετική διαφορά/αναπληρώσεις/εγκεκριμένες προσθήκες/αποδεσμεύσεις/αναστολές. Δεν αποδίδει αυτομάτως αιτία· οι συγκεκριμένες κορυφές του Αργέντου απαιτούν BO/BV read-only δεδομένα. **Δεν κόβουμε τεχνητά κόκκινη γραμμή**.
2. `Python/rehab_excel/therapist_history_report_vba.py` commits `fc5ad041` (από προηγούμενη συνομιλία), `8edfd24`, `389f6f8`, `b3ee5f0`, `edde860`, `1a54be5`, `baac9fe`: mini trends πιο ψηλά, ορατές y-gridlines / tick labels, load αριστερά unit 1, session δεξιά unit 1 όταν κλίμακα το επιτρέπει, διαφορετικά ρητή αριθμημένη μεγαλύτερη μονάδα. Ασφαλέστερη σειρά δημιουργίας data series πριν formatting άξονα. Labels **Αρχικά προγραμματισμένες** / **Τελικά πραγματοποιημένες**, ένδειξη πλήθους ημερών με τελικά > αρχικά. Δυναμικό `BuildDepartmentAppendix` κάτω από τελευταίο θεραπευτή, group-by mode period, με planned/delivered totals, ratio από counts, συγκεντρωτικό chart. Οριοθέτηση τελευταίας θεραπευτικής γραμμής σε hidden `P3` για να μην επιλέγεται αναφορά ως άτομο. **Σημαντικό διορθωμένο σφάλμα `baac9fe`**: στην BU η μπλε γραμμή «ΟΛΟΙ» ενίοτε υπολόγιζε μόνο τους θεραπευτές του ίδιου χρόνου με τον επιλεγμένο (π.χ. 551/444). Πλέον το all-therapist visible-mode total είναι **ανεξάρτητο από benchmark cohort/selection**, που χρησιμοποιείται μόνο για Μ.Ο. και κοινό y scale. Το νέο period-level appendix δίνει και λεπτομερή σύνολα.
3. **Εσωτερική διοικητική καρτέλα `MANAGEMENT_SUMMARY`** δημιουργείται και ενημερώνεται από VBA `RenderManagementSummary` με **μόνο συγκεντρωτικά counts** και chart, κουμπιά Ημερήσια/Εβδομαδιαία/Μηνιαία/Συνολικά, μετάβαση σε πλήρη αναφορά, και επιλογή «Εξαγωγή μόνο διοίκησης». **Το εσωτερικό φύλλο ΔΕΝ είναι από μόνο του ασφαλές για αποστολή· ποτέ μην στείλεις το λειτουργικό XLSM**. Το installer `Python/tools/prepare_h10_therapist_simple_demo.py` ενημερώθηκε commit `9432c06` για **BV only** και νέο guard worksheet event, καθώς και `9a4069a` για νέα προστατευμένη management sheet με reopen verification.
4. `Python/tools/export_management_therapist_summary.py` (`369850f`, `2e10cb1`): δημιουργεί **νέο, ανεξάρτητο**, macro-free .xlsx σε Windows Excel από **μόνο αριθμητικά sums** που διαβάζονται από το authoritative current-final report. Τέσσερις καρτέλες mode, εσωτερικά links σαν mode buttons, κάθε καρτέλα δικό της chart και συνολικό ποσοστό. Strict no-overwrite, package inspection ακριβώς τεσσάρων sheet XML, καθόλου vbaProject, external rels/links, hidden sheets, embeddings, queries, schema identifiers. Οι ατομικές εγγραφές/θεραπευτές/ασθενείς δεν μεταφέρονται. **Μόνο μετά native export audit και επιθεώρηση μπορεί να κοινοποιηθεί το νέο XLSX**. Δεν υπάρχει native verified εξαγωγή ακόμη.
5. Tests: `Tests/test_h10_management_export.py` (`abcb56f`, `07f0abd`), `Tests/test_h10_therapist_simple_demo.py` (`567ff7b`, `f534abe`, `a5e1921`, `e95ac09`), `Tests/test_h8_dashboard_visual_navigation.py` (`90f8439`). **Δεν εκτελέστηκε pytest ακόμη**. Έγινε source static inspection μέσω GitHub των απαιτούμενων installer VBA markers, all-therapist totals, colors, 4 management tabs: static checks pass, **δεν υποκαθιστούν pytest**.

### Επόμενη αυστηρά ασφαλής εκτέλεση (ο operator έχει Windows PC)
Με Excel κλειστό, `git pull --ff-only origin work/history-statistics-rebuild`. Τρέχει focused:
`python -m pytest Tests/test_h10_planned_vs_actual_audit.py Tests/test_h10_management_export.py Tests/test_h10_therapist_simple_demo.py Tests/test_h10_finalized_trend_export.py Tests/test_h8_dashboard_visual_navigation.py Tests/test_h8_unique_patient_workload.py -q`.
**STOP** αν όχι GREEN, διορθώνουμε μόνο repo (όχι workbook). Μετά read-only `python Python/tools/audit_therapist_planned_vs_actual.py --workbook Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm --therapist Αργέντος`; no data mutation. Αφού ελεγχθούν και το BO snapshot verifier και ελεύθερο path, μία μόνο native δημιουργία `BV`:
`python Python/tools/prepare_h10_therapist_simple_demo.py --source Excel/previews/UNIFIED_H8_DEMO_HISTORY_20261108_BO.xlsm --output Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261108_BV.xlsm`.
Κατόπιν independent read-only history/protection/H7 audits, native visual/chart/management navigation tests. Για share test χρησιμοποιούμε **άλλο νέο** .xlsx path και `python Python/tools/export_management_therapist_summary.py --source ...BV.xlsm --output ...MANAGEMENT_BV_DEMO.xlsx`. Οποιοδήποτε failure ⇒ freeze output και stop, όχι second attempt.

**Προσοχή σε δύο άλυτα risks:** macro procedures/Excel ChartObjects/axes δεν δοκιμάστηκαν ακόμη στη BV και οι προηγούμενες μέσες τιμές στο screenshot χρειάζονται retest· ορισμένα αρχεία `CURRENT_HANDOFF.md` έχουν παλιές ιστορικές σημειώσεις που **δεν** αντικαθιστούν αυτή τη νεότερη καταγραφή. Ο χρήστης θέλει συνεχή documentation για seamless μεταφορά σε νέα συζήτηση.

### ΑΜΕΣΗ ΝΕΟΤΕΡΗ ΠΡΟΣΘΗΚΗ BV: post-export independent read-only proof
- `Python/tools/export_management_therapist_summary.py` commit `98cd643` now computes SHA256 of frozen source before/after, verifies the created archive for no private data structures, then **reopens the new XLSX in Windows Excel as read-only**, verifies exactly 4 visible worksheets with exactly one chart each (if populated), EVERY period's planned/delivered count, percentage/zero-denominator display and grand total; verifies XLSX unchanged by read-only audit; repeats archive leak check. If any check fails, returns SAFETY STOP; never share failed output. 
- `Tests/test_h10_management_export.py` commit `531335a` enforces the native read-back contract in source.
- Native/pytest statuses **remain NOT RUN / NOT GREEN** until Windows operator executes gates. The precise copy-paste gate and fail-closed procedure have been saved separately in `Documentation/H10_BV_NATIVE_RUNBOOK_20261108.md` (commit `594cbc9`). Before displaying status, read this latest block and runbook rather than older BU-era instructions.

## 2026-11-08 22:31 Athens — BV installer SAFETY STOP, freeze evidence immediately

Operator ran the prescribed BV creation command. The ONLY pasted console excerpt is the final PowerShell wrapper:
```
SAFETY STOP: BV installation failed. Do not retry.
At line:2 char:5
+     throw "SAFETY STOP: BV installation failed. Do not retry."
```
This is **NOT the primary Python installer error**. The exact preceding `SAFETY STOP: H10DemoError: BV install failed at <stage>: <exception>` or verification stage has **not been shared yet**. Do not speculate about a confirmed root cause, do not claim a native BV or success, and **do not retry, repair, overwrite or delete BV**. A partial BV file might exist. The operator should retrieve/copy only the earlier stdout/stderr lines from their existing PowerShell history (no rerun). Freeze this candidate permanently; any eventual source fix must use a **new uniquely named native candidate BW or later**, with updated installer restrictions and full tests. The BO frozen source and BU visual proof must remain untouched.

Assistant inspected current `Python/tools/prepare_h10_therapist_simple_demo.py` after failure: it catches exceptions and prints detailed failing installer stage before PowerShell's generic throw. The existing excerpt is insufficient to distinguish VBA module insertion vs worksheet event vs management sheet protection vs reopening. The previous no-BV-until-tests gate was reportedly passed by script flow, but test counts/status were not pasted and must not be fabricated. Next step: obtain primary Python diagnostic lines, reproduce via source-only mocks/tests as possible, checkpoint fix, **never rerun BV**.

## 2026-11-08 22:31+ detailed operator logs: BV failure now confirmed, BW prepared SOURCE ONLY

Operator pasted full command transcript showing TWO independent errors:
1. `pytest`: **48 passed, 1 failed in 2.98s**, `test_simple_labels_keep_technical_cause_out_of_primary_load_chart` counted 4 literal `"Ασθενείς/ημέρα"` usages vs obsolete expected 3. The fourth is the newly intentional trend series label. The test was fixed source-only in `d946b98`.
2. Operator manually continued subsequent PowerShell commands despite prior terminating `throw` (interactive line-by-line), because a pasted script composed of independent statements may keep executing when a new prompt is reached. BO history read-only verification GREEN: 25 days, 522 units reported as patients, 150 therapist-day rows, 150 attendance facts, 25 events, unchanged. Read-only planned/delivered diagnostic GREEN: 166 finalized therapist/day records, single Argentos exception `2026-09-28 initial=4 delivered=6 delta=+2 replacements=2 approved_extra=0 released=0 suspensions=0`. This is consistent with recorded replacements; causal correctness remains subject to underlying event scrutiny.
3. BV installer invoked notwithstanding failed pytest and reported `SAFETY STOP: H10DemoError: BV install failed at verify installed VBA and protected history sheets: H10 VBA markers missing after native reopen`. **Despite wording, this was the in-memory verify BEFORE the first save, not a persisted read-only reopen**. Existing BV is permanently failed/frozen, no retry/repair/overwrite.
4. Operator manually printed `BV CREATED AND NATIVE INSTALL VERIFIED` from the standalone `Write-Host` line AFTER the error. **This green message is FALSE POSITIVE**, no native BV was successfully installed.

Source-only improvements `cf49746`: reserve new fresh **BW** only, normalized VBA text marker read-back for harmless whitespace, and list exact missing persisted markers + VBA line count on failure. Still do NOT know actual BV marker mismatch, and these changes are a diagnostic/hypothesis, not proven fix. `d946b98`: correct intentional literal count 3→4, BW-only regression gate. Full instructions in **`Documentation/H10_BW_NATIVE_RUNBOOK_20261108.md`** commit `19af2bb`: a single `& { ... }` PowerShell scriptblock including pull, complete pytest, BO verify, fresh BW creation, read-only history/protection/H7 audits. Only within the block will it print success after all gates. If any failure, stop, freeze BW and capture exact first failure. No BW has been created or run by assistant. Never use outdated BV runbook for next attempt.

**User explicitly prefers fully autonomous continuation between meaningful user-required Windows actions**, avoid asking if okay. Sync these notes to the two H10 guides and handoff. Product requirements (management-only separate safe xlsx, two mini trends, colors, dynamic summary) unchanged. Avoid green claims for unrun tests.

## 2026-11-08 — BW native protection failure, BX SOURCE-ONLY follow-up

Operator ran the full PowerShell `& { ... }` guard, correctly stopped before any misleading success banner. **Observed: `50 passed in 4.98s`**, verified frozen BO `H8 SYNTHETIC HISTORY CROSS-SHEET VERIFICATION OK` (25 days, 522 patients, 150 therapist-days, 150 attendance facts, 25 finalization events, unchanged). Native **BW failed BEFORE save** at `verify installed VBA and protected history sheets`, reason **`Management preview protection invalid`**. `BW` is permanently frozen failed candidate; NEVER retry/repair/delete/overwrite/save it. BO and BU remain frozen, BV failed and frozen.

Source inspection localized rejection to `_verify_native` requiring management `ProtectContents=True` and `ProtectDrawingObjects=False`. The previous installer called `management.Protect(DrawingObjects=False, Contents=True, Scenarios=True)` with keyword COM args; the actual offending flag is **NOT known** because prior error did not print flags. Candidate fix/diagnostic **source-only** commits `c940220`, `20f1d24`: reserve new unique `BX` only; use explicit `management.Protect("", False, True, True)` with COM positional args (Excel order Password/Drawings/Contents/Scenarios); verify and print **all actual flags** Contents, DrawingObjects, Scenarios on failure. Test verifies script and read-back flag contract. **This is a hypothesis and must not be called native green until new BX run.** Previous source gate 50 passed applies only to BW code snapshot; rerun all tests on BX.

Operator prefers **copyable PowerShell fenced code block directly in ChatGPT**, not documents links or prose messages to IDE. Never send separate independent PowerShell statements that could continue after throw. Entire `& { ... }` block should be one paste from opening to closing brace, all Excel closed; gate full focused pytest, frozen BO read-only verification, no existing BX, one-shot native BX, then history/protection/H7 audits. If fail, freeze BX, preserve exact first Python SAFETY STOP; no retry. Management export and graphical acceptance later, only after native proof. Maintain complete docs/handoff on every change.

## 2026-11-08 — Operator-confirmed native BX GREEN, pending visual acceptance

**Latest authoritative operator output** (PowerShell continuous guarded block):
```
Workbook: C:\Users\Dionysis\Documents\GitHub\EKA-REHAB-TIMETABLE\Excel\previews\UNIFIED_H10_DEMO_THERAPIST_20261108_BX.xlsm
ReadOnly: True
VBA Module3: PRESENT
VBA modUnifiedDaySave: PRESENT
VBA modTherapistHistoryReport: PRESENT
VBA modPatientHistoryReport: PRESENT
REPORT THERAPIST_HISTORY_REPORT: visibility=-1
REPORT PATIENT_HISTORY_REPORT: visibility=-1
HISTORY SHEETS: all veryHidden
H7 INTEGRATED AUDIT OK; workbook not changed
BX SOURCE, NATIVE AND READ-ONLY GATES PASSED
```
This final success banner comes INSIDE the guarded `& { ... }` block after source pytest, BO verification, fresh native BX install, BX history, protection and H7 read-only audits. Therefore the complete specified BX safety gate was **operator-confirmed green**. Exact number of pytest passes and intermediate detailed outputs were not included in this latest excerpt; DO NOT invent them. BO/BU remain frozen accepted baselines; BV and BW remain frozen failed and must never be overwritten/repaired. **BX is the current native GREEN candidate, but new dashboard UI and management sharing are not visually/operator accepted until next steps.**

**Immediate operator task:** with BX safely backed by verified install, open ONLY BX in native Excel and test therapist report screens: mini trend horizontal gridlines/y scales and height; blue initial planned/red final delivered semantic labels and 2026-09-28 Argentos delta (+2 replacements); row-click across therapists and mode switching daily/weekly/monthly/overall; team totals independent of selected therapist; dynamic aggregate panel after final therapist; management preview navigation and all four filters. Capture screenshots/errors. If VBA/runtime error, do NOT save/repair/retry on BX; freeze as new visual failure and source fix in a *new* candidate suffix BY (only after source gate). In-app MANAGEMENT_SUMMARY is internal only: **never send operational XLSM**. Only a separately generated, verified clean .xlsx may be shared later, after separate privacy-safe export acceptance. Third attendance KPI remains unavailable without validated source; demo history synthetic.

**User workflow preference:** Provide all next operator instructions in copyable fenced PowerShell code directly in chat, rather than referring them to repo runbooks. Continue authoring/updating code and docs automatically without waiting for generic 'OK'.

## 2026-11-08 — BX screenshot: user-specified visible defects and source-only changes, management feedback PENDING

The user supplied an actual screenshot of native **BX** `THERAPIST_HISTORY_REPORT` with selected therapist `Αργέντος` and overall report. It showed the new taller mini trends with gridlines, blue initial/red delivered, new management buttons, department total banner **602 initially planned, 493 final delivered, 81.9%** (synthetic data only), and aggregate appendix beneath the last therapist row. **Do not call BX visually accepted.**

Exact feedback:
- Under aggregate `ΟΛΟΙ ΟΙ ΘΕΡΑΠΕΥΤΕΣ`, the 602 in initial planned totals appears **`24/8/1901`** because cells inherited date formatting from columns A/B. The 493 in column C appears normal. User called out wrong placement/formatting of aggregate columns.
- In blank lines below final therapist and aggregate chart, **color swatches remain in column N** despite no displayed data. Root cause: `ClearContents` preserves previous workload-cell `Interior` fill/other formats.
- In month-level selection of `Αργέντος`, session trend blue 4/red 6 on day; already independently grounded `2026-09-28`: planned 4, delivered 6, replacements_received 2; positive delta is not necessarily corruption.
- In `Κοσμίδης`, user observes mini trend **8** sessions and **8 distinct patients/day**; operationally no therapist has 8 independent **clock slots**. **Do not infer occupied clock slots from sessions/patients**: core `TherapistDayHistoryRow` explicitly distinguishes `final_occupied_timeslots` (distinct clock slots) from `final_active_sessions` (patient session count), and sharing a legal slot can produce more patients than occupied slots. Could still be erroneous synthetic seed: must audit actual `capacity_timeslots`, `final_occupied_timeslots`, `final_active_sessions`, `UniquePatients`, `approved_shared_or_over_capacity_events` on the exact dates. Never forcibly clamp to 6 or invent source validity. 6 is user's typical operational ceiling, not necessarily verified capacity in synthetic rows.
- User explicitly said **«στο επομενο μνμ θα σου πω για την διοικηση»**; this feedback is pending. Avoid freezing design/creating native BY until processing it.

Source-only commits **DO NOT alter BX**:
- `ad14d720`: in `Python/rehab_excel/therapist_history_report_vba.py` clear old report formatting `A22:N2000` before rerender so empty rows don't retain traffic colors; force department appendix B/C explicit numeric `0` format and A as text, D percent; enforce management preview B/C numeric; preserve department appendix chart when simply selecting another therapist (previous `BuildTherapistLoadChart` deleted it after redraw). Prior candidate BX remains frozen native evidence.
- `ebfe5753`: new read-only `Python/tools/audit_therapist_daily_capacity.py`: print per-day configured capacity, original/final occupied clock slots, planned/delivered sessions, distinct patients, approved shared exceptions, replacements and flags `OCCUPIED_SLOTS_EXCEED_CAPACITY`, `MULTIPLE_DISTINCT_PATIENTS_PER_SLOT`, `MULTIPLE_SESSIONS_PER_SLOT`, `DELIVERED_EXCEEDS_INITIAL_PLAN`, `CAPACITY_NOT_CONFIGURED`. Use on **read-only existing frozen BO or BX** for names `Κοσμίδης` and `Αργέντος`, not native edit.
- `a9a03260`: new focused tests `Tests/test_h10_daily_capacity_audit.py` ensure 8 delivered sessions/unique patients don't automatically imply 8 occupied time slots and catch actual occupied>capacity.
- `179533f1`: regression tests for number formatting, stale traffic fills, and persistent department chart.

**Statuses:** these are source-only commits; no new focused pytest or native Excel verification of latest source changes. Need incorporate incoming user management feedback, then complete related fixes, tests/docs, and **one-shot uniquely named next native candidate BY** with guarded PowerShell block pasted directly in chat (user's preferred copy workflow) after green source gate. DO NOT overwrite/rebuild BX, BW, BV, BU or BO. Also ensure screenshot date-format totals flaw is recorded as real BUG, not explained away as cosmetic. Watch for long date-range charts and period semantics.

## 2026-11-08 — Feedback for management internal and exported standalone Excel, BY SOURCE-ONLY

The operator sent TWO screenshots (BX internal `MANAGEMENT_SUMMARY`, plus a newly created standalone management-only `.xlsx` screenshot). Both are considered **visually unsatisfactory**, regardless of numeric correctness:
- internal screen: pale/unreadable white button labels, button row partly covered by the chart, KPI values float without visible structure, giant empty unused canvas, no coherent hierarchy.
- standalone .xlsx: user explicitly said it also needs to look appealing and added **«κρυψε κ στο νεο εξελ τις επικεφαλιδες κλπ κ για την αλλαγη φυλλων βαλε κ εδω τα γνωστα κουμπια»**. Means: hide Excel row/column headings, gridlines and (when navigation buttons exist) bottom sheet tabs; use familiar **four visual buttons** ΗΜΕΡΗΣΙΑ / ΕΒΔΟΜΑΔΙΑΙΑ / ΜΗΝΙΑΙΑ / ΣΥΝΟΛΙΚΑ, not conventional worksheet tabs for navigation. The standalone must still be macro-free shareable, so buttons are **native Shape internal Hyperlinks** to each sheet, NOT VBA.
- Do not infer that standalone exported XLSX is already approved for sharing just because screenshot exists. Privacy safety gate and operator approval separate.

Source-only improvements made, **no new native proof**:
- `Python/tools/export_management_therapist_summary.py` commit `6dc6e0b`: redesigned each of the four macro-free mode sheets with a high-contrast navy header, four native shape-hyperlink navigation buttons with selected state, three large KPI tiles (planned, delivered, count-weighted realization ratio), table below with proper number formats, chart **F15**, so it cannot cover navigation. Hide Excel row/column headings, gridlines and workbook sheet tabs (sheet navigation via buttons). Existing all-period aggregation and no-personal-data whitelist kept. Numeric read-back rows shifted from row 7 to row 16 to match layout.
- `991e7ef`: independent XLSX read-only verification extended to assert 4 navigation shapes/targets and hidden headings/gridlines/tabs. If any fail, export is **not safe to share**.
- `Tests/test_h10_management_export.py` commit `aa1aa44`: source regression tests for buttons, navigation, chrome and KPI layout.
- `Python/rehab_excel/therapist_history_report_vba.py` commit `d18a6cc`: redesigned internal `MANAGEMENT_SUMMARY` with high-contrast four period buttons + two utility buttons, KPI cards, count-accurate total, chart beginning **F15** not F5, hidden headings and gridlines, legible fonts and brand colors. This sheet remains an internal view; **DO NOT SEND THE WHOLE XLSM**.
- `Tests/test_h10_therapist_simple_demo.py` commit `cd064d9`: management preview layout assertions.
- `Python/tools/prepare_h10_therapist_simple_demo.py` commit `fb5186e` limits next installer to a **fresh BY** (not the already native-green BX), and its persisted-VBA marker check includes redesigned management, numeric aggregate B/C, stale traffic-light cleanup. `Tests/test_h10_therapist_simple_demo.py` commit `5d898ee` updates fresh-only BY target and ensures BZ rejected; older BO/BU/BV/BW/BX all frozen.
- Static GitHub source inspection confirmed **32/32 required VBA markers in source** and BY suffix/test contracts; this is only static, **not** pytest/native GREEN.
- Other BX screenshot fixes remain: `ad14d72` cleared previous blank-row formats and correctly numeric group totals; `ebfe575` read-only therapist/day slot-vs-session capacity audit and `a9a0326` focused tests, especially 8 sessions vs no more than 6 independent time slots. Must NOT flatten or invent causes.

**Next:** run focused pytest for `Tests/test_h10_management_export.py`, `Tests/test_h10_therapist_simple_demo.py`, `Tests/test_h10_daily_capacity_audit.py`, `Tests/test_h10_planned_vs_actual_audit.py`, `Tests/test_h10_finalized_trend_export.py`, `Tests/test_h8_dashboard_visual_navigation.py`, `Tests/test_h8_unique_patient_workload.py`. Then read-only BO verify and capacity audit for `Κοσμίδης` / `Αργέντος` (both source only). Only if GREEN and BY absent, one native BY installer. After independent BX-like read-only audits, open BY and evaluate screenshot. Separately generate a NEW management-only `.xlsx` with an unused filename; safety/numeric/chrome navigation checks must pass. The previous unappealing exported .xlsx is frozen demonstration, never overwrite. For user-facing commands, **always provide an actual copyable ```powershell``` code block inline, NOT a link to the runbook**. User dislikes unnecessary waits; continue unless Windows Excel operation is required.

### 2026-11-08 additional final BY source-only checkpoint: UI/navigation + privacy validation
- Independent management-only XLSX exporter: `7abb164` enforces read-only recrosscheck of three executive KPI cards against by-period sums and total ratios. `237a7c6` tests that check and macro-free internal Hyperlink shape navigation, no `OnAction` VBA.
- Prior source `6dc6e0b` creates four explicit `ekaExecutiveMode_<mode>` shape buttons, hides headings/gridlines/workbook tabs; `991e7ef` checks each actual hyperlink target plus hidden chrome on persisted read-only reopen. Charts moved beneath navigation and KPI row, tables positioned from row 16. Internal management view source `d18a6cc` likewise has visible mode buttons, KPI boxes and chart moved down to F15.
- Fresh installer now **BY only**, source/test `fb5186e` / `5d898ee`. GitHub static check showed all 32 VBA installed-marker fragments present. **Do not claim any BY native success or latest pytest results: NOT EXECUTED.** Frozen green BX still older look; failed/frozen BV, BW; BO and BU untouched. Next operator gate only fresh BY.
- User requested directly copyable `powershell` blocks in chat and automatic continued source/docs work, not standalone links.
- User screenshot of exported XLSX from prior build is NOT the new layout and must not be overwritten/reused as native verification. The new exporter must write to a different never-before-existing filename and pass its own inspect/share-safe check before sending to management.


## CURRENT PROJECT STATUS — 2026-11-12 (supersedes obsolete H7 current-stage header)

**Verified completed (bounded):** source-level scheduling/replacement and historical controls retain historical proof; 2026-11-12 Windows native read-only CC probe GREEN; isolated synthetic diagnostic Save/reopen GREEN; independently verified native recurring identity migration **179 stable AssignmentIDs** GREEN. All three 2026-11-12 A outputs frozen, CC and MASTER unchanged. Latest GitHub CI `43313086923`: 1646/1646 full Python cases on Windows and Linux, but no actual Excel event append in CI.

**Implemented but NOT native event-write accepted:** `recurring_therapy_changes.py` effective-dated projection/preflight; `recurring_change_preview.py` source bridge; `stable_recurring_ids.py` strict binder; `recurring_id_migration_plan.py` and one-shot synthetic native installer; optional `recurring_change_event_source.py` is READ-ONLY for stable event IDs, chronology and past-date preservation.

**Blocking further clinical rollout:** native append/rollback/Excel UI for permanent therapy changes not implemented; actual patient roster identities remain unconfirmed, 61 historical ambiguous source cells and 11 candidate patient-time overlaps unresolved, shared-provider slot approval needed; no real-data demo MASTER completed. Stated counts are staging candidates, never approved census. H10 report and macro-free management export still need visual/operator acceptance; occupancy must count distinct therapist clock slots versus patient sessions.

**Next implementation in strict order:** (1) immutable synthetic-only append/event transaction plan and capacity validation; (2) fresh unique native Excel event append + independent readback, history and VBA audit; (3) compensating rollback and historical/future projection tests; (4) application-style UI and native acceptance; (5) separate private real-data admission gate, never auto-approve or mix clinical data into public GitHub. No native action required from operator until a new tested script and unique candidate are ready.

Full instructions, three frozen artifact names, commands and contingencies: `Documentation/AUTHORITATIVE_RESUME_20261112.md`. Earlier historical sections are not updated retroactively and must not be treated as current operating orders.



## Added 2026-11-12: effective-dated event append planning (SOURCE ONLY)

The read-only `recurring_change_append_plan.py` prepares an opaque new EventID against an exact stable AssignmentID and workbook SHA256. It verifies the existing ledger and strictly increasing per-assignment effective date and invokes the conservative shared capacity/patient collision preview. Added `Tests/test_recurring_change_append_plan.py` and cross-platform CI wiring. No patient treatments, existing event rows, source CC or frozen A files are modified. **Native event storage, transaction, rollback and UI remain OPEN**. Latest green CI baseline before this slice: 1646/1646 Windows/Linux; latest append-plan run must be independently verified. See `Documentation/AUTHORITATIVE_RESUME_20261112.md` for full safety and detailed resume.

**Verified CI for read-only append plan:** `43314844755`, four jobs GREEN; 1,652 complete Python regressions on each of Windows and Linux, Ubuntu targeted synthetic 188 passed. Native append/rollback still pending.


## 2026-11-13 priority checkpoint: real-source integrated trial demo

The user explicitly reconfirmed that the **next visible milestone is a single usable Microsoft Excel demo built from the recently supplied real clinic schedule**, with already implemented Diomil mechanisms. This real-source demo was in preparation before recent synthetic H10/recurring-change work. Do not restart the architecture or substitute another purely synthetic statistics demo.

**Immediate next steps:** inspect existing private real-source review and read-only admission pipeline (Python/rehab_excel/trial_admission_gate.py, Python/tools/preflight_trial_excel_sources.py, and tests). Find latest actual private staging/preflight evidence and re-evaluate unresolved patient identity, source cells, patient-time conflicts and shared provider slot decisions. The historical figures **61 ambiguous cells and 11 candidate overlaps** are staging observations, not an approved or necessarily current census. Do not silently import, fabricate, auto-approve, publish or leak private patient records.

Identify native-proven application mechanisms and assemble a NEW isolated, never-before-used macro-enabled trial candidate with only verified facts. Newer recurring-event writeback/rollback may remain disabled pending separate native proof. Preserve immutable baseline, private source, synthetic CC and all frozen evidence. Require source hashes, no-overwrite gate, independent native Excel Save/close/reopen/readback, privacy review and operator acceptance. Python CI green does not establish native Excel proof.

**Status:** next priority recorded; **no integrated real-data demo has yet been completed or accepted**. No delivery date was promised. Update all affected docs as implementation progresses. The user will resume next conversation and prefers proactive work without repeated OK.


### 2026-11-13 real-source demo preflight preparation (documentation-only)
Read `Documentation/REAL_SOURCE_DEMO_WEEKEND_GATE_20261113.md` for the latest private-input preflight, safe single-block PowerShell, stop rules, precise unsupported import boundary and weekend native acceptance plan. Tracked `trial_admission_gate.py`, `preflight_trial_excel_sources.py` and `audit_pilot_source_readiness.py` were inspected, but **no code, live private source, Windows Excel, or full tests were executed in this checkpoint**. No real-data XLSM was produced. The read-only gate is NOT an importer; strict gate still blocks on unresolved holds, overlaps and shared slots. Next work requires confirmed local private source revision and separate eligible pilot intake, then actual supported native importer engineering and one-shot proof. Do not reuse synthetic CC or frozen artifacts; keep clinical values off public GitHub.


### 2026-11-13 source-only trial import planning checkpoint
Added `Python/rehab_excel/trial_import_plan.py` (commit `b0e9d48`) and `Tests/test_trial_import_plan.py` (commit `0a9bc4c`). The plan reuses strict read-only combined preflight and exact approved `SourceWeeklyEntry` admission, cross-checks counts, binds both source SHA256 values, rejects changed sources, and hides private entries from its object repr. **It does not write an XLSM, implement a native importer, or authorize clinical use.** The new test file has six synthetic cases, but **tests/CI have NOT yet been observed passing**. Before native integration run `python -m pytest Tests/test_trial_import_plan.py Tests/test_trial_admission_gate.py Tests/test_preflight_trial_excel_sources.py -q` in one PowerShell fail-fast block; stop on red. No private patient data uploaded. Current real staging remains unverified. More work is needed to build the new isolated native importer and independent readback.


### 2026-11-13 verified-schema weekly projection SOURCE checkpoint
Source-only modules added: `Python/rehab_excel/trial_weekly_projection.py` (`f90d4b6`) and seven synthetic tests `Tests/test_trial_weekly_projection.py` (`f2e6268`). This pure bridge maps independently approved `TrialImportPlan` entries into existing `PROGRAM_WEEKLY_SLOTS` six-column headers, with strict inpatient ID membership, no silent omissions, treatment/provider checks and patient-time collision rejection. The synthetic roundtrip test invokes the **existing `read_weekly_slots_sheet`** against an in-memory workbook. No real patient data, Excel file output, COM write, native acceptance or approved clinical import yet. New tests are **not confirmed green** unless a subsequent CI/native result explicitly proves that. Run `python -m pytest Tests/test_trial_import_plan.py Tests/test_trial_weekly_projection.py Tests/test_trial_admission_gate.py Tests/test_preflight_trial_excel_sources.py -q` as one fail-fast PowerShell gate. Still missing: approved patient registry detail mapping, a real source-bound native writer, independent readback, privacy and operator proofs. Do not treat `PROGRAM_WEEKLY_SLOTS` alone as a complete operational demo.

## 2026-11-15 — Afternoon patient read-only UI branch checkpoint

Active isolated branch: `work/afternoon-medical-scope-20261115`. Operator-confirmed source gate prior to these commits: **101 passed, 1 skipped in 4.22s**; one skip due unavailable symlink creation on Windows. The branch now has read-only PM UI integration in `Python/tools/patient_program_bridge.py`, `Python/rehab_excel/afternoon_patient_readonly_vba.py` and `patient_registration_scheduling_slice.py`. It attaches a selected-patient-only display to `frmPatientScheduling` through separate `PM_STATUS`/`PM_ROW` protocol; no morning planner or MASTER modification and **no afternoon save path**. Additional synthetic tests in `Tests/test_afternoon_patient_bridge.py` and `Tests/test_afternoon_patient_readonly_vba.py` still need local execution. Read the authoritative details, complete CLI test command, native gate and rollback restrictions in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. Never edit or repurpose frozen H10 CC, real patient workbook or production MASTER; no real import or deployment permission. Stop only for actual tests or decisions, not acknowledgments. The MASTER label stays exactly `ΦΘ`.

## 2026-11-15 — Afternoon bridge Windows encoding SAFETY STOP

The latest 9-file Windows focused run was **NOT GREEN**: `3 failed, 110 passed, 1 skipped, 3 warnings`. Failures occurred only in the new subprocess test for `afternoon-state-vba` because parent decoded UTF-8 while child emitted Windows Greek console bytes; `proc.stdout` became `None`. Test harness repair in commits `da91ef4`, `0624a19` explicitly sets `PYTHONIOENCODING=utf-8` for the child, matching the already-established VBA bridge launcher, plus a cp1253 regression. These changes have **not yet been retested on operator Windows**. Test only `Tests/test_afternoon_patient_bridge.py` and `Tests/test_afternoon_patient_readonly_vba.py` first, then all 9 source tests before any native preview. Full exact commands/contingencies in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. Do not mutate real workbook, frozen smoke or MASTER.

## 2026-11-15 — Ambiguous 101-pass rerun; full integration gate still required

After the encoding repair (`da91ef4`, `0624a19`) the operator reported `101 passed, 1 skipped in 4.03s`. This is green **for the set actually run** but the exact command is unavailable. The previous failed 9-file run counted `110 passed, 3 failed, 1 skipped`. Therefore `101 passed` **cannot be treated as proof that the three formerly failing bridge subprocess tests were included or repaired**. Never silently upgrade this to an all-green integration status.

Additional conservative change: `_verify_patient_program_vba` now also verifies the afternoon form/runtime method markers, the increased runtime form height, and the existence of the **actual VBA UserForm designer control** `lblAfternoonState`, not just strings in Python. Commit `4618e83`; corresponding static test `dc5be67`. This requires a fresh source gate and later actual native disposable Excel proof. Morning scheduling, original workbook and MASTER widths remain unchanged.

### Mandatory combined local check

```powershell
git pull --ff-only origin work/afternoon-medical-scope-20261115
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
$env:PYTHONPATH = (Join-Path (Get-Location).Path "Python")
python -m pytest Tests/test_programme_scope_policy.py Tests/test_patient_programme_draft.py Tests/test_afternoon_slots_source.py Tests/test_afternoon_sheet_preview.py Tests/test_afternoon_patient_edit_plan.py Tests/test_afternoon_shared_slot_gate.py Tests/test_afternoon_patient_form_state.py Tests/test_afternoon_patient_bridge.py Tests/test_afternoon_patient_readonly_vba.py -q -rs
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: afternoon full source gate failed" }
```

The expected number of tests is **greater than 101** if these 9 files are collected, but the authoritative result is the exact pytest output, not an invented target count. The one symlink skip may persist on Windows. Do not start native Excel COM installation until this full gate is green and an explicitly disposable, non-frozen input has been verified.

## 2026-11-15 — 115-pass UI source suite; separate native candidate preflight

Operator confirmed `115 passed, 1 skipped in 10.99s` across all nine afternoon source files. Added read-only structural XLSM candidate preflight, CLI and synthetic tests (see `Python/rehab_excel/afternoon_native_preflight.py`, `Python/tools/preflight_afternoon_native_candidate.py`, `Tests/test_afternoon_native_preflight.py`). These additions are **not locally tested yet**. The old patient scheduling installer refreshes MASTER and re-installs other VBA components; **do not invoke it merely to add afternoon read-only UI**. Only use future minimal, isolated native installation on newly verified disposable synthetic source. Exact next source test command, provenance caveats and native restrictions in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. No changes to patient data, production MASTER, frozen CC or morning clinical workflows.

## 2026-11-15 — 126-pass checkpoint and isolated native panel-only preview

Latest confirmed Windows focused source result: `126 passed, 1 skipped in 10.34s`. New separate minimal installer `Python/rehab_excel/afternoon_minimal_native_installer.py` and CLI `Python/tools/build_afternoon_minimal_panel_preview.py` add only the blank `AFTERNOON_PHYSIO_SLOTS` technical sheet and read-only `frmPatientScheduling` afternoon label to an **exclusively created** copy of a *verified synthetic disposable* integrated XLSM. No morning UI reinstall, no MASTER refresh, no source write. It checks source SHA, MASTER width, workbook sheet roster, three established sheet values, VBA exact source patch and native reopen. CLI requires `--confirm-synthetic-disposable` but the flag is not provenance proof. New `Tests/test_afternoon_minimal_native_installer.py` untested on operator Windows yet. Full source gate, future native procedure, forensic/rollback caveats and complete instructions in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. Do not run native CLI on any real or frozen workbook; no fresh synthetic source has yet been approved.

## 2026-11-15 — 133-pass source checkpoint and native installer security hardening

Operator confirmed `133 passed, 1 skipped in 11.38s` after the first minimal-installer source tests. The sole skipped test is the symlink test unavailable on their Windows machine. **This is not native Excel installation proof.**

Subsequent source audit found a fail-open risk: the minimal installer had a wide `except Exception` block covering lookup of `PatientProgramRuntime`, `frmPatientScheduling`, VBA code inspection and the label. That could accidentally misinterpret **missing or inaccessible VBA modules** as a normal absent label and proceed toward mutation. Commit `db170d7` moves module/form lookup, source readback and source patch validation **outside** the missing-label exception guard. Only an error retrieving the optional label can be interpreted as missing; missing component or source mismatch halts the installer. This stricter behavior still needs local/native verification.

The same commit sets `Application.AutomationSecurity = 3` (`msoAutomationSecurityForceDisable`) on both dedicated Excel instances **before** opening the disposable preview for editing and read-only verification, to avoid executing auto-open VBA macros during technical inspection. The separate Excel application sessions are closed after use; this is not a request to change the operator's Excel macro security globally. It is **not** evidence that native VBA compiles or that the form actually opens.

`Tests/test_afternoon_minimal_native_installer.py` now includes checks for fail-closed VBA component access and forced macro disabling before both opens (commit `7e2a83c`). These newly added tests are not yet operator-confirmed green. Neither the source XLSM nor any frozen or real patient workbook has been touched.

### Targeted fresh source regression

```powershell
git pull --ff-only origin work/afternoon-medical-scope-20261115
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
$env:PYTHONPATH = (Join-Path (Get-Location).Path "Python")
python -m pytest Tests/test_afternoon_minimal_native_installer.py Tests/test_afternoon_patient_readonly_vba.py Tests/test_afternoon_patient_bridge.py Tests/test_afternoon_native_preflight.py -q -rs
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: afternoon installer security tests failed" }
```

**No native command yet.** The next actual native test still requires a verified, fresh, integrated **synthetic disposable** workbook. The preflight and `--confirm-synthetic-disposable` flag do not guarantee provenance. Avoid using H10 frozen CC or production source. The intended test is the isolated minimal installer only, never the broad patient scheduling UI reinstall that refreshes MASTER. All current clinical operations remain unchanged.

### 2026-11-15 — Strict designer COM access gate

After the confirmed `133 passed, 1 skipped` checkpoint, the minimal native installer was further tightened in `d9fcb9c`: its `frmPatientScheduling` designer controls must now enumerate successfully before checking whether `lblAfternoonState` already exists. Blocked VBA project/designer access is **not** treated as an absent label. Test contract updated in `894b485`; updated detailed instructions in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. These post-checkpoint changes require new Windows tests and later disposable native proof. Source/production/MASTER untouched.

### 2026-11-15 — Targeted native-installer source gate green, newline fix pending

Operator confirmed `34 passed in 8.73s` (four focused tests, source-level only). Newly discovered Windows VBA CRLF-versus-Python-LF marker mismatch repaired in `Python/rehab_excel/afternoon_patient_readonly_vba.py` and post-reopen VBA source canonicalization in `afternoon_minimal_native_installer.py`; tests added for CRLF, CR, idempotence and strict readback. Commit details and **mandatory next test command** in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. These newest tests still need Windows verification. No native preview source has been approved; frozen CC, real clinical files and MASTER remain off limits.

## 2026-11-15 — 39-pass checkpoint and stronger read-only native preview checks

Operator confirmed `39 passed in 9.23s` on the four targeted source modules. Additional changes after that run: PM count wording corrected from days to sessions (`005c0b0`, `4879474`) with regressions (`abe2ebf`, `93625cd`); native preview invariants now capture every used MASTER column width plus both formula and cached value snapshots for MASTER/PATIENT_PLANNER/PATIENTS (`109d5ca`), with updated isolated fake COM tests (`6ba0fe7`, `1902596`). **These latest changes still need Windows tests.** Next exact command and native provenance boundary in `Documentation/AFTERNOON_PHYSIOTHERAPY_MEDICAL_DEFERRAL_POLICY_20261115.md`. Do not run Excel yet; no synthetic integrated native candidate has been verified. No source workbook, MASTER or frozen CC changed.

## 2026-11-15 — 49-pass Windows source gate; native synthetic candidate NOT FOUND

Operator confirmed **49 passed in 9.22s** for the five targeted afternoon modules:
- `Tests/test_afternoon_minimal_native_installer.py`
- `Tests/test_afternoon_patient_readonly_vba.py`
- `Tests/test_afternoon_patient_form_state.py`
- `Tests/test_afternoon_patient_bridge.py`
- `Tests/test_afternoon_native_preflight.py`

This confirms the latest source changes, including accurate session wording, CRLF/LF normalization, designer-access fail-closed checks, macro auto-execution disablement and expanded MASTER/formula snapshots. It is still **source test evidence only**, not native Excel save/reopen or UI acceptance.

A read-only repository inventory found only one tracked XLSM: `Rehab_Center_System_v27_1.xlsm`. Its tracked baseline audit reports 90 patient records and identifies it as a populated clinical workbook. It is explicitly **excluded** as a native smoke source. No fresh synthetic integrated XLSM is currently tracked in the repository.

The H10 helper `prepare_h10_synthetic_only_source.py` isolates synthetic history-ledger rows in a demo copy; it does **not** sanitize the PATIENTS registry and all other workbook sheets. Therefore it must not be represented as a synthetic-only patient workbook or reused for this patient-form native smoke without a separate, comprehensive provenance proof.

### Current safe state and next action

- Source regression gate: **GREEN, 49 passed in 9.22s**.
- Native candidate provenance: **BLOCKED / none identified**.
- Native Excel installer: **NOT RUN**.
- Real source workbook, populated canonical workbook, frozen H10 CC, MASTER and patient data: **untouched by this work**.

Do not run the native installer or preflight against the tracked populated workbook merely because its XLSM structure is valid. Next step is to identify or deliberately create a fresh integrated disposable workbook whose entire patient roster and all relevant sheets are demonstrably synthetic, while retaining the exact compatible `PatientProgramRuntime` and `frmPatientScheduling` components. If no such candidate exists, build a dedicated synthetic fixture using a reviewed data-generation/scrubbing design first; do not sanitize or repurpose the populated canonical workbook ad hoc. Once provenance is established, run structural preflight, then use a never-before-existing output path with the minimal installer only. Preserve any failed output and never retry in place.

## AUTHORITATIVE SCOPE CORRECTION: full DIOMIL synthetic integration workbook (2026-11-15)

The target is **one complete, integrated DIOMIL test workbook**, not an afternoon-only XLSM or a standalone patient-panel test. The afternoon functionality is one component within the full application and must be integrated into the same whole-program test artifact.

### Required shape of the test artifact

- Preserve the full current application shell, workbook structure, VBA modules/forms, menus/navigation, buttons, formulas, named ranges, validations, formatting, protection rules, settings/configuration and all already-integrated workflows that belong to the current application baseline.
- Use a **fully synthetic patient and staff cohort** throughout every patient-bearing or roster-bearing source: patient registry, inpatient planner, outpatient schedules, weekly-slot overlays, pool/robotics/psychology/other treatment sources, attendance/history ledgers, and any related identity/assignment/event tables. Every cross-sheet ID reference must reconcile. Do not leave real patient names, IDs, schedules, therapist/student identities, notes or clinical details behind in less-obvious sheets, hidden sheets, names, cached values or VBA-embedded data.
- Include deterministic, varied synthetic scenarios so the full application can be exercised end to end: patient registration and editing, morning scheduling, pool, outpatient scheduling, afternoon physiotherapy (three columns: time/day/therapist, initially blank until synthetic PM scenarios are deliberately seeded), conflicts, patient/therapist absences and replacements, medical deferral (whole-day and time-scoped), return, program end/permanent discharge, therapist/student roster lifecycle, daily close/restore, history/statistics and management views wherever the current application supports them.
- Keep the established clinical semantics: afternoon conflict checks apply **only among afternoon physiotherapy slots**, not against the morning schedule; pool remains part of the morning programme; whole-day medical deferral cancels all treatments, while a time-scoped deferral affects only the relevant appointment; an ordinary morning physiotherapy deferral does not automatically cancel an independently staffed afternoon physiotherapy session.
- Test the complete integrated artifact through source gates, a fresh native Excel copy/save/reopen proof, independent read-only audits, and a staged manual end-to-end acceptance sequence. A green Python suite or an afternoon-only preview is not whole-program acceptance.

### Provenance and build constraints

- Do not use the tracked populated Rehab_Center_System_v27_1.xlsm, any real clinical workbook, frozen H8/H10 evidence, accepted/frozen smoke candidates, or production MASTER as a write target.
- Existing H8/H10 synthetic history proves only the history scopes explicitly verified. verify_h8_synthetic_history.py checks that demo history rows reference IDs in the current registry; it does **not** prove that every current registry identity and every other patient-bearing sheet is synthetic. Therefore neither a history-verifier PASS nor a _DEMO_ filename alone certifies a whole-workbook synthetic roster.
- Do not run build_afternoon_minimal_panel_preview.py as the end goal. That installer is a narrow, read-only afternoon-panel experiment and cannot satisfy the full-program objective by itself.
- First audit the complete workbook's data-bearing surfaces and VBA dependencies; then create a new, deterministic, fully synthetic integrated fixture while preserving the full application structure. Use a fresh, never-before-existing output path for every native attempt. Freeze every failed native artifact; never retry, repair or overwrite it in place.
- If no safe method exists to replace all patient/staff data while retaining all application components, stop and design/test a dedicated whole-workbook synthetic fixture builder. Never improvise by deleting rows or sanitizing a populated workbook ad hoc.

### Current checkpoint

The latest operator-reported afternoon source gate is **49 passed in 9.22s**. This is a green source-level checkpoint for the five targeted afternoon modules only. It does not prove the full DIOMIL workbook, native Excel integration, or manual acceptance. No native afternoon-only installer was run. The previous note about merely locating a workbook with frmPatientScheduling is superseded by this whole-program requirement.


## 2026-11-15 — Evidence-based baseline matrix and remaining scope clarification

Created `Documentation/INTEGRATED_TEST_BASELINE_MATRIX_20261115.md` after reviewing the H2-H8 acceptance checkpoints, H8 dashboard feedback, H10 therapist chart requirements, `STATISTICS_HISTORY_DESIGN.md`, `AUTHORITATIVE_RESUME_20261112.md`, and the current afternoon branch handoff.

Key distinction: most core daily mechanisms have substantial operator-confirmed native evidence (daily absence Apply/Restore, day close/amendment, therapist and patient session history, contextual day save, integrated reports). H8 dashboard artifact BL is manually accepted for its specifically recorded UI scope. This does **not** mean every analytics feature is complete. The patient 15-day progress/evaluation workflow remains design-only. H10 therapist charts/management have partial native/source evidence and later visual follow-ups; genuine therapist absence/working-day history is unavailable. Other explicitly open mechanisms remain global multi-absence optimization, permanent recurring-change native write/rollback/UI, real-source native importer/admission, and final worksheet protection classification. Afternoon read-only UI is source-green at 49/9.22s, but has no native Excel acceptance or save path.

The matrix records exact accepted/frozen artifact names and scope boundaries, and is the guide for selecting component references when building the single full-application synthetic test workbook. Frozen proof files are evidence only, never writable build targets. No workbook was opened or modified in this documentation review.


## 2026-11-15 — Full repository regression: 1,806 passed; stale VBA-verifier fixture corrected

Operator uploaded the complete Windows pytest log `DIOMIL_TEST_FULL_20261115_161242.txt`. It records:
- 1,808 tests collected.
- **1,806 passed, 1 failed, 1 skipped** in 36.72s.
- 27 warnings.
- Skip: `Tests/test_afternoon_sheet_preview.py:68`, symlinks unavailable on this Windows environment.
- Sole failure: `Tests/test_patient_registration_scheduling_slice.py::test_patient_program_vba_verification_accepts_only_new_runtime_and_form`.

### Root cause

The implementation's `_verify_patient_program_vba()` correctly enforces the integrated afternoon read-only panel contract: form markers `RefreshAfternoonReadOnlyPanel`, `lblAfternoonState`, `Me.Height = 665`; runtime markers `LoadPatientAfternoonState`, `afternoon-state-vba`; and the actual `lblAfternoonState` designer control. The failing test's fake VBA components only represented the older morning-only form/runtime and had no Designer.Controls implementation. Thus the test fixture was stale after the PM panel was integrated; the log does not show an application runtime failure or a native Excel failure.

### Correction committed, not yet rerun

- `dc4e331`: updated the synthetic fake components to include the current PM form/runtime markers and designer label; added a negative regression proving that a missing designer label still fails closed.
- `f30c32b`: clarified the verifier comment to describe the PM panel as part of the integrated form contract.

No application installer logic or patient/workbook data was changed. No Excel workbook was opened or modified by this test-fixture correction. The full suite remains **not yet green** until the operator reruns it.

### Next commands

First run the focused test:

```powershell
git pull --ff-only origin work/afternoon-medical-scope-20261115
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
$env:PYTHONPATH = (Join-Path (Get-Location).Path "Python")
python -m pytest Tests/test_patient_registration_scheduling_slice.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Patient registration scheduling-slice test failed" }
```

If green, rerun the complete suite and preserve the full output to TXT only because this is a large result:

```powershell
$log = Join-Path $PWD ("DIOMIL_FULL_REGRESSION_{0}.txt" -f (Get-Date -Format "yyyyMMdd_HHmmss"))
python -m pytest -ra --tb=long *> $log
$testExitCode = $LASTEXITCODE
"EXIT CODE: $testExitCode" | Add-Content -LiteralPath $log
Get-Item -LiteralPath $log | Select-Object FullName, Length
Get-Content -LiteralPath $log -Tail 25
if ($testExitCode -ne 0) { throw "SAFETY STOP: Full regression suite failed; inspect the TXT report" }
```

The `*> $log` redirection captures PowerShell success/error streams without Transcript. Capture `$LASTEXITCODE` immediately after pytest, before running other commands.


## 2026-11-15 — FULL REPOSITORY REGRESSION GREEN AFTER FIXTURE UPDATE

Operator reran the full suite after pulling the focused-test fixture correction.

- Full command: `python -m pytest -ra --tb=long`
- **1,808 passed, 1 skipped, 0 failed** in **30.54s**.
- **EXIT CODE: 0**.
- Skip: `Tests/test_afternoon_sheet_preview.py:68`, because symlinks are unavailable in the current Windows environment.
- 26 warnings were reported. They include Python 3.14/openpyxl ZipFile deallocator warnings and an openpyxl Data Validation extension warning in the existing daily-input baseline audit. They did not fail the suite and should be assessed separately; do not perform broad cleanup or modify workbook files merely to silence warnings.

The previous section titled “Correction committed, not yet rerun” is now superseded: the focused test passed **8 passed in 2.66s**, and the complete suite is now green. The stale fake VBA component fixture was updated to include the integrated afternoon panel contract and a negative test for a missing designer label.

This is a **source regression GREEN** checkpoint only. It is not native Excel save/reopen proof, full integrated workbook provenance proof, nor manual end-to-end acceptance. No Excel workbook was opened or modified during this source-test correction and regression run.

### Next safe project phase

Proceed with the **full DIOMIL synthetic integration workbook** plan, not an afternoon-only preview. The immediate engineering task is a read-only architecture/data-surface audit of the current compatible application baseline: identify the exact workbook shell/component source and inventory every patient/staff-bearing sheet, hidden/veryHidden surface, named range, formula/cache, VBA component and linked identity/assignment/history table. Then design a deterministic synthetic roster and prove full-workbook synthetic provenance before any native installer or Excel write operation. Keep the accepted/frozen H2-H8 artifacts and populated operational workbook immutable.


## 2026-11-15 — Workbook manifest inspected; H10 candidate triage, no workbook selected

The operator supplied and the project reviewed `DIOMIL_WORKBOOK_MANIFEST_20261115_162813.txt`.

- Manifest total: **337 workbooks** = **336 .xlsm + 1 .xlsx**.
- The inventory is metadata-only: full paths, names, sizes and last-write times. The manifest explicitly states **NO WORKBOOK OPENED OR MODIFIED**.
- The list contains multiple generations (H5–H10), history/demo artifacts, older master/tool-bar smoke workbooks, and forensic recovery-lineage files.
- Most recent named H10 artifacts in the manifest:
  - `Excel/previews/UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm` — 629,797 bytes; 12 Nov 2026 23:40:58.
  - `Excel/previews/UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm` — 622,070 bytes; 12 Nov 2026 23:16:38.
  - `Excel/previews/UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm` — 731,415 bytes; 12 Nov 2026 23:10:08.
  - `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm` — 731,415 bytes; 11 Nov 2026 01:14:02.
- `UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm` is the newest H10-named candidate by manifest timestamp, **not an approved integration baseline**. Filename, size and timestamp do not prove workbook content, synthetic-only provenance, completeness, or acceptance status.
- No workbook has been selected, opened, modified, migrated, or designated as the complete synthetic integration base. Preserve the populated clinical baseline and all accepted/frozen artifacts.

Regression evidence must be kept distinct:
- The user-provided terminal tail reports **1808 passed, 1 skipped, 26 warnings in 30.54s; EXIT CODE: 0**.
- The separately uploaded `DIOMIL_TEST_FULL_20261115_161242.txt` records an earlier/different run with **1 failed, 1806 passed, 1 skipped, 27 warnings in 36.72s**. Its failure is `Tests/test_patient_registration_scheduling_slice.py::test_patient_program_vba_verification_accepts_only_new_runtime_and_form`, reporting missing afternoon form/runtime markers and the read-only label control.
- These are two distinct artifacts/results; do not merge them or claim the uploaded failing report is green. The exact full path/name and complete contents of the successful `DIOMIL_FULL_REGRESSION_...` report still need to be matched to the supplied green terminal tail before it is treated as the authoritative full-regression artifact.

Next: finish metadata classification and cross-check the three leading H10 candidates against existing acceptance/provenance documentation. Only then nominate a candidate for a controlled, read-only content inspection. Do not perform any workbook write, native Excel open/save, operational migration, or patient-data action as part of this selection stage.


Cross-reference to the pre-existing acceptance matrix: the whole-workbook synthetic fixture is still **NOT CERTIFIED**; the tracked `Rehab_Center_System_v27_1.xlsm` is a populated clinical baseline and is explicitly excluded. Existing H8/H10 synthetic-history verification covers only its documented history scope and does not establish that every registry, schedule, hidden sheet, cached value, identity or embedded source in a candidate is synthetic. The H10 dashboard lineage is documented as partial/not fully accepted. Therefore none of the four newest H10 candidates may be promoted to a whole-program synthetic source solely from its name, timestamp, or H8/H10 history evidence.

Specific manifest traps and references:
- `UNIFIED_H10_DEMO_SYNTHETIC_ONLY_20261109_CB.xlsm` must **not** be treated as a fully synthetic whole-workbook fixture. The documented helper isolates synthetic history-ledger rows but does not sanitize the PATIENTS registry and all other patient-bearing sheets.
- `UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm` belongs to the frozen H10 therapist lineage; preserve it unchanged. The separate `UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm` is a different file and its name alone does not prove acceptance or suitability.
- `UNIFIED_H8_DEMO_HISTORY_20261109_CA.xlsm` is a history demonstration artifact, not proof of a complete synthetic application roster.
- The sole `.xlsx` entry is `DIOMIL_MANAGEMENT_BY_DEMO_20261108.xlsx`; its filename does not establish that it has passed the independent privacy/export audit required for a shareable management-only deliverable.

## 2026-11-15 — Read-only whole-workbook structure auditor added

Added:
- `Python/tools/audit_integrated_workbook_structure.py`
- `Tests/test_audit_integrated_workbook_structure.py`

Purpose: non-identifying architecture inventory for one or more XLSM/XLSX candidates. It uses ZIP metadata plus two openpyxl read-only passes (formula view and cached-value view). It reports workbook SHA-256 and size, ZIP part categories, VBA project size/hash, defined-name count, worksheet names/visibility/dimensions, non-empty cell counts, formula counts, cached formula-result counts, and broad schema role hints for patient/staff/schedule/history/afternoon/pool/robotics/psychology/registry surfaces. It never prints cell values, formula text, cached values, patient/staff identifiers or clinical notes. It verifies the source file hash and size are unchanged after each audit. Conservative scan caps return exit code 3 and explicitly mark the inventory incomplete rather than silently accepting a partial scan.

This is a **source-level read-only file inspection**, not native Excel COM inspection. It does not enumerate VBA component names/UserForm controls or prove the synthetic provenance of cell values. VBA is currently represented only by presence, byte length and SHA-256 of `xl/vbaProject.bin`; a separate read-only COM component inventory remains a later step.

### Operator execution gate

After pulling the latest branch, run the focused tests first:

```powershell
git pull --ff-only origin work/afternoon-medical-scope-20261115
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
$env:PYTHONPATH = (Join-Path (Get-Location).Path "Python")
python -m pytest Tests/test_audit_integrated_workbook_structure.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Structure auditor tests failed" }
```

If focused tests pass, inspect only the four H10 candidates from the metadata manifest. The script reads files through ZIP/openpyxl read-only APIs; it does not launch Excel or save workbooks. Save this larger output to TXT:

```powershell
$log = Join-Path $PWD ("DIOMIL_H10_STRUCTURE_{0}.txt" -f (Get-Date -Format "yyyyMMdd_HHmmss"))
python Python\tools\audit_integrated_workbook_structure.py `
  "Excel\previews\UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm" `
  "Excel\previews\UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm" `
  "Excel\previews\UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm" `
  "Excel\previews\UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm" *> $log
$auditExitCode = $LASTEXITCODE
"EXIT CODE: $auditExitCode" | Add-Content -LiteralPath $log
Get-Content -LiteralPath $log -Tail 35
if ($auditExitCode -ne 0) {
    throw "SAFETY STOP: One or more workbook structure audits need review; upload the TXT."
}
```

If any candidate is missing, corrupt, or exceeds a scan cap, the combined run is nonzero by design. Do not change the candidate paths, repair the file, or substitute a different workbook without reviewing the manifest first. The four candidates remain unselected and are not authorized for any write/native installation. The tracked populated clinical baseline and all frozen acceptance artifacts remain excluded.


## 2026-11-15 — Full regression after integrated workbook structure auditor

Operator supplied the complete report `DIOMIL_FULL_REGRESSION_20261115_164649.txt`.

Authoritative result from this exact report:
- Collected: **1,814 tests**
- Passed: **1,813**
- Failed: **0**
- Skipped: **1** — `Tests/test_afternoon_sheet_preview.py:68`, reason: symlinks unavailable on this Windows environment
- Warnings: **26**
- Duration: **39.46s**
- Process exit code: **0**

The report confirms `Tests/test_audit_integrated_workbook_structure.py` ran as part of the full suite and passed all five tests. The separately executed focused run had also reported **5 passed in 2.20s**.

This establishes source-level Python regression GREEN for this revision. It does **not** establish native Excel acceptance, workbook candidate provenance, or whole-application synthetic integration.

The uploaded artifact contains only the full regression output. No `DIOMIL_H10_STRUCTURE_*.txt` report has yet been received, so no conclusion is recorded about the four H10 workbook candidates. They remain unselected and untouched.

Next operator action: run the already documented four-candidate read-only structural audit only (do not rerun the full regression), then upload `DIOMIL_H10_STRUCTURE_*.txt`. Review candidate worksheet visibility, data-bearing surfaces, formulas/cached-result coverage, package parts and VBA project fingerprints before any candidate is nominated. Keep the tracked populated clinical baseline and all frozen acceptance artifacts excluded.


## 2026-11-15 — H10 structure audit invocation stopped by PowerShell stderr policy; retry command corrected

The first four-candidate invocation produced `DIOMIL_H10_STRUCTURE_20261115_164733.txt` containing only `EXIT CODE: -1`. The console shows that PowerShell raised `NativeCommandError` when openpyxl emitted the non-fatal warning `Data Validation extension is not supported and will be removed`. The shell had `$ErrorActionPreference = "Stop"`, so native Python stderr interrupted the invocation. This is **not evidence that the structural auditor found a corrupt workbook or failed its structural checks**; no complete audit output was produced.

The warning is emitted by openpyxl while reading legacy Excel data-validation extensions. The auditor uses read-only workbook loading and never saves the workbook. Do not interpret this warning as a workbook modification.

### Corrected operator command (no tests need rerunning)

Use a fresh report filename and temporarily set `$ErrorActionPreference = "Continue"` only around the native Python command, while keeping `*> $structureLog` to capture stdout and stderr. Restore the previous preference afterwards and read the actual Python `$LASTEXITCODE`:

```powershell
$structureLog = Join-Path $PWD (
    "DIOMIL_H10_STRUCTURE_{0}.txt" -f
    (Get-Date -Format "yyyyMMdd_HHmmss")
)

$previousEAP = $ErrorActionPreference
try {
    $ErrorActionPreference = "Continue"

    python Python\tools\audit_integrated_workbook_structure.py `
      "Excel\previews\UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm" `
      "Excel\previews\UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm" `
      "Excel\previews\UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm" `
      "Excel\previews\UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm" *> $structureLog

    $structureCode = $LASTEXITCODE
}
finally {
    $ErrorActionPreference = $previousEAP
}

"PYTHON EXIT CODE: $structureCode" | Add-Content -LiteralPath $structureLog
Get-Content -LiteralPath $structureLog -Tail 45
Write-Host "STRUCTURE REPORT: $structureLog"
Write-Host "PYTHON EXIT CODE: $structureCode"

if ($structureCode -ne 0) {
    throw "SAFETY STOP: Structural audit did not complete cleanly; upload the full TXT."
}
```

Only this read-only structure audit needs to be rerun. Do not rerun regression, do not suppress all Python warnings inside the audit tool, do not open or save the candidates in Excel, and do not change candidate paths. The four workbooks remain unselected and untouched.


## 2026-11-15 — Four-candidate H10 read-only structural audit completed; only final-candidate tail received

Operator reports successful completion of the four-file invocation and supplied the tail of `DIOMIL_H10_STRUCTURE_20261115_165132.txt`:
- Python exit code: **0**
- `ALL CANDIDATE STRUCTURE AUDITS COMPLETE`
- `SOURCE HASH UNCHANGED: YES`
- `NO WORKBOOK WAS MODIFIED`

The visible tail is the final candidate block in the invocation order, namely `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm`. Its visible structural metrics:
- 25 worksheets; 36,883 scanned cells; 5 defined names.
- VBA project: 1,305,600 bytes; SHA-256 `285b7f4aa20a195535d300928f26b2884255797c1817d4f2a7e32ac82b4033b9`.
- Package: 11 drawings, 2 charts, 1 shared-strings part, 2 VML drawings; no external links, connections, query tables, pivots, slicers, ActiveX, embeddings or custom UI reported.
- `PATIENT_PLANNER`: 2,745 formulas, 465 cached formula results.
- `MASTER_SCHEDULE`: 1,021 formulas, 549 cached formula results.
- `STATISTICS`: 43 formulas, 43 cached formula results.
- `PATIENT_HISTORY_REPORT` is empty (`A1:A1`); `OUTPATIENT_SCHEDULE` contains only its header row.
- `SESSIONS` is hidden; `_PY_LISTS`, `DAILY_CHANGE_LEDGER`, `THERAPIST_ATTENDANCE_HISTORY`, `FINALIZED_DAY_SNAPSHOTS`, `THERAPIST_DAY_HISTORY`, `PATIENT_SESSION_HISTORY`, and `DAY_HISTORY_EVENTS` include veryHidden/hidden data-bearing surfaces.
- The broad heuristic marked `_PY_LISTS` as a patient/staff surface because it found role words in the first 30 rows. Treat this as a schema hint only, not proof that the lookup sheet contains patient records.
- A low cached-result count does not prove formula corruption. It means the read-only package scan found fewer cached results than formula cells; actual Excel recalculation/display behavior requires a separate controlled native Excel check.

**Critical limitation:** the supplied console tail contains only the final candidate's worksheet block. The complete four-candidate report has not yet been uploaded/inspected. Therefore no cross-candidate comparison or selection is possible. The four workbooks remain unselected and untouched. No candidate is certified synthetic or approved as the integrated test base.

Next: obtain the full `DIOMIL_H10_STRUCTURE_20261115_165132.txt` file (not another tail excerpt), inspect all four candidate blocks, then compare their worksheet, formula/cache, package and VBA fingerprints against provenance/acceptance evidence. Keep all native Excel write/save operations and operational migrations prohibited at this stage.


## 2026-11-15 — Full four-candidate structural comparison; three distinct VBA projects

The complete uploaded report `DIOMIL_H10_STRUCTURE_20261115_165132.txt` was inspected, superseding the earlier interim note that only the final candidate tail had been received.

### Structural comparison

| Candidate | Whole-file SHA-256 | Size | Sheets | VBA bytes | VBA project SHA-256 | Distinctive sheet |
|---|---|---:|---:|---:|---|---|
| `UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm` | `4df997b6a5e5b0b56b37127ee00dd8710cc26c7c118f1742d58c9969bcbe7afa` | 629,797 | 26 | 920,576 | `8613575ee50826394f336e4f2fd864579f087a2b1e2da4fc9883582e54a1e800` | `RECURRING_ASSIGNMENT_IDS` A1:C180, 540 populated cells |
| `UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm` | `fa9765da7079137bcb1ff935c3d08bc84b409c8335f9cd719f3583b89e4fc67d` | 622,070 | 26 | 921,088 | `7742d872c953f2b026f66097f5a61df84ef18ac151b523e88e901f10bc5a0193` | `DIOMIL_NATIVE_PROBE` A1 only |
| `UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm` | `1bd5e58e905f91acb55e5a706cd8b4563b5a98c170a9ec60fe76c95617420b13` | 731,415 | 25 | 1,305,600 | `285b7f4aa20a195535d300928f26b2884255797c1817d4f2a7e32ac82b4033b9` | no extra sheet |
| `UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm` | **identical to preceding row** | 731,415 | 25 | 1,305,600 | **identical to preceding row** | byte-identical duplicate |

There are therefore **three distinct workbook/VBA fingerprints**, not four. The third and fourth candidates have identical whole-file SHA-256, not just identical VBA projects. They are byte-for-byte duplicates.

All four report 5 defined names, 11 drawings, 2 charts and 2 VML drawings; no external links, connections, query tables, pivot tables/caches, slicers, ActiveX, embeddings or custom UI were reported. The three structures share the same core 25-sheet application layout. Candidate 1 adds the recurring-assignment identity ledger; candidate 2 instead adds a one-cell native diagnostic probe.

Common formula/cache metrics:
- `PATIENT_PLANNER`: 2,745 formulas / 465 cached results.
- `MASTER_SCHEDULE`: 1,021 / 549.
- `STATISTICS`: 43 / 43.
- `PATIENTS`: 549 / 93.
- `OUTPATIENT_SCHEDULE` is header-only; `PATIENT_HISTORY_REPORT` is empty.
- `PATIENT_SESSION_HISTORY` has 523 rows; `THERAPIST_DAY_HISTORY` and `THERAPIST_ATTENDANCE_HISTORY` each have 151 rows; `FINALIZED_DAY_SNAPSHOTS` and `DAY_HISTORY_EVENTS` each have 26 rows.

Low cached-result counts are not by themselves proof of formula defects; Excel recalculation/display behavior requires a separate controlled native check. `_PY_LISTS` is a heuristic role-hint false positive unless separately shown to contain patient/staff rows.

The uploaded report ends with `ALL CANDIDATE STRUCTURE AUDITS COMPLETE`, Python exit code 0, `SOURCE HASH UNCHANGED: YES`, and `NO WORKBOOK WAS MODIFIED`. The initial openpyxl Data Validation warning was non-fatal and did not prevent the completed audit.

### Acceptance and selection boundary

The 2026-11-12 authoritative handoff records:
- CC as the trusted synthetic source and read-only native probe A as frozen;
- synthetic native Save/reopen A as frozen;
- recurring AssignmentID migration A as frozen, with 179 immutable IDs independently verified.

These are evidence/reference artifacts, not writable targets. The recurring-ID workbook has the extra identity sheet and is the best reference for that bounded migration proof; the native-write workbook is the reference for its separate synthetic Save/reopen probe; the CC source/probe pair is byte-identical. None is approved as the full synthetic integration workbook. The whole-workbook synthetic fixture remains NOT CERTIFIED because all patient/staff-bearing surfaces must be proven synthetic and consistently keyed.

### New read-only VBA inventory tooling

Added:
- `Python/tools/audit_vba_project_inventory.py`
- `Tests/test_audit_vba_project_inventory.py`
- `Documentation/H10_VBA_PROJECT_INVENTORY_READONLY_RUNBOOK_20261115.md`

The new native Excel inspector disables macros/events, sets calculation to manual, opens XLSM read-only, lists VBA component names/types/code-line counts and UserForm control names/types, prints no code/cell values/captions, deduplicates byte-identical files and verifies source hashes before/after. It does not save or edit workbooks. VBA project access failures or locked projects are hard stops; do not change Trust Center/AccessVBOM settings to force access.

**Test status:** the last full source regression (1,813 passed, 1 skipped, 26 warnings, exit 0) predates the new VBA inventory tool. The new focused tests and full regression after these commits are NOT YET RUN. Do not report them green until operator evidence is received.

### Next operator gate

Follow `Documentation/H10_VBA_PROJECT_INVENTORY_READONLY_RUNBOOK_20261115.md`: pull latest branch, run the two focused auditor test files, then full source regression, then the read-only native VBA inventory for the four manifest paths. The duplicate CC file will be skipped automatically. If Trust Center access is unavailable, preserve the stop and upload the TXT; do not change security settings. No native write, Save, migration, candidate selection or whole-workbook certification is authorized.


### VBA inventory implementation hardening after initial documentation

The VBA inventory was further hardened before operator execution:
- `audit_one` now verifies source hash/size after every attempted native inspection, including controlled failures; closes without saving; and sets Excel calculation to manual before opening to avoid open-time formula recalculation.
- Duplicate handling now preserves the original audit failure status rather than treating a duplicate of a failed candidate as green.
- An unavailable UserForm control type marks the inventory incomplete (exit 3).
- The runbook's focused pytest invocation now captures stdout/stderr to its own TXT under a temporary `$ErrorActionPreference = "Continue"`, then checks the actual Python exit code.

Relevant source/test commits: `4b24f64c` (inventory tool), `19b730c6` (tests), `19df00b2` (failure/hash/calculation hardening), `07f79294` (duplicate failure preservation), `7a1c01d6` (duplicate-status test), `c0b3f7c0` (UserForm type fail-closed). Runbook updates: `0613de1e`, `6ff8e043`, `21319114`.

Current source/test status remains **NOT RUN after these commits**. The prior 1,813-pass full regression predates this tool and must not be reused as its acceptance evidence. Latest code commit for the VBA inventory: `c0b3f7c0`; all later commits in this sequence update documentation only.


## 2026-11-15 — Project-wide delivery register

The consolidated, evidence-based project delivery report is `Documentation/PROJECT_DELIVERY_MASTER_REPORT_20261115.md`. It brings together the H2–H10 delivery evidence, Recovery track, outpatient/registration/recurring-change workstreams, real-source admission, afternoon scope, protection gates and remaining release blockers. It does not replace specialist proofs or change any frozen artifact. Use `Documentation/CURRENT_HANDOFF.md` for the exact next operator action.


## 2026-11-15 20:31 — H10 call-edge gate accepted; event/validator ownership narrowed

Primary operator artifact: `DIOMIL_H10_CALL_EDGE_BUNDLE_20261115_203111.txt`.

**Observed Windows results:**
- Focused tests: **38 passed in 1.94s**.
- Full repository regression: **1,854 passed, 1 skipped, 26 warnings in 31.08s**; no failures.
- The one skip remains `Tests/test_afternoon_sheet_preview.py:68`, because symlinks are unavailable in the Windows environment.
- Native read-only VBA write-surface audit completed for all three distinct H10 candidates. Each retained `ReadOnly=True`, macros/events disabled, `SOURCE HASH UNCHANGED: YES`, and `NO WORKBOOK WAS MODIFIED`.
- Each candidate still reports 1,569 static operation-pattern matches. Cross-candidate verifier: **GREEN**, three distinct workbooks, 44 nonempty component metadata records, 12 procedure-profile hashes and 9 candidate call-edge references. The pattern count is not a runtime write count.

**Call-edge detail (same in all three candidates):**
1. Five `ThisWorkbook` event calls: Open/Activate → `EnterApplicationShell`; Deactivate/BeforeClose → `ExitApplicationShell`; SheetActivate → `KeepApplicationShell`. These five calls were already matched at exact body-hash level to tracked `application_shell_vba.py::_EVENT_SPECS`.
2. `PATIENT_PLANNER.Worksheet_Change` has three branches, each referencing `CheckSingleAssignment` (native lines 16, 19, 22).
3. `modSchedulingConflict.ConfirmTherapistDoubleBooking` references `ConfigureConflict`.

The native component `Module11` declares `CheckSingleAssignment`, plus `BuildBusyMapsForCheck`, `GetPresentTherapists`, `GetTherapistLoad` and `GetSlotList`. Its 30 detected operation rows are worksheet references and cell-value/formula **accesses** only; no direct assignment or range/structure mutation candidate was detected in this component. Its literal worksheet references are `PATIENT_PLANNER`, `THERAPIST_ATTENDANCE` and `SETTINGS`. This supports classifying it as a read-side single-assignment/availability validation subsystem at the static-pattern level; it is not a complete control-flow proof.

`Module6` exposes `NormalizeTimeMS` and `NormalizePresenceMS`, with identical procedure fingerprints in the three candidates. No candidate VBA call-edge to either helper appeared in this report. This does **not** rule out formula/UDF references, external COM calls, or other invocation mechanisms not represented as a VBA identifier call.

**Next read-only refinement committed after this accepted bundle:**
- The auditor now searches for candidate references to *all* declared VBA procedures in every component with matched operation rows, rather than limiting those components to the two Module6 normalizers. This should reveal Module11's own helper call graph and other cross-module dependencies.
- The structural OOXML audit now counts worksheet-formula references to `NormalizeTimeMS` and `NormalizePresenceMS` without printing formula text, values, identities or cached values. Excel string literals are stripped before matching to avoid false positives.
- The one-command Windows gate now includes this formula scan on the same three frozen candidates and the focused regression for its new privacy-safe parser.

**Current status:** the just-reported 38/1,854 GREEN results validate the preceding revision, not the expanded call-graph/UDF-formula changes committed afterwards. Those newest changes require a fresh focused/full/native read-only gate. No frozen workbook has been modified or selected as a writable integration base.

Next product phase remains the whole-workbook demo. The real-patient source/review workbook and separate eligible pilot XLSM remain a distinct, operator-held admission gate. Do not merge real patient data into a synthetic fixture or treat the H10 candidates as writable targets.


## 2026-11-15 20:40 — expanded all-procedure call graph and formula-only UDF scan prepared

Following the accepted 20:31 bundle, two further **read-only** analysis improvements were committed:

1. `Python/tools/audit_vba_write_surfaces.py` now emits source-redacted `POSSIBLE_CALL_EDGE` candidates against **all declared VBA procedures** from every component with matched operation rows, not only the two Module6 normalizers. This is intended to expose Module11 helper calls and other cross-module edges. Edges are identifier references after quoted strings/comments are removed; they are not runtime execution proof. The synthetic tests now assert cross-procedure discovery and that the previous normalizer-only filter is absent.
2. `Python/tools/audit_integrated_workbook_structure.py` now counts formula references to `NormalizeTimeMS` and `NormalizePresenceMS` in the formula view, per sheet and per workbook, without printing formulas, values, cached results or identities. Quoted Excel string literals are removed before matching. Tests cover actual function calls and false-positive text constants.

`Scripts/run_h10_vba_call_edge_gate.ps1` was updated to include the new focused test file and run the read-only structure/UDF formula scan over the same three frozen H10 candidates. It requires 3/3 completed audits, unchanged source hashes and no-modification attestations, then adds the structure/UDF log to the single output bundle.

**Validation boundary:** these new commits are after the accepted 38-focused / 1,854-full result and have not yet been run by the operator. They must not inherit that earlier GREEN. The next local action is one execution of the updated PowerShell gate with Excel closed. The new script still does not save or modify any XLSM.

After this proof, proceed to the full synthetic integration workbook design/build. The real-source file named `DIOMIL_ΕΛΕΓΜΕΝΗ_ΜΕΤΑΦΟΡΑ_ΠΗΓΗΣ_ΠΡΟΣ_MASTER_20261112.xlsx` was not found among the currently available Project attachments; do not guess its local location or commit it. When the real-data admission milestone is reached, ask the operator to supply the reviewed source privately and follow `REAL_SOURCE_DEMO_WEEKEND_GATE_20261113.md`. The A:T column mapping already supplied in the conversation is retained as the operator's source-schema reference; the reclining-treatment replacement rule still requires the operator's fresh clinical instructions at the point of implementation.


## 2026-11-15 20:50 — latest operator gate and real-source demo intake

The expanded H10 call-edge gate is now **accepted**: 45 focused tests passed; full regression 1,856 passed, 1 skipped, 26 warnings; three distinct H10 candidates completed read-only VBA and structure audits with unchanged source hashes and no workbook modifications. See the 20:50 evidence appendix in `CURRENT_HANDOFF.md` and `PROJECT_DELIVERY_MASTER_REPORT_20261115.md`.

The next product milestone is one integrated Excel demo based on the operator's reviewed patient/treatment source. The two required private source/review workbooks are already available in the conversation context and have been inspected locally. Keep them out of GitHub. The source programme uses the supplied A:T mapping plus U/V afternoon/pool fields. Identity suggestions are not approvals; patient identity and source conflict holds remain fail-closed. No real-data import or integrated real-data XLSM is accepted yet.

Immediate engineering work: reconcile the source schema against the existing read-only trial admission/preflight/import-plan/weekly-projection modules; create a synthetic A:V source-shaped fixture; prove parser/projection roundtrip before implementing any native writer.


## 2026-11-15 — A:V real-source demo schema design

Added `Documentation/TRIAL_SOURCE_SCHEMA_AND_IMPORT_DESIGN_20261115.md` as the current source-to-demo design contract. It records the operator's A:T mapping, the additional U/V afternoon/pool fields, the boundaries of the existing read-only admission/import-plan/weekly-projection modules, and the required architecture for source alignment, patient registry projection, full recurring schedule projection, synthetic end-to-end tests and later native Excel acceptance.

Important unresolved rules are explicit rather than guessed: blank weekday semantics; missing A context handling; U/V operational scope; and fresh operator instructions for reclining replacement behavior at implementation time. The private identity review remains unapproved; no real-patient import or native integrated demo is authorized. Keep source workbooks and all patient-level facts outside GitHub.

 
## 2026-11-15 21:15 — source-alignment audit and cross-platform CI accepted

Added:
- `Python/rehab_excel/trial_source_alignment.py`: read-only comparison of original A:V programme rows, identity review rows and weekly source-cell references. It emits aggregate counts/safe blocker codes only and verifies both input hashes remain unchanged.
- `Python/tools/audit_trial_source_alignment.py`: local private-input CLI; never prints patient names, IDs, room/doctor values, raw source cells or local paths.
- `Tests/test_trial_source_alignment.py`: synthetic tests for exact provenance, identity/context mismatches, wrong source rows/cells, unsupported specialties, missing source times, reclining's time-only source reference, unchanged files and CLI privacy.
- `Documentation/TRIAL_SOURCE_SCHEMA_AND_IMPORT_DESIGN_20261115.md`: A:V field contract and complete source-to-demo architecture.

**GitHub Actions run 43751221120 — GREEN**, commit `94618fa6402c3cfbf028dbcc32b5f694377df754`:
- Focused synthetic safety: **200 passed** on Ubuntu and Windows.
- Full regression: **1,869 passed** on Ubuntu (15 warnings) and Windows (14 warnings).
- No failed or skipped tests in the reported test summaries.

A separate local/private cross-check of the currently uploaded source and review pair found matching patient source-row/name/context provenance and matching weekly source-cell references for the staged review rows. Some A-column ward/doctor contexts are blank and remain blank; no forward-fill was inferred. This check does not approve identities or prove the semantic correctness of proposed weekdays/times/providers.

**Still blocked:** every PatientID confirmation remains pending; suggestions are not approvals; source notes and overlap holds remain unresolved. No real-patient import, native writer or integrated real-data XLSM has been run or accepted. The new alignment CLI is read-only.

**Next engineering slice:** bind the original A:V source hash into the private import plan; build a complete patient-registry plus weekly-treatment projection and synthetic roundtrip; retain U/V as explicitly unmapped until their operational contract is decided. Before interpreting blank weekday cells, obtain the operator's rule. Do not enable import from the existing proposals.

 
## 2026-11-15 — operator decision: weekday-only schedule and blank day cells

Operator clarification: **there are no Saturday/Sunday treatments; the operating treatment week is Monday through Friday (ΔΕ–ΠΑ).** For source import interpretation, when a treatment's corresponding time/value is present but its weekday cell is blank, interpret that treatment as recurring Monday–Friday. Never generate Saturday or Sunday sessions. A missing treatment time/value means no session is created; do not create a weekday slot from a blank day cell alone.

Implementation must keep this as an explicit source-import rule (pass `implicit_daily=True` only for the relevant source mapping when a treatment value exists and its day cell is blank), rather than changing the general parser default for unrelated callers. Add synthetic regression coverage for blank-day + present-time => exactly ΔΕ, ΤΡ, ΤΕ, ΠΕ, ΠΑ and zero weekend entries; blank-time + blank-day => zero entries. Preserve explicitly supplied weekday patterns unchanged.


## 2026-11-15 — DEMO priority: source-bound patient registry + weekly programme (engineering checkpoint)

**Operator priority:** build ONE openable integrated practice DEMO for admission/discharge, patient/therapist absences and replacements, new therapists/students, restoring changes and day operations. Statistics, H9 attendance charts, 15-day patient progress and management analytics are subsequent/parallel, **not blockers for the first practice DEMO**. Do not start over with H2–H10 native proofs or repeat previously accepted gates without a code change or new evidence.

**Code delivered on `work/afternoon-medical-scope-20261115` after the already accepted 1,869-pass source-alignment CI:**

- `Python/rehab_excel/trial_source_weekday_projection.py`: pure, source-cell-preserving A:V row expansion. Populated clock + blank days maps to exactly ΔΕ–ΠΑ; blank clock creates no slot; explicit split weekdays/times retained; no weekends. The import-specific `implicit_daily=True` is never made a global parser default. Unsafe/incomplete inputs hold the entire source row, not a partial import. Reclining F and afternoon/pool U/V are **unmapped blockers**, not silently discarded. This is a proposed mapping only.
- `trial_import_plan.py`: optional `programme=` requires original source alignment and binds its SHA256 alongside review and eligible intake. The old two-input plan remains readable but **is not source-bound**; it may not be used by the new registry projection. A source-bound plan requires the programme again for `verify_sources` and blocks any changed/missing source.
- `Python/rehab_excel/trial_patient_registry_projection.py`: read-only `PATIENTS` A:E + optional type/MRN/doctor and separate `SourceContext` in-memory rows, with exact original A/B source row and review confirmation checks. Clinical `PatientType`, infectious yes/no, and any room/doctor/status must be independently provided by an authorized reviewer, never derived from names, section headings, ward/doctor context, or guessed formatting. Blank source context stays blank. Nothing writes patient data to GitHub.
- `Python/rehab_excel/trial_demo_source_projection.py`: combines that registry with existing `PROGRAM_WEEKLY_SLOTS` projection, requiring all weekly PatientIDs to exist in the explicitly classified inpatient registry. Outpatient weekly entries remain blocked under this inpatient-only schema rather than silently omitted.
- Synthetic tests: `Tests/test_trial_source_weekday_projection.py`, `Tests/test_trial_patient_registry_projection.py`, plus original programme SHA/legacy fail-closed cases in `Tests/test_trial_import_plan.py`. Tests use invented identities and do not open real source workbooks.

**Boundary:** This is a read-only, source-level implementation milestone; it is **not yet a native XLSM importer, integrated practice workbook, confirmed real patient migration, certified operational demo or clinical-data approval**. Do not use frozen H10 source/proof workbooks as writable destinations. CI result for each new commit must be confirmed separately; the older 1,869/200 GREEN cannot be inherited by new changes.

**Next development sequence:** independent source-bound projection fixture and exact weekly/registry reconciliation -> eligible disposable native workbook writer and independent Windows Excel readback -> integrate the already existing admission, discharge, replacement, therapist/student registration and in-session UX within the same file -> operator practical scenarios. Actual reviewed source and identity approval stay private; no approval means no real patient import. Keep demo repeatable via a clean, frozen starting copy. Historical resume/test instructions above this appendix remain chronology only where contradicted by this newer checkpoint.


## 2026-11-15 — DEMO A:V source versus admitted weekly parity GREEN

**Priority remains one integrated practice DEMO first**, covering patient admission/discharge, absences, replacements, new therapists/students and daily operations. History, H9/H10 statistics, 15-day patient progress and management reporting are later/parallel; they are not prerequisites for the practice workflow.

**Delivered:** `Python/rehab_excel/trial_demo_source_reconciliation.py` independently reconstructs every proposed weekly entry from the original A:V programme via `trial_source_weekday_projection.preview_source_weekdays`. For each explicitly confirmed patient identity, it compares the complete multiset of (PatientID, treatment, weekday, time, provider, source-cell) against `TrialImportPlan.entries`, rejecting missing/extra/changed sessions. This catches an important limitation of the earlier source-alignment audit: correctly pointing to C4 did not prove that the staged clock/day/provider were correctly copied. Blank weekdays + populated time expand to exactly ΔΕ, ΤΡ, ΤΕ, ΠΕ, ΠΑ. No sessions are created without time. If any F reclining or U/V afternoon/pool source fact is not mapped, or any supported cell is ambiguous, the entire patient row is held rather than imported partly.

**Integrated gate:** `trial_demo_source_projection.project_trial_demo_sources` now checks this exact source parity **before** combining PATIENTS and PROGRAM_WEEKLY_SLOTS rows. Synthetic acceptance tests added to `Tests/test_trial_patient_registry_projection.py`: source blank-day five-weekday parity, changed time under correct source-cell reference, blocked unmapped afternoon, and existing combined source/registry/weekly synthetic roundtrip. No real clinical data, native write or VBA modification was made.

**Evidence:** GitHub Actions `43758856408`, code commit `ba001d35459732724ca2c9be7f51b3864720d6d7`, completed **all four Windows/Linux synthetic and full regression CI jobs successfully**. An intermediate code-only commit before the synthetic fixture was updated had a red CI run; that intermediate result is superseded by the green `ba001d35` run. Do not rerun this accepted source gate merely for reassurance. It is not native Excel acceptance.

**Known boundary / precise next implementation:** only source-bound read-only projection and reconciliation exist, not the requested runnable XLSM. A native writer requires a fresh eligible **empty operational demo shell** and independent Excel Save/Close/Reopen, ensuring the old identities, frozen H10 artifacts and history remain untouched. Since `PATIENT_PLANNER`/MASTER is visual single-slot oriented while `PROGRAM_WEEKLY_SLOTS` supports multiple distinct day/time placements, the writer MUST expose complex weekly rows without compressing them to an incorrect single time. Confirmed private PatientIDs, clinical classification and holds/shared-provider approvals remain mandatory before importing real patient records. Target one independent practice workbook, not another analytics prototype.


## 2026-11-15 — Private clean-shell native DEMO seeding bridge

**Immediate delivery goal remains a single runnable practice workbook** for patient admission/discharge, absences, therapist replacements, new therapist/student registration and daily operations. Statistics/15-day progress remain subsequent/parallel work. Historical H2–H10 accepted proof artifacts remain frozen and are NOT the write destination.

**Implementation added**:
- `Python/tools/preflight_trial_excel_sources.py`: opt-in `allow_empty_demo_shell=True` permits ONLY an otherwise eligible macro-enabled intake containing **zero patients, zero protected history records** and exactly the `EMPTY_OR_MISSING_PATIENT_REGISTRY` readiness issue. Default preflight behavior stays unchanged. Any real patient registry, external workbook links, missing required operational sheet, malformed history or other issue continues to block.
- `Python/rehab_excel/trial_import_plan.py`: `empty_demo_shell=True` must be separately proved by preflight; `TrialImportPlan.empty_demo_shell` is not inferred and default remains False. An eligible real-source DEMO still requires independently confirmed IDs, zero review holds, zero overlaps and exact shared-provider approval.
- `Python/rehab_excel/trial_demo_native_seed.py`: guarded `seed_trial_demo_workbook` creates a unique **private output only outside a Git checkout**, from an eligible empty shell, through one isolated temp XLSM. It refuses existing output files, old patient/planner/weekly/other operational records, students, historical rows or source-hash changes. Real XLSM modifications use Excel COM, not openpyxl save. It writes PATIENTS, row-bound PATIENT_PLANNER identity formulas, granular PROGRAM_WEEKLY_SLOTS, and a full non-compressed DEMO_WEEKLY_VIEW; native Excel saves and closes before independent readback. The output is exclusively published only after verification, with no overwrite. It verifies the data read back by the actual `read_base_schedule` daily-scheduling source reader, protecting replacement-engine input against phantom/missing weekly slots. Optional mock backends are never considered proof of native Excel acceptance.
- Tests: `Tests/test_trial_demo_native_seed.py`, extensions in `Tests/test_preflight_trial_excel_sources.py` and `Tests/test_trial_import_plan.py`. These use synthetic fake VBA containers solely for structural rejects and no clinical identities.

**Explicitly NOT delivered/accepted:** no populated private real-source XLSM, no native Windows COM Save/reopen trial on the user's machine, no full UI buttons/workflow acceptance, and no patient-ID authorization. The clean shell has not been created/approved for this specific import. The legacy MASTER/PATIENT_PLANNER visual model is single-slot oriented and cannot correctly compress all multi-day/time treatment cases; DEMO_WEEKLY_VIEW preserves the complete schedule but is **not** a substitute for integrating all complex treatments into the familiar operational UI. Do not label this partial native bridge a finished practice application.

**Next true engineering gate** (not repetition of old H2–H10 tests): prepare a separately eligible EMPTY operational demo shell, bind original A:V/review/source-hashes and approved private clinical facts, perform a fresh Windows native seed on a never-existing private path, verify the workbook within Microsoft Excel and exercise admission/discharge, therapist absence and replacement, therapists/students and daily restore. Do not rerun already accepted 1,869+ synthetic history tests merely for reassurance; only new changes require scoped regression. See `Documentation/PRACTICE_DEMO_NATIVE_SEED_RUNBOOK_20261115.md`.


## 2026-11-15 — Production reader readback added to native DEMO seed

The native seed's independent post-save verification now also calls the production `read_patient_registry(stage)` parser and compares every imported PatientID, display name, room, infectious flag, status, inpatient/outpatient classification, hospital MRN and responsible doctor with the approved in-memory registry projection. This sits alongside the existing `read_base_schedule(stage)` comparison for every granular recurring treatment/day/time/provider. This closes a readback gap: matching worksheet cells alone did not prove that both production source readers could consume the native result.

Code commit: `702db942b5e9416344438f744efa7a6889dcc5e7`. This commit was made after the previously green `2b1c85bd` workflow; **do not claim the new reader-check commit has CI evidence until a run for this exact SHA completes**. No private source workbook, native Excel run, or operational UI acceptance was performed.


## 2026-11-16 — DEMO patient exits, day-effective read-only enforcement

**Delivered:** `Python/rehab_excel/patient_exit_source.py` provides an optional, strict `PATIENT_EXITS` four-column sheet contract (`PatientID`, `ExitKind`, `LastActiveDate`, `Reason`). The source reader validates the exact patient identity and registered inpatient/outpatient type, unique identities/events, supported discharge vs outpatient-end actions and native Excel/ISO/Greek dates. Missing sheet is backward compatible; malformed present sheet blocks the whole read. `preview_patient_exit_from_workbook` exposes the exact recurring base-entry IDs without writing or destroying clinical history. `read_effective_schedule_for_date` returns only date-eligible recurring entries and retains the original registry and plan unchanged. An exit's last active date is inclusive. There are no Saturday/Sunday treatment sessions.

**Operational integration:** `Python/tools/prepare_daily_input_in_place.py` now calls the pure `active_entries_on` with all approved `PATIENT_EXITS` **before** materializing that day's inpatient/outpatient sessions. A patient's permanent inpatient discharge and an outpatient's program end stop future daily bookings; neither is translated into an absence, cancellation, destruction of recurring assignments, or history rewrite. Existing workbooks without this optional sheet retain legacy behaviour. The isolated `trial_demo_native_seed.py` initializes an EMPTY `PATIENT_EXITS` ledger and independently verifies it after native save, refusing a shell carrying older patient-exit events.

**Synthetic tests** `Tests/test_patient_exit_source.py`, `Tests/test_prepare_daily_input_in_place.py` and `Tests/test_trial_demo_native_seed.py` check future/past date behaviour for both patient types, schema/date/identity failures, no phantom weekend session, read-only source preservation, and isolation of old exit facts. CI for the final post-documentation commit must be checked independently.

**Acceptance boundary:** This is a working read-only source model plus a daily-input integration gate, NOT a completed operator-facing discharge button, native lifecycle event save/rollback, date-effective MASTER census view or finished combined XLSM. Do NOT advertise discharge as operationally complete until the operator can preview, confirm, save/reopen and see consistent MASTER, daily programme and history in a fresh private candidate. Do not modify frozen H2-H10 artifacts or use real patient records in public GitHub.

**Next slice:** isolated, approved native Excel lifecycle-event transaction with preview/confirmation, rollback and independent reopen; then connect discharge and outpatient end to the existing management UI and update the MASTER active census and student/therapist lifecycle controls. Do not rerun previously accepted historical proofs just for reassurance.


## 2026-11-16 — DEMO patient exit button, preview, explicit confirmation and native seed integration

**Implemented (source + synthetic CI, not yet native operator acceptance):**
- `Python/rehab_excel/trial_demo_patient_exit_vba.py` installs a separately named **Εξιτήριο / Λήξη** button on the MASTER, preserving existing MASTER toolbar and `Πλήρες εβδομαδιαίο` button. It installs `modDemoPatientExit` with `DemoPatientExitAction` only on the isolated DEMO candidate. The macro refuses non-`_DEMO_` filenames or read-only sheets, requires exactly one authorized PatientID, validates the registered inpatient/outpatient type and the existing `PATIENT_EXITS` schema/IDs, requests an exact YYYY-MM-DD *last active day* and optional reason, previews the affected recurring entry count, and requires a default-**No** explicit confirmation. Only then does it append one patient-exit event, save in Excel and recheck the in-session sheet. If writing/save/validation fails, it attempts to clear the newly appended event and save the reversal; it must still be independently reviewed after any failure. Existing PATIENTS, PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS, outpatient source and finalized history are NEVER erased by this action. It does not silently equate an exit with a daily absence.
- `Python/rehab_excel/trial_demo_native_seed.py` now installs this new UI module and verifies the macro and button action via read-only Excel COM before publishing a **new isolated** candidate. The original source and frozen H10 proof files remain untouched.
- `Python/rehab_excel/patient_exit_source.py` now also offers `verify_saved_patient_exit`, an independently reopening **read-only** verification helper: confirms exact recorded kind/date and original recurring rows still exist, but those rows disappear for that patient after the last active day. This **is not automatically invoked by the live VBA macro**, whose immediate validation is in-session only.
- Synthetic tests in `Tests/test_trial_demo_patient_exit_vba.py` and `Tests/test_patient_exit_source.py` cover button wiring, repeatable module installation, confirmation guard, rollback markers, original recurrence preservation and wrong date/type rejection.

**Next operator/native gates:** seed a private fresh eligible XLSM using approved identities and actual Windows Excel; click exit and cancel, then confirm on a separate disposable case; Save, Close, Reopen and independently read back `PATIENT_EXITS` and subsequent DAILY_INPUT for the right effective date. The present MASTER census/visuals are **not automatically refreshed** by this new VBA action, and the macro explicitly warns the operator. Do not label the exit workflow end-to-end complete until those checks, active MASTER census and menu navigation are proven. Python/Windows CI is source regression evidence, not native Excel acceptance. No patient data must be committed to GitHub.


## 2026-11-16 — DEMO effective MASTER and live patient census bridge

**Implemented on `work/afternoon-medical-scope-20261115`**:
- `Python/rehab_excel/master_projection.py`: `build_master_projection(..., target_date=date)` optionally reads the validated `PATIENT_EXITS` ledger and excludes an inpatient from the projected **active MASTER census only after** their inclusive last-active date. Without `target_date`, legacy MASTER behaviour is unchanged. Patient registry and recurring schedules/history remain immutable. The preview fails closed on invalid dates or ledger identities.
- `Python/rehab_excel/master_projection_writer.py`: optional `target_date=` on `refresh_master_projection_in_place` with standard independent readback. This creates an explicit opt-in native MASTER regeneration path, **not yet invoked from the in-session DEMO discharge action**; do not claim automatic MASTER census refresh.
- `Python/rehab_excel/trial_demo_active_census.py`: a distinct, formula-backed `DEMO_ACTIVE_CENSUS` status view linked directly to PATIENTS and PATIENT_EXITS, with its own **Ενεργοί ασθενείς** button in MASTER and **← MASTER** back action. Date cell `H2` defaults to Excel `TODAY()` and can be changed to inspect past/future dates. Every patient remains visible with status `Ενεργός` or `Εξιτήριο / Λήξη` as of H2. Last active day is inclusive. PatientID lookup coerces IDs to text so new numeric registrations can match text-stored exit events. Formula column references follow the actual PatientType column. The workbook's `RefreshDemoActiveCensus` VBA extends source-linked formulas when new PATIENTS rows are registered; a blank row-2 template exists even with zero patients.
- `trial_demo_native_seed.py` installs this view and checks its formulas, button actions and VBA module in read-only native Excel COM, in the same isolated staged candidate as the existing weekly and exit buttons. `trial_demo_patient_exit_vba.py` invokes `RefreshDemoActiveCensus` before saving a confirmed exit, so a new patient's exit is reflected without deleting anything.
- Tests: `Tests/test_trial_demo_active_census.py`, additions to `Tests/test_master_projection.py` and `Tests/test_master_projection_writer.py`, covering inclusive dates, valid/invalid requests, immutable registry, dynamic formula IDs and future admission rows. All tests use synthetic identities only.

**Important status boundary:** Python CI must be checked for the final commit. The operator-facing in-session discharge action STILL does **not** automatically rebuild the canonical MASTER display (it now refreshes the separate DEMO_ACTIVE_CENSUS). The candidate has **not** been created from private approved patient workbooks or tested by the operator in native Windows Excel; no claim of operational acceptance. Do not change canonical MASTER automatically without native Save/Close/Reopen/rollback evidence. Complete admissions/replacements/staff/student lifecycle acceptance remains pending. No patient-identifying source or workbooks go to GitHub.

**Next priority:** safe in-session native MASTER census refresh of the chosen target date (without changing historical rows), followed by one executable private DEMO and full operator flows. Previously green H2-H10 proof checkpoints are frozen; do not rerun unrelated history/stats tests. `Documentation/PRACTICE_DEMO_NATIVE_SEED_RUNBOOK_20261115.md` is the operator safety runbook.

## AUTHORITATIVE LATEST RESUME 2026-11-16 — REAL-DATA BUSINESS DEMO

**Current work:** private actual-source reconciliation and first truly executable operator demo. **Status:** SOURCE CODE GREEN, REAL DATA NOT AVAILABLE TO CURRENT CONNECTOR, NATIVE REAL-DATA BUILD NOT YET RUN, ACCEPTANCE BLOCKED. Critical blockers in order: private current manual + approved identity/review/clinical facts, unresolved F/U/V semantics, eligible macro-enabled blank shell, private COM seed/reopen, exact manual-vs-Diomil weekday/time/provider comparison, operator absence/replacement/admission/discharge/staff/student and restore flows. The current MASTER census is not automatically changed by the exit VBA action; `DEMO_ACTIVE_CENSUS` is the separate date-linked view. Last 1.960-pass CI run `43769366651` is source regression only. Updated complete gap inventory: `Documentation/REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md`.


## 2026-11-16 — F/U/V read-only gate, 1,991 tests GREEN

**Concrete new gate, not a synthetic replacement for the user's real-data DEMO:** `Python/rehab_excel/trial_special_fields_audit.py`, `Python/tools/audit_real_manual_specials.py`, `Tests/test_trial_special_fields_audit.py` provide the first **single-source-only** private read-only inspection of actual manual A:V columns **F** (reclining, known 30-minute ΦΘ-related operation), **U** (legacy afternoon, no auto-import) and **V** (morning pool). No review/clinical approval/clean XLSM required for this *diagnostic* first command. It checks original source sheet/header, SHA-256 before/after, cached and raw Excel formula values (never omit formula-only cells), missing-patient source rows, time parseability, all counts and no PII emitted. The tool **never creates sessions, guesses F/V weekdays or imports old U**. It returns 0 if F/U/V truly empty (not whole source approval), 3 for pending real special records, 2 on safety stop. Exact local command, interpretations and privacy gates: `Documentation/REAL_MANUAL_SPECIAL_FIELDS_AUDIT_20261116.md`.

**Verified code evidence:** `95157af7dbb32c6cb8aca210c503ffbb7f63be17`, GitHub Actions `43804737124`, **1,991 passing pytest in both Windows and Linux**, all four full/synthetic CI jobs successful. This is not proof that the real private manual has been scanned or a working native Excel was built. **Real-data DEMO remains NOT DELIVERED.** F/V day/provider/duration-aware scheduling approval, U source scope and independently reviewed outpatient programme remain blockers. Next meaningful step is run the read-only audit against the operator-approved private CURRENT manual snapshot, capture only totals, finish explicit F/V mapping and standalone outpatient source, then eligible private native seed and full side-by-side weekday/operator acceptance. Frozen H2–H10 proof artifacts remain untouched.


## 2026-11-16 — Mandatory F/U/V source gate before real DEMO seed

`Python/tools/prepare_real_data_practice_demo.py` now calls `inspect_real_manual_special_fields(programme)` **before reading approved clinical values, building source plans or invoking native Excel**. Any populated F reclining, U legacy afternoon or V morning pool field (including Excel formula-only content with empty cache), or an orphaned source row, gives a privacy-safe **SAFETY STOP**. This ensures that even a stale review workbook cannot silently hide real original-source special therapies. F/V clock parseability is diagnostic only: **days/duration-aware scheduling and authoritative source treatment review are still required**. U remains expressly non-importable from the historical column; separately entered authorized afternoon appointments belong to their own programme. The standalone command `python Python\tools\audit_real_manual_specials.py --programme "<PRIVATE_CURRENT_MANUAL>.xlsx"` reports only aggregate counts and returns 3 for blocked real specials, 0 if no F/U/V cells are populated, 2 on structural safety failure. No original workbook or native XLSM was changed in the GitHub development environment.

**Tests:** `Tests/test_prepare_real_data_practice_demo.py` adds explicit refusal of preflight and native build before clinical approval/Excel on pending F/U/V/orphan formula cells, alongside `Tests/test_trial_special_fields_audit.py`. Verified integrated hard-stop code checkpoint `a9d2f0afd8b119b69a562475525d30d35d7cd8a3`: **1,993 tests passed on Windows and Linux, 4/4 CI jobs successful** in GitHub Actions run `43805000757`. This is source/synthetic regression evidence, not a real-manual scan or native Excel acceptance. Real private source inspection, source review, native Excel candidate and user acceptance remain **PENDING**. The new hard-stop is deliberate and must NOT be bypassed with invented patients or source omissions.

## 2026-11-16 — Existing MASTER content and formatting reused in real-data DEMO

**User clarification confirmed in source, NOT a new MASTER design:** `Python/rehab_excel/layout_contract.py` defines MASTER headers, treatment locations (D ΦΘ, E ρομποτικό, F πισίνα, G ανακλινόμενο, H εργο, I λογο, J ΕΦΑ, K ψυχολόγοι, L απογευματινό, M κατάσταση). `patient_program_master_render_vba.py` already implements `RefreshMasterPatientProgram`, `BuildTreatmentDisplay`: the actual treatment cell content is **clock (top line), weekdays (next line), optional approved provider (third line)**, wrapped and centered; `master_visual_style.py` owns existing colors, dimensions, header/identity styling, clinic banners. `PATIENT_PLANNER` has each matching `<treatment>_Ώρα`, `<treatment>_Ημέρες` and optional provider. These contracts are preserved rather than re-created.

**Integration defect discovered/targeted:** `master_projection_writer.py` must first sort admitted patients; its original one-cell formula templates, when used by the trial seeder, do NOT guarantee the already established multiline treatment display. New `Python/rehab_excel/trial_demo_master_display_bridge.py` reopens ONLY the disposable private staged `NATIVE_DEMO_STAGE.xlsm`, **requires** the already-installed `PatientProgramMasterRender.RefreshMasterPatientProgram` VBA module, calls it for each imported inpatient after the existing MASTER projection + visual style, and saves. It **does not install a duplicate formatter, change cell layout, modify the operational original or touch H2-H10 proofs**. Independent read-only `verify_private_demo_master_display` checks exact time, weekdays, optional provider and Excel WrapText for each losslessly represented (patient, treatment) in the initial trial; mismatches or a missing established VBA macro **fail closed** before publishing. The existing `DEMO_WEEKLY_VIEW` still shows all weekday/time variants where the legacy single-cell representation cannot show them losslessly. Import of actual source F/V/U special treatment fields is a SEPARATE unresolved input-admission contract; **none of the already supported treatment categories is prohibited**.

**Proof scope:** `Tests/test_trial_demo_master_display_bridge.py` checks original VBA column placements, full content/format order, sample persisted readback, deliberate tampering, missing/stale macro and seeder call order. CI for this latest commit is tracked separately. Native Windows/COM real-data candidate has **not** yet been executed. Required next actions are exact real manual source F/V/outpatient approval, private native seed and operator comparison, not another MASTER redesign.


## 2026-11-16 — Real outpatient source audit reuses existing application schema

**Current verified architecture:** Normal patient registration/program editor already writes `PATIENT_PLANNER` and uses `PatientProgramMasterRender.RefreshMasterPatientProgram` for the existing MASTER cell content. The new bulk real-data DEMO seed is a *different* initial-population path; it does not imply the old MASTER renderer was broken. Do NOT rebuild established cell formatting, controls or clinical treatment categories.

**Next separate real-data source bridge:** `Python/rehab_excel/trial_private_outpatient_audit.py` and `Python/tools/audit_real_outpatient_source.py` inspect only a PRIVATE, institution-approved current outpatient export in `.xlsx` form. They require the already-supported `PATIENTS` and `OUTPATIENT_SCHEDULE` sheets and their existing exact leading column headers. Reuse `read_patient_registry`, `read_outpatient_schedule` and `parse_day_pattern` to check outpatient identity/type/name consistency, Mon-Fri days, times, provider for ΦΘ, no robotic outpatient, per-weekday duplicate bookings, no formula-only or orphan source rows and SHA-256 read-only preservation. CLI emits only aggregate counts; never names/IDs/paths. `Tests/test_trial_private_outpatient_audit.py` uses only fictional private fixtures. **This is a diagnostic admission precondition, not an outpatient import or proof of completeness**. Full native outbound bridging from this separate approved source into the same private XLSM remains PENDING. Do not infer outpatients from the existing inpatient A:V review or omit them from the final pilot. Full command and schema: `Documentation/REAL_OUTPATIENT_SOURCE_EXISTING_SCHEMA_AUDIT_20261116.md`.

**Real workbook and operator acceptance status remains unchanged:** no current actual source files available in GitHub, no private native Excel produced or verified, outpatient source admission/merged seed and F/U/V approvals still open, 1:1 real manual comparison pending. Previous 2,002 test green code checkpoint `3cfdf61b` with GitHub run `43805735643` establishes the earlier MASTER bulk-display integration, not outpatient native acceptance. Check the new outpatient audit CI separately. Frozen H2–H10 acceptance files stay immutable.

 
## 2026-11-25 — DAILY_INPUT projection verifier progress

**Latest code/test HEAD:** `e7ce7526de2c000cff9410819267f73fdc6ffc79`  
**CI:** GitHub Actions `45657152050`, SUCCESS, all four jobs.
- Windows: 2848 passed, 35 warnings.
- Ubuntu: 2848 passed, 34 warnings.
- Both synthetic safety jobs passed.

Added a partial native MASTER readback diagnostic that checks Excel-evaluated room, patient identity and status against independent preflight facts after the existing saved-OOXML formula/schema audit. Its fake-COM regression is green. It is not actual Excel execution and does not complete PROJECTIONS_REOPEN.

Next work: native THERAPIST_DAILY saved-source extraction of immutable AssignmentID membership, then exact reconciliation of all affected therapist/day projections to the same DAILY_INPUT and authoritative ledger facts. Do not infer IDs from visible labels or occupied clock counts.

Current trust boundary: PREPARED and INPUT_AND_LEDGER are REPORT_ADAPTER_ONLY; PROJECTIONS_REOPEN and remaining phase evidence kinds are NOT_IMPLEMENTED. No trusted verifier attestation, positive transaction, Apply/Restore authorization or Gate 2 activation. Real native Excel and real-data operator acceptance remain pending.

 
### Therapist AssignmentID verifier source audit — 2026-11-25

Existing reusable source chain identified: immutable AssignmentID binding, inpatient/granular/outpatient schedule readers, dated session IDs, replacement facts and effective daily state. The visible THERAPIST_DAILY grid contains no AssignmentID, so the next reader must derive expected effective assignments from native-captured source facts and uniquely reconcile visible patient/provider/time occupancy. Ambiguous joins must fail closed. No observed AssignmentID reader or full PROJECTIONS_REOPEN adapter exists yet. See `DAILY_INPUT_PROJECTIONS_NATIVE_READBACK_DESIGN_20261125.md` §7.

 
### 2026-11-25 — Native THERAPIST_DAILY full-grid comparison primitive

Added a fresh-Excel-COM read-only diagnostic requiring explicit expected values for all 126 patient-grid cells and both provider header rows. It checks the fixed time grid, every cell value, formula/error rejection, Excel version, cleanup and unchanged source hash.

CI run `45658828780`, HEAD `71ff839699782615e9968d4213c9b8d42ea90bc6c`: Windows **2859 passed / 32 warnings**; Ubuntu **2859 passed / 35 warnings**; both synthetic safety jobs succeeded.

This is a fake-COM tested primitive, not actual Excel execution. The expected-grid generator and immutable AssignmentID observed-membership reader remain open. `PROJECTIONS_REOPEN` remains NOT_IMPLEMENTED; Gate 2 remains closed.

 
### 2026-11-25 — Complete THERAPIST_DAILY expected-grid builder

Added the 126-cell expected-grid builder using stable AssignmentID base facts, dated sessions/states and the existing patient-centric renderer. It derives expected active therapist assignment facts, handles student replacements, and rejects unstable IDs, duplicate display-name ambiguity and StudentID/TherapistID collision. Fixed the student provider final-render resolution bug and stale Student.student_number field references.

GitHub Actions run `45660810319`: Windows **2866 passed / 36 warnings**; Ubuntu **2866 passed / 32 warnings**; both synthetic safety jobs passed.

The builder uses caller-supplied source facts and is not yet a full native source/ledger verifier. It is not joined to the native full-grid reader in an operation-bound adapter. PROJECTIONS_REOPEN remains NOT_IMPLEMENTED; Gate 2 closed.

 
### 2026-11-25 — Composite native projection readback binding

Added a non-authorizing composite that binds the prior INPUT_AND_LEDGER native readback, independent MASTER preflight facts, the full expected therapist grid and fresh native MASTER/THERAPIST_DAILY readbacks to the same exact workbook SHA-256 and service date. It validates row/cell counts, provider headers, occupied-cell count, evidence metadata and workbook immutability.

CI run `45662463260`: Windows **2877 passed / 33 warnings**; Ubuntu **2877 passed / 35 warnings**; both synthetic safety jobs passed.

Still pending: independent native capture/verification of all source sheets, exits/recurring events, daily ledger and replacements; full MASTER treatment evaluated values; operation identity and trusted verifier attestation; report/receipt integration. This does not complete PROJECTIONS_REOPEN. Gate 2 remains closed.

 
### 2026-11-25 — THERAPIST_DAILY blank-slot compatibility

Native full-grid readback now supports intentionally unused blank provider headers, while rejecting occupancy beneath them and duplicate populated names within a block. All 18 headers and 126 patient cells remain checked. GitHub Actions run `45663881144`: Windows 2880 passed / 34 warnings; Ubuntu 2880 passed / 32 warnings; both synthetic safety jobs passed. No real Excel execution; PROJECTIONS_REOPEN remains NOT_IMPLEMENTED.

 
### 2026-11-25 — DAILY_INPUT source preflight and one-call native diagnostic

Added an explicit-date OOXML preflight assembling PATIENTS/SETTINGS, inpatient/outpatient recurring programme, stable IDs, effective recurring changes, exits, dated sessions, DAILY_INPUT, replacements, daily states, students, MASTER projection and full therapist grid. Added one-call native INPUT_AND_LEDGER + MASTER + THERAPIST_DAILY readback wrapper and aggregate-only Windows CLI. Exact source SHA-256/date/count bindings and source immutability are checked.

CI run `45667684716`: Windows **2897 passed / 29 warnings**; Ubuntu **2897 passed / 32 warnings**; both synthetic safety jobs passed.

Still not trusted native capture of all source sheets; shared-clock approvals are not authenticated; evidence objects lack operation-bound provenance; no phase report/receipt; full MASTER treatment/style readback remains open. Fake COM only. PROJECTIONS_REOPEN NOT_IMPLEMENTED; Gate 2 closed.

 
### 2026-11-25 — Native literal source-sheet capture

Added native read-only COM capture for all populated literal cells in the fixed source-sheet allowlist, with five mandatory sheets, optional extension sheets, formula/error rejection, typed OOXML/COM value comparison, fixed bounds and before/after workbook hash checks. The projection wrapper now composes source capture + INPUT_AND_LEDGER + MASTER + THERAPIST_DAILY.

CI run `45675024806`: Windows **2907 passed / 31 warnings / 45.12s**; Ubuntu **2907 passed / 31 warnings / 29.14s**; both synthetic safety jobs passed, including source Excel-version CLI output.

No real Excel or operational XLSM. This does not attest source provenance, authenticate shared-slot approvals, create operation-bound receipts, or complete PROJECTIONS_REOPEN. Gate 2 closed.

 
### 2026-11-25 — Expanded native MASTER formula/value scan

Native MASTER readback now checks the full 10-column formula block plus status formula, exact source links and all 11 evaluated cells per row. It compares infectious flag, room, patient/doctor identity and status; literal doctor identity is explicitly handled. Composite evidence binds exact formula/evaluated-cell counts.

CI run `45676238896`: Windows **2911 passed / 30 warnings / 45.81s**; Ubuntu **2911 passed / 33 warnings / 29.60s**; both synthetic safety jobs passed.

Treatment-related formula results are not yet compared to independent expected business values; formatting/style/package coverage and trusted operation attestation remain open. No real Excel. Gate 2 closed.

 
### 2026-11-25 — PATIENT_PLANNER formula bridge and MASTER formula result equality

Native source capture now allows only direct same-row PATIENTS links in PATIENT_PLANNER A:E and verifies native formula text plus evaluated result against literal PATIENTS cells. All other formulas/errors fail closed. Native MASTER checks all 10 formula results plus status against literal PATIENT_PLANNER source values and independently compares infectious flag, room, identity and status.

CI run `45677349897`: Windows **2916 passed / 30 warnings / 34.64s**; Ubuntu **2916 passed / 32 warnings / 28.98s**; both synthetic safety jobs passed.

No real Excel/operational XLSM. Remaining: independent treatment-value semantics, styles/package resources, trusted approval provenance, operation ID/report/receipt. Gate 2 closed.

 
### 2026-11-25 — MASTER expanded K/L boundary documented

The 13-column MASTER K (psychologists) and L (afternoon programme) cells are outside the current native projection verifier, which covers A:J and M status. Existing projection writer clears K/L and its test expects them blank; separate patient-form paths exist for psychology/afternoon. No change made. Green native A:J/M readback does not certify K/L. A dedicated source/display contract and verifier remain future work.

 
### 2026-11-25 — PATIENT_PLANNER formula compatibility and expanded MASTER schema

Native source capture accepts direct and exact blank-guarded same-row PATIENTS A:E formulas, matching `planner_identity_formulas()` and Excel's exact-empty behavior. Added integration coverage using a real OOXML package plus fake COM, and expanded 13-column MASTER status-M verification. K/L remain outside proof.

CI run `45679125582`: Windows **2922 passed / 30 warnings / 42.15s**; Ubuntu **2922 passed / 31 warnings / 29.86s**; both synthetic safety jobs passed. No real Excel/operational XLSM.

 
### 2026-11-25 — PATIENTS / PATIENT_PLANNER identity mirror validation

Native source capture checks all A:E identity cells for every populated patient row. Formula cells must match supported OOXML/native semantics; literal cells must exactly match PATIENTS. Wrapper requires mirror row count to equal preflight patient count.

CI run `45680015176`: Windows **2923 passed / 32 warnings / 44.62s**; Ubuntu **2923 passed / 29 warnings / 24.37s**; both synthetic safety jobs passed. No real Excel. Gate 2 remains closed.


## 2026-11-28 — PowerShell wrapper split: γνωστό failure pattern επαναλήφθηκε

Η schema comparison των τριών frozen H10 candidates δεν ολοκληρώθηκε. Ο operator transcript δείχνει ότι το σύνθετο PowerShell block διασπάστηκε σε ανεξάρτητες submissions: το finally εκτελέστηκε στο νέο prompt ως άγνωστη εντολή, το Start-Transcript παρέμεινε ανοικτό και το Move-Item απέτυχε λόγω file-in-use. Η μεταγενέστερη μεταβλητή FINAL_STATUS=B δεν αποτελεί αποτέλεσμα schema audit. **Κατάσταση σύγκρισης: PENDING / wrapper SAFETY STOP, όχι candidate B.**

Το ίδιο failure pattern είχε καταγραφεί ήδη στις 08/11/2026 (interactive continuation μετά από terminating throw, και απαίτηση ενιαίου & { ... }). Η οδηγία πλέον είναι υποχρεωτική: μακρά/κρίσιμα scripts αποθηκεύονται ως πλήρες μοναδικό .ps1 και εκτελούνται μία φορά με powershell.exe -NoProfile -ExecutionPolicy Bypass -File ...· σύντομα blocks δίνονται μόνο ως πλήρες & { ... } σε μία επικόλληση. Ποτέ χωριστά else/catch/finally, braces ή here-string terminators. Ποτέ μετακίνηση ενεργού transcript· πρώτα Stop-Transcript. Άμεσος έλεγχος κάθε $LASTEXITCODE, fail-fast στο πρώτο gate. Αναλυτικός κανόνας: Documentation/POWERSHELL_OPERATOR_EXECUTION_STANDARD.md και master guide §4.253.

Δεν τροποποιήθηκε κανένα frozen XLSM. Δεν επαναλαμβάνονται τα ήδη GREEN focused test (1 passed) και warning diagnostic (109 passed, 1 skipped).


## 2026-11-28 — Pending replacement inventory snapshot implementation

Added a pure read-only pending replacement inventory builder and synthetic tests. It derives all unresolved targets only from the exact immutable projection preflight states marked \`THERAPIST_ABSENT\`, validates complete SessionID-to-state identity joins, records separate counts for active/patient-absent/therapist-absent/replaced/cancelled states, binds operation source digest separately from current evidence workbook digest, and writes deterministic canonical JSON exclusively under a controlled evidence root.

Final GitHub Actions run **46161976361**, exact code/test HEAD \`bf8c6e34c71c45208f8312ff857aafe698cff07c\`: Windows **2958 passed / 28 warnings**, Ubuntu **2958 passed / 27 warnings**; synthetic safety jobs passed on both platforms.

The new component is not a native Excel verifier, phase-report adapter, workbook sheet, replacement decision or transaction writer. Provider options are not included. \`PENDING_DECISION_INVENTORY\` remains \`NOT_IMPLEMENTED\`; native source-capture/report binding is the next engineering step. No native Excel, real patient data, VBA or workbook mutation. Gate 2 remains closed.


## 2026-11-28 — PENDING_DECISION_INVENTORY phase-report adapter

Added a separate report adapter and strict inventory artifact reader. It reopens canonical inventory bytes under the evidence root, validates the inventory self-digest, independently rebuilds the expected target set from the exact preflight, binds operation identity/source hash/date and the evidence workbook digest, reuses the existing composite macro-disabled native Excel source/input-ledger/projection verifier, verifies readback scope/counts and native Excel version, and publishes the report exclusively with readback verification.

Verifier registry status for PENDING_DECISION_INVENTORY is now **REPORT_ADAPTER_ONLY**. This is not trusted attestation, not a receipt/journal append, not operational acceptance and not Apply/Restore permission. CI uses injected fake native readback. Actual native Excel execution remains a PC task. No workbook/VBA/production data mutation.

Final GitHub Actions run **46162899470**, code/test HEAD \`1b90e3dab9e5dc3d4bd9166e5c321ab665495cde\`: Windows **2964 passed / 30 warnings**, Ubuntu **2964 passed / 28 warnings**; both synthetic safety jobs passed. Earlier run 46162810423 had 1 stale registry-test expectation failure (2963 passed); the test was updated and the final exact head is GREEN.

Next mobile-safe work: REPLACEMENTS_REOPEN adapter, using existing replacement facts/suspension readers. PC-only frozen H10 schema comparison remains pending; no frozen candidate has been classified BAD.


## 2026-11-28 — REPLACEMENTS_REOPEN report adapter

Added a canonical replacement/suspension evidence builder, exclusive artifact writer/reader and a separate phase-report adapter. It reopens the prior pending inventory, joins each pending target to the exact immutable final session identity, and requires every target to be represented exactly once by an active replacement or an explicit treatment-suspension cancellation. It checks replacement facts against final effective states, suspension IDs/kinds/dates against cancellation states, and validates all active replacement facts. The existing macro-disabled native source capture is reused to compare the populated DAILY_INPUT and DAILY_REPLACEMENT_FACTS source cells against the exact saved OOXML package, bound to one final workbook SHA-256 and native Excel version.

Registry status: **REPORT_ADAPTER_ONLY**. CI uses injected fake native-capture results and synthetic workbook bytes. No actual Excel COM acceptance, trusted verifier attestation, operator-decision authentication, receipt/journal append, Apply/Restore or Gate 2 opening is established. OPERATOR_RESOLUTION remains a separate evidence obligation. No workbook/VBA/production data mutation.

Final GitHub Actions run **46165623512**, exact code/test HEAD \`ad18f3305bd3d5f3a3caa7c1f6b55df575940f5a\`: Windows **2972 passed / 29 warnings**, Ubuntu **2972 passed / 28 warnings**; both synthetic safety jobs passed.

Next mobile-safe work: implement OPERATOR_RESOLUTION evidence artifact/reader bound to operation, pending inventory digest, exact resolution mode and target set. Then integrate both required reports. PC-only frozen H10 schema comparison remains pending; no candidate classified BAD.


## 2026-11-28 — H10 K local SAFETY_STOP root cause: VBA member case mismatch

Operator local HEAD `dd8d9daf337784e9d22d5d71f8a0752b859356ce` after fast-forward; focused `Tests/test_h10_k_schema_compare.py`: **3 passed in 2.56s**. Read-only diagnostic report `DIOMIL_H10_K_SCHEMA_COMPARE_20261128_184701_S.txt` returned `FINAL_STATUS=S`, exit 2, `CANDIDATES_COMPLETED=0/3`, with `VBA_PROJECT_MISSING` for all three frozen candidates. **This is NOT a candidate BAD classification and NOT evidence that VBA is absent.** No frozen workbook modified.

Code review found a deterministic diagnostic bug: ZIP entry names were `casefold()`-normalized but compared against mixed-case `xl/vbaProject.bin`; thus even a valid `xl/vbaProject.bin` falsely returned missing. Fixed case-consistent lookup via `has_vba_project_member()` in `Python/rehab_excel/h10_k_schema_compare.py` and added focused positive/negative regression tests in `Tests/test_h10_k_schema_compare.py`. Code commit `18e837fe8f8365bea8d066962a7f908b7196d92b`, test commit `1d49ee83cdc30c31a819274f5cf85b2b4b5e2432`. **New code not yet locally tested on operator PC; CI outcome must be verified separately.** This corrects only the diagnostic; it does not affect production workbooks, permissions or Gate 2.

**Next PC action:** fast-forward branch, run only `python -m pytest -q Tests/test_h10_k_schema_compare.py`, then `python Python/tools/diagnose_h10_k_schema_compare.py`. Preserve full result and report. If status is `S`, stop and investigate; if `G` or `B`, evaluate schema findings only, not provenance or operational acceptance. Do not repeat already GREEN unrelated tests.


## 2026-11-28 — Operator-confirmed H10 frozen K schema comparison: completed, zero matches

Operator fast-forwarded local branch `dd8d9daf` -> `b4d85e2e` and ran only the focused H10 schema tests: **5 passed in 1.41s**. Completed the read-only OOXML diagnostic `DIOMIL_H10_K_SCHEMA_COMPARE_20261128_185237_B.txt` with `DIAGNOSTIC_EXIT_CODE=0`, `CANDIDATES_COMPLETED=3/3`, `SCHEMA_MATCH_COUNT=0`, `UNIQUE_SCHEMA_CANDIDATE=NONE`, `FINAL_STATUS=B` (SCHEMA_ONLY, not provenance or acceptance).

All three pinned frozen H10 candidates matched their exact expected SHA-256 and size, passed ZIP integrity and VBA presence, had MASTER row 4 exact B/C/K/L/M headers, and had unique PATIENT_PLANNER PatientID in column A. **All three lacked exact row-1 PATIENT_PLANNER headers `Ψυχ_Ώρα`, `Ψυχ_Ημέρες`, `Ψυχ_Ψυχολόγος`.** Therefore MASTER schema matched and PATIENT_PLANNER expanded psychology source schema did not; no candidate can be designated as the unique expanded-K integration baseline. No frozen workbook was modified; no patient values were printed, no Excel COM was launched. This does not invalidate historical positive native tests for their previously scoped workflows.

**Next engineering step:** do not repeat this frozen candidate comparison. Trace the existing approved PATIENT_PLANNER field/source and workbook-construction pathway, then propose a separate disposable schema-compatible derivative with exact new headers and preservation of legacy contents, macros and provenance controls. Never alter frozen sources or claim native acceptance from synthetic tests. If new local Excel work is required, isolate that PC step. Gate 2, receipts and Apply/Restore remain closed. Mobile-safe OPERATOR_RESOLUTION evidence remains separately pending.


## 2026-11-28 — PC psychology preview path: reuse existing builder, disposable only

After operator-confirmed frozen H10 schema result B (all 3 lack exact PATIENT_PLANNER psychology fields), the existing `Python/tools/preview_psychology_schema.py` was inspected. It ALREADY appends `Ψυχ_Ώρα`, `Ψυχ_Ημέρες`, `Ψυχ_Ψυχολόγος`, adds `SETTINGS!PSYCHOLOGISTS`, clones the existing extended x14 Excel validation nodes, and verifies the dropdowns; it copies source to a distinct preview first. Do not create a redundant builder. Security hardening commit `d28d0aa634a0c26cdbd4002afb3ae5f9f634d27b` sets `Excel.Application.AutomationSecurity=3` before both writable-copy and read-only-validation COM opens. This is not yet local/native verified.

**Next operator PC action (not yet performed):** run a single guarded PowerShell block that fast-forwards the branch; checks the pinned SHA-256 of the `UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm` candidate; refuses any existing output; runs the existing preview tool **without `--overwrite`** on the candidate as an explicitly provisional, disposable illustration only, not a selected integration baseline; then prints status. Keep frozen originals untouched. Do not label any preview as business accepted until actual readback and visual/manual acceptance. Do not infer that the preview has valid clinical provenance or real-data approval. Preserve generated output/report. Gate 2 CLOSED.


## 2026-11-28 — Psychology disposable preview native success; VBA comparison pending

Operator confirmed `PSYCHOLOGY SCHEMA PREVIEW OK` after fast-forward to `930dbf0ce56c042b9a6b21884e9f58a243524d9b`. Distinct, disposable `Excel/previews/H10_CC_PSYCH_SCHEMA_DISPOSABLE_20261128.xlsm` was built from pinned frozen CC source. PATIENT_PLANNER appended `Ψυχ_Ώρα` column 24, `Ψυχ_Ημέρες` column 25, `Ψυχ_Ψυχολόγος` column 26; SETTINGS `PSYCHOLOGISTS` column 9; three native Excel dropdowns verified. `PREVIEW_EXIT_CODE=0`, `FROZEN_SOURCE_UNCHANGED=YES`, VBA present, but `VBA binary identical=False`. This difference alone does not prove a semantic VBA regression nor equivalence; the preview is NOT operationally accepted and is not a replacement for the frozen source.

New read-only diagnostic `Python/tools/diagnose_psychology_preview_vba_semantics.py` (commit `e6b9cc4a9fed028975726cc44e487c84de512dc4`) reuses `audit_vba_components` and `assert_vba_semantics_preserved`, opening original and preview under macro-disabled native COM with ReadOnly=True and SaveChanges=False, checking source pinned digest, component code/export/resources and byte invariance. It is not yet executed on operator PC. It may require the Excel Trust Center option allowing programmatic VBA project access; do not automatically change security settings. Fail-closed result is not proof that preview is corrupt. Next PC work: run this **single** focused diagnostic without rerunning the completed H10 schema comparison or preview builder. Preserve both XLSM unchanged. Gate 2 CLOSED.


## 2026-11-28 — Psychology preview VBA resources: 10 exported-resource differences, next independent readback

Operator PC ran the focused read-only diagnostic at local HEAD `66424f85ed67d111fb7e315e0122e323b02e6599`: `VBA_COMPONENT_SEMANTICS=SAFETY_STOP`, `Preexisting VBA component mismatch: missing=0 identity=0 code=0 export=0 resource=10`, `DIAGNOSTIC_EXIT_CODE=2`. Frozen source and disposable preview both remained byte-identical to their pre-inspection SHA-256 (`UNCHANGED=True`); macros not executed, workbook not saved. This proves same module identity, code and exported component files, **not** UserForm resource preservation. Ten exported FRX companions differ; unchanged VBA code does not justify a GREEN classification.

Existing independent embedded OLE stream and read-only UserForm designer auditors were reused in commit `b9c302968d4906322586c2736598553005b33f5f`, enhancing only `Python/tools/diagnose_psychology_preview_vba_semantics.py` to print privacy-safe aggregate stream-change categories and check designer parity. Strict VBA resource integrity remains enforced: even if the designer parity is GREEN, the diagnostic does NOT silently waive FRX differences or authorize clinical use. If inspection fails, retain fail-closed and investigate. No need to rebuild the preview or repeat earlier tests. Next PC action: `git pull --ff-only` then run the same single diagnostic; capture complete output. Gate 2 CLOSED.


## 2026-11-28 — Psychology preview: embedded OLE and designer parity established; final verifier wired

Operator native read-only comparison at HEAD `3738733d2e19549a8ed14fc9ab2d5e233693c036` reported **10 UserForms**, OLE forms/streams added, missing or changed: **all zero**, and `USERFORM_DESIGNERS_MATCHED=10`. Frozen source and disposable preview remained unchanged; no macros or saves. The old `VBA_COMPONENT_SEMANTICS=SAFETY_STOP` was solely the 10 differing Excel-exported `.frx` companion digests. This is not evidence of changed embedded UserForm storage or code.

Existing `assert_vba_semantics_preserved` already supports `independently_verified_form_storages=True` but only AFTER independent exact embedded OLE proof. Code commit `3851fc76b69d3486cfd2467709143a6bcd06b0ab` now calls strict `assert_form_storage_preserved(source_ole, preview_ole)` (all UserForm stream sets and bytes), requires designer parity and passes that proof flag to the existing VBA component checker. It continues rejecting missing/added components, changed code, changed exported VBA modules and unexpected non-UserForm resource changes. This is a scoped verifier wiring fix, not relaxation without evidence. Existing synthetic tests `test_form_frx_export_variation_needs_independent_raw_ole_proof`, `test_independent_form_proof_does_not_ignore_module_export_or_code_changes` and `test_form_storage_refuses_real_stream_changes` already cover the trust rule; do not rerun full suites without reason.

**Next PC step:** fast-forward and execute only `Python/tools/diagnose_psychology_preview_vba_semantics.py` to verify the revised wiring against the unchanged local pair. No preview rebuild, no frozen edits, no Gate 2. Even GREEN would mean only VBA semantic preservation, not whole-workbook functional/clinical acceptance.


## 2026-11-28 — PC psychology disposable preview VBA semantics verified GREEN

Operator completed native read-only VBA semantic verification at local HEAD `bb98a08689320846ed316b1532811f227ed587a1`, exit code **0**. Evidence: `USERFORMS_AUDITED=10`; OLE forms added/missing, forms with changed streams, streams added/changed/missing, f/o/other stream differences all **0**; `USERFORM_OLE_STREAMS_PRESERVED=10`; `USERFORM_DESIGNERS_MATCHED=10`; `VBA_COMPONENT_SEMANTICS=GREEN`; `COMPONENTS_MATCHED=66`; `FROZEN_SOURCE_UNCHANGED=True`; `DISPOSABLE_PREVIEW_UNCHANGED=True`; `NO_MACROS_NO_SAVE=YES`. This closes the preview VBA semantic and embedded UserForm preservation verification. The previous 10 differing exported FRX companions were permissible under the existing explicitly independently verified exact OLE-stream preservation clause. Do NOT repeat the same check absent material change.

The local disposable `Excel/previews/H10_CC_PSYCH_SCHEMA_DISPOSABLE_20261128.xlsm` still requires safe manual visual/functional review. The preview contains the appended PATIENT_PLANNER psychology headers in X:Y:Z and SETTINGS PSYCHOLOGISTS in I and native dropdown validations, but **no real clinician roster acceptance, clinical approval, full K content or complete workflow integration is claimed**. Next PC task: open ONLY the disposable preview for visual read-only review, with VBA/macros disabled, no save, no patient-value transcription or edits; inspect presentation of MASTER K and psychology columns/dropdowns. Record operator observations, then select precise next integration changes. Frozen sources remain immutable; Gate 2 CLOSED.


## 2026-11-28 — Operator PC visual screenshots of psychology disposable preview

Operator supplied three actual Windows Excel screenshots of `H10_CC_PSYCH_SCHEMA_DISPOSABLE_20261128.xlsm`: (1) MASTER_SCHEDULE overview, (2) left PATIENT_PLANNER treatment fields, (3) right PATIENT_PLANNER columns including psychology. Observations only, not proof of functional data propagation: main MASTER layout, coloured treatment groups and top navigation buttons are visible; MASTER K `ΨΥΧΟΛΟΓΟΙ` and L `ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ` visible and blank in displayed rows; PATIENT_PLANNER trailing psychology headers `Ψυχ_Ώρα`, `Ψυχ_Ημέρες`, `Ψυχ_Ψυχολόγος` visible. The new header for psychologist is visually blue while preceding psychology header cells are peach, with narrow/cropped adjacent older headers. Existing visible patient data should not be reproduced into public logs. Do not assert that blank K is a code defect without a synthetic populated source. PM L remains deliberately deferred pending approved layout. Previous native VBA semantic/OLE evidence GREEN stands and should not be rerun absent changed path.

Next: use the existing psychology VBA renderer and MASTER K bulk projection contract to design one disposable fictional populated source-to-MASTER K test, and a separate minimal visual-format adjustment when warranted; no real patient edit, frozen source modification, automatic approval, Gate 2 or operational transaction. The displayed workbook is not final clinical acceptance.


## 2026-11-28 — Unmocked fictional psychology source-to-MASTER K preview regression

PC visual review established the psychology schema display but K was blank because no psychology values were populated in the observed preview. Existing tests already proved separate psychology projection semantics and a mocked writer, so avoid repeating them. New focused test `test_fictional_psychology_source_to_master_preview_without_projection_mock` in `Tests/test_master_projection_writer.py`, commit `6b6fcf1f5ef0df9adfdd14c4ff1ce8280188443f`, uses a wholly synthetic temporary workbook, adds psychology fields at X:Y:Z, uses exact literal fake PatientIDs, calls the **real** `build_master_projection` through `create_master_projection_preview`, writes using existing test backend, and readbacks MASTER K `16:30 / ΔΕ, ΠΕ / ΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ`, L blank, status formula and source SHA unchanged. No production/private/frozen workbook or real Excel COM is touched by this synthetic test. This newly added test is **NOT YET VERIFIED** by test runner or CI at the time of commit; do not call it GREEN prematurely. Next step verify the exact focused test, then choose a separate PC native, fictional-only integration proof rather than manual clinical data edits. This is not Gate 2 authorization.


## 2026-11-29 — Focused synthetic psychology projection assertion corrected

Operator PC ran newly added `test_fictional_psychology_source_to_master_preview_without_projection_mock`; result **1 failed / 1 warning / 3.37s**. The real synthetic source→MASTER preview produced `K3 = '16:30\nΔΕ, ΠΕ\nΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ'` using actual newline characters, but test mistakenly expected literal escaped backslash-n sequences. Source immutability, preview verification and projection row count assertions passed before the failing comparison. Correction commit `9122c28e80c789ee7c6ca99b37ca352799e072d4` changes only expected test string to real `\n` line separators; no application code, workbook or VBA modified. **Retest is pending; do not yet mark this new combined test GREEN.** A `PytestUnraisableExceptionWarning` from `ZipFile.__del__` / closed file also occurred; track separately, do not misclassify it as the assertion failure or automatically assume it is harmless. Next PC action: run only the one changed focused test with `-q -rs`; report result and warning. Do not repeat earlier native VBA or frozen schema checks.


## 2026-11-29 — Fictional psychology source-to-MASTER K combined test GREEN

Operator PC reran the corrected focused test after pulling commit `ec248902df0820e390acb62282dca14ac37a2027`: `Tests/test_master_projection_writer.py::test_fictional_psychology_source_to_master_preview_without_projection_mock` -> **1 passed, 1 warning in 3.41s; TEST_EXIT_CODE=0**. This validates the actual `build_master_projection` and `create_master_projection_preview` path on a synthetic OOXML workbook (projection backend is `_FakeBackend`, not native Excel COM). Readback confirmed K3 exact actual newline display `16:30 / ΔΕ, ΠΕ / ΣΥΝΘΕΤΙΚΟΣ ΨΥΧΟΛΟΓΟΣ`, L3 blank, M3 formula preserved, other K rows blank, projected_rows=3, report verified and source hash unchanged. The warning remains `PytestUnraisableExceptionWarning` from Python 3.14 `zipfile.ZipFile.__del__` with closed file; it is separate from the assertion and test passed, but its lifecycle cause is not yet established. Do not suppress it or claim fixed. No frozen workbook, preview workbook, real patient data or VBA changed.

**Next technical phase:** investigate the specific ZipFile lifecycle warning with a focused reproducer/trace if needed, without re-running the now-green projection test repeatedly; then prepare an isolated fictional-only native Excel COM integration fixture to prove actual Excel backend behavior and readback. Native COM proof is still pending; current combined GREEN is OOXML + fake backend only. No Gate 2 or production Apply/Restore authorization.


## 2026-11-29 — Native COM fixture design is next; existing OOXML synthetic proof closed

Confirmed from `master_projection_writer.py` that `Win32ComMasterProjectionBackend.apply` is the actual Excel COM writer: opens the disposable output writable, rebuilds MASTER rows/formulas, checks PatientID correspondence and independently recomputes psychology display from planner source, writes K, styles identities, saves output, then closes without further save. The newly green test uses `_FakeBackend`, so it exercises the real `build_master_projection` and preview orchestration but NOT this native COM backend. Do not overstate it. Next useful PC-bound milestone is an isolated fictional-only native COM integration fixture built from scratch (not a clone of real patient data), with valid PATIENTS/PATIENT_PLANNER/MASTER_SCHEDULE schema and synthetic PatientIDs; run Win32ComMasterProjectionBackend against it, read back K and verify source unchanged, macro security disabled and disposable output only. First inspect build_master_projection requirements and existing native COM tests before implementing fixture. Existing `PytestUnraisableExceptionWarning` from Python 3.14 zipfile deallocator remains unresolved and should be separately investigated; do not suppress.


## 2026-11-29 — Dedicated fictional-only real Excel COM MASTER K diagnostic staged

Operator previously reported combined OOXML/fake-backend test `1 passed, 1 warning, TEST_EXIT_CODE=0`; no need to repeat. A genuinely PC-dependent native Excel proof is now implemented. `Python/tools/diagnose_master_psychology_native_fictional.py` builds a fresh *entirely fictional* `.xlsx` (one synthetic inpatient, independent PATIENTS, SETTINGS, PATIENT_PLANNER X:Y:Z psychology fields, MASTER headers), copies it into a separate temporary `.xlsx`, calls the real `Win32ComMasterProjectionBackend().apply`, reads back K multiline psychology display, L blank and M formula, and verifies original generated source unchanged. No existing XLSM or real patient source is opened; only temporary files are used. The real MASTER writer was hardened to set `Excel.Application.AutomationSecurity = 3` before `Workbooks.Open`. Code commits `3c946c782135e4b211318bce9a9570be170d15ce` and `df8c1ce5cf3c02b7bcc4911b7d2b2aa1d73e24d7`; additional fixture/guard tests `Tests/test_master_psychology_native_fictional.py`, commit `d5cc08d6ca0f8b309b1da398950b567fd56e3911`. **Actual native execution and CI results are PENDING** until checked; do not label GREEN. This is neither a full app preview nor clinical acceptance, and does not authorize Gate 2/Apply/Restore. Next PC action: git fast-forward, focused synthetic fixture tests, then only this new native diagnostic. Do not rerun older successful H10/VBA tests. The Python 3.14 ZipFile deallocator warning remains tracked separately.


## 2026-11-29 — Fictional native MASTER K stopped on NumberFormat; targeted change awaiting verification

Operator PC ran `Tests/test_master_psychology_native_fictional.py`: **2 passed in 3.86s**. The separate real Excel diagnostic returned `NATIVE_PSYCHOLOGY_MASTER=SAFETY_STOP`, `NATIVE_DIAGNOSTIC_EXIT_CODE=2`, `MasterProjectionWriteError` from Excel `Unable to set NumberFormat property of Range` while writing K. `FICTIONAL_SOURCE_UNCHANGED=True`; `EXISTING_WORKBOOKS_ACCESSED=NO`. Thus neither a native K write nor native successful readback is established. The exact cause of Excel's rejection of `"General"` is not established; it is not evidence of source corruption, and not a reason to repeat prior GREEN controls.

Targeted code commit `2660bf67ce6605b4daf2f985e610fe797d65c2fe` changes ONLY the native psychology cell number-format assignment from `"General"` to Excel's explicit text format `"@"`, appropriate to multiline K literal display; commit `fa8d7958c6e76a5e801677ef59fcfa3e0732d246` adds a focused contract test checking the order of setting text format before the literal Value. This is a proposed fix, not yet confirmed by real Excel, and does not prove the locale caused the earlier failure. The native diagnostic still creates only temporary fictional .xlsx and never opens existing XLSM. Next PC step: fast-forward, run only `Tests/test_master_psychology_native_fictional.py`, then `Python/tools/diagnose_master_psychology_native_fictional.py`; capture results; if SAFETY_STOP persists, diagnose the exact failing operation on that disposable fixture. Do not touch frozen workbooks or open Gate 2.


## 2026-11-29 — Native fictional Excel MASTER psychology K end-to-end GREEN

Operator on Windows PC ran focused `Tests/test_master_psychology_native_fictional.py`: **3 passed in 1.85s**. Then `Python/tools/diagnose_master_psychology_native_fictional.py` reported `NATIVE_PSYCHOLOGY_MASTER=GREEN`, `FICTIONAL_PATIENTS=1`, `MASTER_K_LINES=3`, `MASTER_L_BLANK=YES`, `MASTER_M_FORMULA_VERIFIED=YES`, `FICTIONAL_SOURCE_UNCHANGED=YES`, `MACROS_DISABLED_BEFORE_EXCEL_OPEN=YES`, `EXISTING_WORKBOOKS_ACCESSED=NO`, `OPERATIONAL_ACCEPTANCE=NO`, `NATIVE_DIAGNOSTIC_EXIT_CODE=0`. This is first successful direct real Excel COM write/readback of psychology projection using an independently generated fictional-only temporary workbook. The specific prior failure to set Excel Range.NumberFormat with `"General"` is overcome by explicitly setting `"@"` in native writer; follow-up native evidence is GREEN. Both this focused native test and earlier synthetic source-to-projection test are CLOSED as passed: **do not rerun without a material change**. No frozen workbook or local disposable psychology XLSM touched by this test, no real patient records, no macros. Full application workbook workflow/UI integration and visual formatting remain open, as does the unrelated Python 3.14 ZipFile warning. Gate 2 remains CLOSED; no Apply/Restore or operational acceptance is implied.


## 2026-11-29 — Psychology preview heading consistency (code staged; native visual review pending)

Following the operator-confirmed fictional native MASTER K GREEN (3 focused tests passed; native diagnostic exit 0), the existing `Python/tools/preview_psychology_schema.py` was updated at commit `5eaf9403ad53ffde23aba89e7d427738542da4d3`. When APPENDING the psychology columns in a NEW disposable preview, its `Ψυχ_Ψυχολόγος` header now copies format and width from the same `ΕΦΑ_Ώρα` visual style used for the psychology group, instead of unrelated blue `ΦΘ_Θεραπευτής` styling. This changes only a new preview's header appearance; no existing frozen source, patient values, VBA, bulk MASTER writer or afternoon fields are modified. No new disposable XLSM has been built after this edit, so native formatting/visual acceptance is **PENDING**, not GREEN. The earlier native fictional source-to-MASTER K proof remains GREEN and must not be repeated absent a material change. Next: on operator PC, produce a fresh, non-overwriting disposable psychology preview from the independently pinned source, verify source digest and VBA/OLE preservation using the existing independent checker when necessary due to a rebuilt preview, then inspect typography, column widths, dropdowns and populated fictional MASTER K behavior in the full-app workflow. Avoid real patient edits and do not treat synthetic K success as full UI/operational acceptance. Afternoon layout deferred; Gate 2, Apply/Restore and receipts remain CLOSED. Track Python 3.14 ZipFile warning separately.


## 2026-11-29 — Focused psychology preview header style regression STAGED (not yet run)

Following the scoped header-style change `5eaf9403ad53ffde23aba89e7d427738542da4d3`, added `Tests/test_psychology_preview_header_style.py` in commit `b3b55f37231baa4defd77570aed4d6e6fcb25539`. Two COM-free tests exercise existing `_apply_schema` with fictional fake worksheets: (1) fresh X:Y:Z headers take consistent visual style from the preview's matching EFA source, without the blue physiotherapist header, and add SETTINGS I; (2) an already complete psychology schema is not reformatted. No XLSM opened or changed, no native Excel COM executed, no production or clinical acceptance implied. The tests are **STAGED / EXECUTION PENDING**; no CI status was returned by GitHub combined commit status at the time of this note. Next test action: execute ONLY `python -m pytest -q -rs Tests/test_psychology_preview_header_style.py` on a configured environment or verify matching commit CI; do not repeat earlier native fictional K or VBA controls. Next PC-only milestone: create a NEW non-overwriting disposable preview and inspect actual heading colors, widths, day dropdowns and the full workbook workflow; only the new disposable file may be modified. Existing preview/frozen workbook remains unchanged. Gate 2 CLOSED, afternoon deferred. This documentation update does not claim end-to-end native green.


## 2026-11-29 — Psychology header focused tests operator GREEN; fresh preview native gate staged

Operator on Windows PC executed only `Tests/test_psychology_preview_header_style.py`: **2 passed in 0.51s**, `PSYCHOLOGY_HEADER_TEST_EXIT_CODE=0`, `PSYCHOLOGY_HEADER_TEST=GREEN`. This closes the focused Python regression for newly appended psychology header style and idempotence; **not** native visual/Excel acceptance. No earlier passed native MASTER K test needs rerun. For the next truly PC-only phase, the existing read-only `Python/tools/diagnose_psychology_preview_vba_semantics.py` was narrowly extended in code commit `2317692e11be67dc428924d92b14db3e1a3569a5` with `--preview` accepting an existing XLSM strictly inside `Excel/previews`, keeping the pinned frozen source SHA-256 unchanged, macro-disabled native read-only capture, exact embedded OLE proof and independent designer audit. Its prior default preview remains unchanged. This new CLI option itself is STAGED / NOT YET RUN. Next operator run should fast-forward, verify pinned source `1bd5e58e905f91acb55e5a706cd8b4563b5a98c170a9ec60fe76c95617420b13`, refuse if designated fresh output already exists, call existing preview builder without `--overwrite`, then audit this new preview via `--preview` and keep the resulting XLSM for visual review. Stop on any nonzero exit. This is a disposable historical frozen-derived visual fixture, not approved full real-data DEMO, not a clinically validated roster. Existing frozen files and the earlier preview must remain untouched; afternoon layout deferred and Gate 2 CLOSED.


## 2026-11-29 — Fresh disposable psychology visual-preview native build and VBA audit GREEN; UI acceptance pending

Operator on Windows PC ran the guarded one-shot native preview block at a synchronized branch (`Already up to date`). The existing `Python/tools/preview_psychology_schema.py` produced the NEW separate `Excel/previews/H10_CC_PSYCH_VISUAL_REVIEW_20261129.xlsm`, with `PSYCHOLOGY SCHEMA PREVIEW OK`, `PREVIEW_EXIT_CODE=0`, PATIENT_PLANNER psychology headings `Ψυχ_Ώρα`, `Ψυχ_Ημέρες`, `Ψυχ_Ψυχολόγος` in columns X/Y/Z (24/25/26), SETTINGS `PSYCHOLOGISTS` in I (9), and verified all three dropdown validation definitions. Source unchanged=True and VBA project present=True; raw VBA binary identical=False after native save, which alone must NOT be treated as VBA semantic failure or success.

The independently executed read-only native `diagnose_psychology_preview_vba_semantics.py --preview ...` returned `VBA_AUDIT_EXIT_CODE=0`, `VBA_COMPONENT_SEMANTICS=GREEN`, `COMPONENTS_MATCHED=66`, `USERFORMS_AUDITED=10`, `USERFORM_OLE_STREAMS_PRESERVED=10`, `USERFORM_DESIGNERS_MATCHED=10`; all OLE added/missing/changed-stream counts, including form f/o/other changed, are zero. `FROZEN_SOURCE_UNCHANGED=True`, `DISPOSABLE_PREVIEW_UNCHANGED=True`, `NO_MACROS_NO_SAVE=YES`, final `PSYCHOLOGY_VISUAL_PREVIEW=READY_FOR_REVIEW`. This GREEN validates the scoped preview construction, dropdown validation presence, native VBA/UserForm integrity checks, not psychology UI usability, actual dropdown interaction, patient-to-MASTER projection, buttons, full operational acceptance, or clinical approvals. Do not rerun the unchanged already-green VBA/schema/native-fictional tests without a relevant edit.

**Immediate PC continuation:** open ONLY the NEW disposable `H10_CC_PSYCH_VISUAL_REVIEW_20261129.xlsm` for non-saving visual review with macros disabled; inspect PATIENT_PLANNER X:Y:Z colors, readable widths, dropdown access for hour/day/psychologist, MASTER K header/layout, and main navigation/button visibility; record anonymized observations/safe screenshots. Do not enable macros simply to make the UI appear, do not enter any real patient data or save changes. Because this preview is the historical frozen-derived structure with no approved populated psychology data, blank MASTER K is expected and cannot independently prove projection failure. Any actual interactive workflow/macro checks require a separately authorized disposable fictional fixture and safety scope. Existing preview and frozen originals immutable; afternoon layout deferred; Gate 2/Apply/Restore closed.


## 2026-11-29 — Operator screenshot: therapist statistics return-to-MASTER control not visible (UI issue OPEN)

Operator supplied Excel screenshot of the new disposable psychology visual review workbook while on `Ιστορικό / Στατιστικά Θεραπευτών`. Visible top controls are period selectors (`Σήμερα`, `Χθες`, `Εβδομάδα`, `Μήνας`, `Έτος`, `Σύνολο`, `Προηγούμενη`) and management export/view actions; no **visible** `← MASTER` / `Επιστροφή στο MASTER` control in the displayed upper screen. Screenshot is with macros disabled, so this establishes a **visual navigation issue only**, not that any assigned VBA callback fails. Existing H7 previous-screen navigation was historically accepted for its original scope; do not overwrite those proofs or assume this expanded screenshot is that exact accepted state. Before editing workbook or VBA, trace the established H7 previous-screen navigation installer and the relevant therapist-report shapes, determine whether existing return control is missing, off-screen or not installed in this derivative, and fix only the proven gap on a separate disposable workbook with targeted tests. The user must not be required to manually expose worksheet tabs for normal navigation. Frozen workbooks, production patients and Gate 2 remain untouched.


## 2026-11-29 — Therapist history direct MASTER navigation source fix STAGED, native install pending

Operator visually observed no direct `← MASTER` return button in the therapist history/statistics screen of the new disposable `H10_CC_PSYCH_VISUAL_REVIEW_20261129.xlsm`. Exact source inspection of `Python/rehab_excel/therapist_history_report_vba.py` and `Tests/test_h7_history_previous_screen_navigation.py` found that existing `ekaHistory_Back` is deliberately `← Προηγούμενη` invoking `ToolbarTherapistDaily`, so it returns to `THERAPIST_DAILY` rather than directly to MASTER. This does not invalidate historically accepted previous-screen functionality. Existing application toolbar already defines the separate `GoToMaster` navigation macro. Source commit `e437d9916b0fa16b18a23e02beb79934f5d357dd` adds independent `ekaHistory_Master` (`← MASTER` / `GoToMaster`) to the existing runtime `EnsureReportButtons` and `PositionReportButtons` paths, plus the older Python installer button specs; the previous button is not removed or repurposed. Focused contract regression added in `Tests/test_h7_history_previous_screen_navigation.py`, commit `82bf54d862bd90f0ebb99ca6bea465cfaa66e607`. This is CODE STAGED: new focused regression has NOT YET RUN and new button is NOT YET native-installed/visually verified in any workbook. Do not claim that editing source changes an existing XLSM. Native installation and interaction require a separately secured disposable workbook and verification of the existing H7 installer pathway; original frozen and present visual-preview XLSM stay untouched. Do not enable unverified automation or Gate 2; afternoon layout deferred.


## 2026-11-29 — H7 direct MASTER navigation focused test: stale assertion corrected, rerun pending

Operator ran the focused `Tests/test_h7_history_previous_screen_navigation.py` after the `ekaHistory_Master` source change: **1 failed, 3 passed in 2.92s**, `NAVIGATION_TEST_EXIT_CODE=1`, correctly stopped. The failure was the EXISTING test `test_therapist_report_back_button_same_destination_and_button_width`, which still expected the obsolete exact Python installer expression `width = 90.0 if suffix != "Back" else 116.0`. The current installer now distinguishes the preserved 116-point `Back` button and new 92-point direct `Master` button. Targeted test-only commit `52d17d7a4fc47594876dfc2df70e80925eb51b31` changes that stale assertion to verify both widths. No product code, VBA, workbook or permission gate changed in this fix. **New focused test execution is PENDING; do not call GREEN until rerun.** Next PC instruction: one complete guarded PowerShell block, fast-forward exact branch, run only `python -m pytest -q -rs Tests/test_h7_history_previous_screen_navigation.py`, record exit code and stop on failure. Do not rerun unrelated GREEN suites or attempt native installation until focused test passes. Gate 2 closed.


## 2026-11-29 — H7 direct MASTER navigation focused Python GREEN; native installer safety review

Operator on Windows PC reran only `Tests/test_h7_history_previous_screen_navigation.py` after the targeted stale-assertion fix: **4 passed in 0.94s**, `NAVIGATION_TEST_EXIT_CODE=0`, `NAVIGATION_TEST=GREEN`. This closes the new source-level H7 navigation regression. The native XLSM has NOT received the new `ekaHistory_Master` shape: GitHub source edits cannot retroactively change installed VBA/Excel shapes.

Installer safety inspection found the existing `install_therapist_history_report` in `Python/rehab_excel/therapist_history_report_vba.py` is a **broad historical rebuild**, not a safe button-only patch: it removes/recreates the complete `modTherapistHistoryReport` VBA component, calls `report_ws.Cells.ClearContents()`, and re-protects the report sheet. DO NOT invoke it on the frozen workbook, existing `H10_CC_PSYCH_VISUAL_REVIEW_20261129.xlsm`, or any source containing protected history/data just to add one button. Runtime `EnsureReportButtons` already contains the new `ekaHistory_Master` and `PositionReportButtons` placement, but is new uninstalled VBA source; calling the existing OLD runtime code cannot generate the shape. First design a **new narrowly scoped, distinct-disposable-only** native update that preserves report contents and VBA/UserForms and validates actual saved shape `OnAction=GoToMaster`, visibility, placement, original `ekaHistory_Back`, source digest, and preservation of existing data. Do not assume a generic macros-enabled click is authorized. Previous H7 user acceptance remains valid for its original scope. Afternoon layout deferred; Gate 2 closed.


## 2026-11-29 — Targeted therapist history navigation read-only native inventory staged

After operator confirmation `4 passed in 0.94s / NAVIGATION_TEST=GREEN`, source review of the existing H7 history installer confirmed `install_therapist_history_report` removes the existing VBA module and clears report contents; it must not be used as a button-only update. A NEW non-mutating native diagnostic was committed at `Python/tools/inspect_therapist_history_navigation_native.py` (`9992e516eed4795dfc99ba2dedf426a24231ace4`) with COM-free safety contract tests (`Tests/test_inspect_therapist_history_navigation_native.py`, `ff480efd5789ffd204fa1173d1224ad82cf7b827`). It requires an existing `.xlsm` inside `Excel/previews`, sets Excel AutomationSecurity=3 before opening, opens read-only, does not save, inspects only `THERAPIST_HISTORY_REPORT` shape `ekaHistory_Back` and `ekaHistory_Master` bindings/visibility and reports anonymous placement/protection metadata, and verifies source SHA unchanged. Missing new Master button is an expected inventory finding, NOT success of installation. No installer was run or prepared for execution yet; no workbook changed. New safety tests and native inventory are STAGED/NOT YET EXECUTED. Next: run only those focused tests and read-only inventory when on PC, determine exact existing shape placement/protection, then build a separate button-only disposable updater with verified original-data preservation and VBA integrity. Existing 4/4 navigation source tests remain GREEN; do not rerun without material changes. Gate 2 closed, afternoon deferred.


## 2026-11-29 — Operator native navigation inventory GREEN; surgical one-shape disposable installer STAGED

Operator confirmed `3 passed in 0.55s`, `NAVIGATION_INVENTORY_TEST_EXIT_CODE=0` and native read-only inspection of `H10_CC_PSYCH_VISUAL_REVIEW_20261129.xlsm`: `THERAPIST_HISTORY_NAVIGATION_READONLY=YES`, `DRAWING_OBJECTS_PROTECTED=False`, `ekaHistory_Back=PRESENT`, `_ACTION_OK=True`, `_VISIBLE=True`, `_LEFT=498.0`, `_TOP=53.2`, `ekaHistory_Master=MISSING`, `DISPOSABLE_SOURCE_UNCHANGED=True`, `MACROS_DISABLED_NO_SAVE=YES`, `NAVIGATION_INVENTORY_EXIT_CODE=0`, `PREVIEW_UNCHANGED=True`. This proves absence of only the direct MASTER shape in the examined workbook; does NOT prove a failed click or VBA runtime.

A new separate **non-destructive button-only installer** `Python/tools/install_therapist_master_return_disposable.py` staged in GitHub, commit `6d61e3131154e81624c936ce4399b88c4abcb0ac`. It only accepts an existing disposable `.xlsm` in `Excel/previews` and a new, nonexistent output there, makes an initial byte-identical file copy, opens **only the output** in isolated native Excel with AutomationSecurity=3/EnableEvents=False, confirms `MASTER_SCHEDULE`, existing Back shape/action and installed VBA `modMasterToolbar.GoToMaster`, fails on drawing object protection, then adds only the `ekaHistory_Master` shape with OnAction `GoToMaster`, 92-point width, on a distinct row immediately below existing Back (to avoid moving existing first-row controls), saves **only the new output**, closes and checks source SHA unchanged. It does NOT clear cells or edit VBA components. This adds a functional shape link to the **already present** VBA procedure without installing the revised `EnsureReportButtons` VBA; consequently persistent behavior after live report refresh must still be assessed by actual interaction in the new disposable. Source-only safety tests were added `Tests/test_install_therapist_master_return_disposable.py` at `bfefedd3f7da5cd00f3ce479606ff2eb9ae083e6`. Read-only native diagnostic gained `--require-master` post-install fail-closed option at `c9ef3f299e6ff24c3383a63f1572935837a3abd8` and focused test updated at `40c95a5b5f3ce015f8b00fc9c81ac2acc37b4807`. **These recent tests and native installation are STAGED / NOT YET EXECUTED.** Do not mark installation or button runtime GREEN yet. After focused tests pass on PC, run installer on fresh `Excel/previews/H10_CC_PSYCH_NAV_MASTER_DISPOSABLE_20261129.xlsm`, then `inspect_therapist_history_navigation_native.py --source [new] --require-master` and `diagnose_psychology_preview_vba_semantics.py --preview [new]`; verify original preview SHA unchanged, review placement and actual click only in approved VBA-enabled disposable. Do not invoke broad `install_therapist_history_report`, which clears report contents, or alter frozen source/production/Gate 2.


## 2026-11-29 — Native therapist MASTER shape installed, but VBA/UserForm integrity SAFETY STOP; scoped non-COM recovery staged

Operator reported 7 focused tests passed (`INSTALLER_TEST_EXIT_CODE=0`) and successful native shape install on new `Excel/previews/H10_CC_PSYCH_NAV_MASTER_DISPOSABLE_20261129.xlsm`: `THERAPIST_MASTER_BUTTON_INSTALLED=YES`, `BUTTON_INSTALL_EXIT_CODE=0`, read-only native `ekaHistory_Back` present/action/visible at left=498.0 top=53.2, new `ekaHistory_Master` present/action/visible at left=498.0 top=83.2, `BUTTON_READBACK_EXIT_CODE=0`, original visual-review preview unchanged. **CRITICAL BLOCKER:** independent strict `diagnose_psychology_preview_vba_semantics.py --preview ...` returned `VBA_AUDIT_EXIT_CODE=2`, `VBA_COMPONENT_SEMANTICS=SAFETY_STOP` because **all 10 UserForm storages** had changed embedded streams (`OLE_FORMS_WITH_CHANGED_STREAMS=10`, `OLE_STREAMS_CHANGED=20`, `OLE_FORM_F_CHANGED=10`, `OLE_FORM_O_CHANGED=10`, no stream add/missing); frozen source and audited disposable stayed unchanged. The native Excel Save likely rewrote VBA/UserForm storage, but causality/harmlessness is NOT proven. Hence the newly installed XLSM is **QUARANTINED, not operationally or functionally accepted; DO NOT ENABLE MACROS OR CLICK BUTTONS in it**. Retain it read-only for investigation. Do not weaken/skip the strict OLE integrity gate or repeat the identical installer.

New GitHub staged recovery experiment `Python/tools/restore_disposable_vba_binary.py` (commits `1d76efc151f1d797c2bf5e76b61934b7801d999c`, `e596f945a924e5bccd7698583c209ca29324c253`) with `Tests/test_restore_disposable_vba_binary.py` (`9890d0484346f32758d3a20037dd84287761e6c8`). It operates only under Excel/previews on three distinct paths: unchanged approved psychology **donor preview**, quarantined **candidate with shape**, and brand new **output**. NO Excel COM/save/macros. Reads ZIP members and fails if donor/candidate member inventories differ, if signed VBA, if duplicate entries or oversized archive, then copies candidate ZIP members exactly except replaces `xl/vbaProject.bin` with donor bytes. Strictly verifies every non-VBA member content remains candidate-exact, donor VBA binary exact, and input digests unchanged before making a new output (no overwrite). Safety tests and actual recovery NOT YET RUN; zip topology may legitimately differ and fail closed. Even if experiment produces an XLSM, it is **NOT ACCEPTED** unless strict native VBA/UserForm semantics, post-install button binding/readback and original source hash all GREEN; final functionality with authorized macros remains distinct. Do not call recovery success prematurely. Gate 2 closed; afternoon deferred.


## 2026-11-29 — VBA-binary-restored psychology navigation disposable: native integrity GREEN, manual activation/click pending

Operator on Windows PC executed the new isolated, no-COM, ZIP VBA restoration proof. `Tests/test_restore_disposable_vba_binary.py`: **3 passed in 0.74s**, `VBA_RESTORE_TEST_EXIT_CODE=0`. Native recovery output for **NEW** `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm`: `RESTORED_VBA_BINARY_MATCHES_DONOR=YES`, `ALL_NON_VBA_MEMBERS_MATCH_CANDIDATE=YES`, `DONOR_AND_CANDIDATE_UNCHANGED=YES`, `VBA_RESTORE_EXIT_CODE=0`. Read-only native Excel inspection of the RESTORED output: `ekaHistory_Back=PRESENT` / `_ACTION_OK=True` / `_VISIBLE=True` at (498.0,53.2), and newly added `ekaHistory_Master=PRESENT` / `_ACTION_OK=True` / `_VISIBLE=True` at (498.0,83.2); `DRAWING_OBJECTS_PROTECTED=False`, `RESTORED_NAVIGATION_EXIT_CODE=0`, `DISPOSABLE_SOURCE_UNCHANGED=True`, `MACROS_DISABLED_NO_SAVE=YES`. Independent strict frozen-source-to-restored `diagnose_psychology_preview_vba_semantics.py`: `USERFORMS_AUDITED=10`; all OLE form/stream added/missing/changed counts **0**, including `OLE_FORM_F_CHANGED=0`, `OLE_FORM_O_CHANGED=0`; `USERFORM_OLE_STREAMS_PRESERVED=10`, `USERFORM_DESIGNERS_MATCHED=10`, `VBA_COMPONENT_SEMANTICS=GREEN`, `COMPONENTS_MATCHED=66`, `RESTORED_VBA_AUDIT_EXIT_CODE=0`, `FROZEN_SOURCE_UNCHANGED=True`, `DISPOSABLE_PREVIEW_UNCHANGED=True`. Input digests: `DONOR_UNCHANGED=True`, `CANDIDATE_UNCHANGED=True`. `MASTER_BUTTON_RESTORED_NATIVE_CHECKS=GREEN`.

This closes the strict package/VBA/UserForm integrity gate and proves persisted new shape/binding on the **restored** disposable XLSM only. The preceding Excel-saved candidate `H10_CC_PSYCH_NAV_MASTER_DISPOSABLE_20261129.xlsm` remains QUARANTINED due prior 20 changed UserForm OLE streams and must not be used. **Actual macro-enabled launch and button click, Workbook_Open effects, downstream reports and UI usability remain UNTESTED**; do NOT claim operational acceptance or open Gate 2. The operator earlier accepted manually enabling macros in a known, approved disposable functional-test workbook; first ensure isolated fictional-only context and proper authorization before enabling, then test only `← MASTER` navigation and existing `← Προηγούμενη` with no saving and confirm whether placement is visually acceptable. Source-only `EnsureReportButtons` VBA enhancement has not been installed in the restored output; report rerender could reposition buttons, so test persistence after navigation/report view before acceptance. Do not rerun already-green synthetic/native integrity tests absent relevant changes. Frozen originals immutable; afternoon UI deferred.


## 2026-11-29 — Operator manual macro-enabled smoke test: navigation and direct MASTER return WORKING

Operator confirms that Excel requires `Enable Content` / macro activation for the application controls to function, and they routinely enable macros in the intended demo workbook. During the live macro-enabled session, the buttons appear to work; specifically, the newly added `ekaHistory_Master` / `← MASTER` button is present and **was clicked successfully**, returning to MASTER. Therapist statistics currently show no data because there are no finalized days in this workbook; this is expected given the fixture state and is NOT a report-generation failure. This is the first operator-reported manual runtime proof for the direct MASTER return button, complementing the prior read-only shape/action readback and strict VBA/UserForm integrity GREEN. Record this as navigation smoke-test GREEN, not as proof of all buttons, all workbook startup events, data-entry workflows, finalization, statistics population, patient-to-MASTER projection, save/reopen, or overall demo acceptance.

Macro activation is a required, expected step for the workbook's interactive functionality; do not repeatedly warn the operator not to enable macros in this project-specific test workflow. Continue to distinguish macro-enabled disposable demo testing from production/real-patient admission. The operator's statement that they routinely enable macros is not itself evidence that the workbook contains only fictional data; do not infer that. The next productive milestone is a controlled end-to-end demo workflow on the approved disposable fixture: identify and execute the next agreed core workflow that can be tested with its current data, then create/finalize a clearly synthetic test day only if the fixture and procedures permit, and verify therapist statistics from a finalized day. Do not claim the statistics are defective while no finalized days exist. Do not rerun already-GREEN navigation/VBA/OLE tests absent a relevant change. Frozen originals, production data, Apply/Restore and Gate 2 remain protected.


## 2026-11-29 — Universal treatment time/day groups; PC inventory staged

**Implemented and CI verified:** the shared `programme_mapping.split_weekly_cell` now requires exact positional equality between slash-separated time groups and weekday groups for every treatment. Ordinary one-time + one ungrouped multi-day pattern remains valid. Group pairs map left-to-right. Explicit ΕΦΑ same-weekday/different-time entries remain distinct. GitHub Actions run `46272048297`: Windows **3,009 passed / 33 warnings**, Ubuntu **3,009 passed / 31 warnings**, all 4 jobs SUCCESS. This is Python regression evidence, not native Excel or UI acceptance.

**Source review gap:** the current patient-program VBA editor still offers one time and one day-pattern control per treatment; it has not been extended to author multiple paired groups. The shared parser and granular weekly-slot reader support lossless grouped entries, but the interactive editor's multi-group input path remains OPEN.

**Uploaded manual read-only aggregate:** sheet `ΠΡΟΓΡΑΜΜΑ`, 5 non-empty F reclining cells, 19 U legacy-afternoon cells, 0 V pool cells; original attachment unchanged. This is the 10/11/2026 snapshot, not confirmation of a current manual. Existing seed gate must continue to stop on F/U/V.

**PC-only next action:** new privacy-safe `inspect_disposable_treatment_catalogue.py` and focused tests are staged. It reads only the disposable XLSM under `Excel/previews`, checks SETTINGS treatment catalogue, PATIENT_PLANNER headers and PROGRAM_WEEKLY_SLOTS presence, prints aggregate counts only, no patient/provider names or IDs, no macros, no save, before/after SHA check. CI run `46272846380` pending. After CI success, run against `H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm` and return output. Do not use the legacy `inspect_patient_planner_schema.py` because it emits patient names/IDs. Do not create/finalize a test day until the workbook's real-vs-fictional data context is established.


**CI completion update (29/11/2026):** GitHub Actions run `46272846380`, exact code/test HEAD `68f2fd8beb00ddc2f97e836d85b9adccf2c1e2d7`, completed **4/4 jobs SUCCESS**. Full regression: Windows **3,012 passed, 34 warnings**; Ubuntu **3,012 passed, 30 warnings**. The new privacy-safe disposable treatment catalogue inspector and its synthetic tests are included in this GREEN run. The later parser docstring-only correction is commit `70cd06c19993ab0b459ad601fb4a14449edb6f80` and changes no behavior. Actual local workbook inspection is still PENDING.

## 2026-11-29 — Practical DEMO workstream and next PC action

**Current objective:** stop adding unrelated isolated checks and move to a controlled, real Excel application workflow, while preserving the separation between a useful DEMO and final production acceptance.

**CI baseline:** GitHub Actions run `46272846380`, code/test HEAD `68f2fd8beb00ddc2f97e836d85b9adccf2c1e2d7`, 4/4 jobs SUCCESS. Windows 3,012 passed / 34 warnings; Ubuntu 3,012 passed / 30 warnings. Current branch HEAD at documentation update: `79282aef1d93bd74c20ea7bf712bd7229629ab2c` (documentation descendants). Do not repeat the full suite absent code changes.

**Next PC action — READY, not yet operator-executed:** run `Python/tools/inspect_disposable_treatment_catalogue.py` against `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm` after closing Excel and fast-forwarding a clean local branch. The inspector is openpyxl read-only; no Excel COM, macros or save. It reports only treatment catalogue labels, schema headers, duplicate headers, aggregate row counts, PROGRAM_WEEKLY_SLOTS presence/count, VBA presence and before/after SHA. It emits no patient names, PatientIDs or therapist names. Exit 0 is inventory completion/source unchanged, not schema readiness or operational acceptance. Do not use the legacy patient planner inspector that prints PII.

**Data context:** operator states names in this workbook may be former or current patients and are used for project work. Treat it as private/potentially real patient data, not fictional-only. Inventory only at this stage; no patient edits or synthetic day finalization. Do not publish patient-level output.

**Functional sequence after inventory:** confirm specialty menu/headers; select/create a separate suitable private disposable working copy; test patient registration/edit; test specialty assignment and later add/change/remove; verify PATIENT_PLANNER, granular PROGRAM_WEEKLY_SLOTS and established MASTER rendering; Save/Close/Reopen; then test ΦΘ replacement patient conflicts against all other specialties' weekday-specific slots. Day finalization/history/statistics require a separate approved disposable workflow. The editor's explicit remove action/effective-dated programme history and multi-group slash authoring remain open. The parser supports universal exact positional clock/day group pairing; legacy single-clock planner fields must not receive slash-separated time strings.

**Business rules:** Monday-Friday only; no weekend therapies; general 45-minute duration with established special exceptions; global equal-count slash groups paired left-to-right; hyphen means same time across joined days; preserve repeated weekday at distinct explicit times. ΦΘ itself has stable recurring times; variable other-specialty times are needed primarily to prevent patient conflicts during ΦΘ absence replacement. Afternoon layout remains deferred. Historical 10/11/2026 manual F=5/U=19/V=0 is not an approved full seed; do not bypass F/U/V or infer outpatient appointments.

**Not authorized:** Gate 2, positive operational receipts, Apply/Restore, real production workbook changes. Python CI, native Excel readback and operator acceptance remain separate statuses.


## 2026-11-29 — Grouped patient-program implementation status

The grouped-data foundation has advanced beyond the earlier single-group editor review:

- `patient_program_groups.py`: positional clock/day group expansion to weekly slot records.
- `weekly_slots_writer.py`: in-memory partition replacement with snapshots, rollback and full-source reader validation; no workbook save.
- `patient_program_bridge.py expand-vba`: emits one actual tab-delimited SLOT row per weekday/time record.
- `patient_program_current.py`: lossless parser for repeated CURRENT protocol rows.
- PC evidence: groups+writer+reader **26 passed**; bridge **15 passed** after delimiter correction; CURRENT parser **5 passed** after fixture correction.

Latest change in `patient_program_form_vba.py` preserves repeated CURRENT rows in per-treatment Collections, shows all rows in summary and blocks lossy legacy editing/auto-completion/save when multiple rows exist. New form source tests are pending PC execution.

**Current state is intentionally fail-closed, not feature-complete.** No actual multi-row editor exists; the grouped bridge is not invoked by VBA; the Python writer is not connected to the live Excel workbook; there is no coordinated transaction for PATIENT_PLANNER and PROGRAM_WEEKLY_SLOTS; no native Excel save-close-reopen proof exists. The legacy single-row path remains the only available save path.

**Next PC action:** run `python -m pytest -q Tests/test_patient_program_form_vba.py` after branch fast-forward. Next code milestone: real grouped editor and serialization; then a native VBA two-sheet snapshot/write/readback/save/rollback transaction; then disposable native Excel round-trip. No production/frozen workbook modifications. Do not repeat previously green tests absent relevant changes.


### 2026-11-29 — Form test expectation aligned with fail-closed save guard

PC run of `Tests/test_patient_program_form_vba.py`: **1 failed, 24 passed**. The only failure was a stale source-contract assertion expecting the former line `cmdSaveProgram.Enabled = DraftIsComplete()`. The implementation intentionally changed this to `cmdSaveProgram.Enabled = (DraftIsComplete() And Not HasMultipleCurrentGroups())` so a multi-row programme cannot be saved through the legacy single-row transaction. Updated the test to assert the new stricter behavior. Production VBA source was not changed for this test failure.

The revised test is committed but has not yet been rerun on the PC. Run only:
```powershell
$env:PYTHONPATH = "$PWD\Python"
python -m pytest -q Tests/test_patient_program_form_vba.py
```
Do not rerun unrelated previously-green test modules.


### 2026-11-29 — PC verification: repeated-CURRENT VBA form safety

The operator reran `Tests/test_patient_program_form_vba.py` after updating the stale save-button source-contract assertion.

- Result: **25 passed in 2.24s**.
- This confirms the current form source-contract tests, including ordered accumulation of repeated CURRENT rows, multi-row summaries, single-row legacy compatibility, and fail-closed protection against editing/auto-completing/saving multi-row programmes through the legacy one-row transaction.
- The previous 1-failed/24-passed run was a stale test expectation; the production VBA source was not changed for that failure. The test now asserts the stricter condition `DraftIsComplete() And Not HasMultipleCurrentGroups()`.

This is source-level verification only. A real multi-group editor, VBA invocation of the grouped bridge, coordinated two-sheet persistence/rollback, and native Excel save-close-reopen proof are still outstanding. No workbook was opened or modified for this test.


### 2026-11-29 — PC verification: VBA form repeated-CURRENT safety tests GREEN

The operator ran `python -m pytest -q Tests/test_patient_program_form_vba.py` after pulling the corrected source-contract assertion.

Result: **25 passed in 2.24s**.

The form source tests now pass with the stricter save-button condition that disables the legacy single-row save when repeated weekly rows exist. This verifies source-level safety logic only. It does not establish an interactive multi-group editor, grouped bridge invocation from VBA, two-sheet transactional persistence, or native Excel save-close-reopen.

Next implementation milestone is the actual multi-group editor surface. The current generated UserForm still has one day selector and one time selector; repeated existing groups are retained/displayed safely but cannot yet be edited or authored through dedicated group controls. Keep all multi-group save paths fail-closed until the coordinated transaction and disposable native Excel round-trip are complete.


## 2026-11-29 — ΦΘ replacement interval validation status

The replacement candidate filter and daily replacement hard check now compare appointment intervals, not only equal start times. The standard duration is 45 minutes; Ανακλινόμενο is 30 minutes. Four focused regressions and the final guided replacement call-site binding are included in GitHub Actions run `46306496297`, final HEAD `27e856e23cb95cfdeee01bf4525384f1e269f9ec`, **4/4 jobs SUCCESS** across Windows/Ubuntu full regression and synthetic safety.

This is source/CI GREEN only. It does not establish native Excel behavior. The permanent recurring-assignment helper `recurring_patient_conflict_ids` remains an exact-start-time check and requires a separate review. Multi-group patient-program UI authoring and the coordinated two-sheet save/rollback transaction remain incomplete and fail-closed. The PC-only catalogue inventory remains pending. No workbook was opened or modified; Gate 2, Apply/Restore and positive operational transactions remain closed.

## 2026-11-29 — Current status correction: patient-program grouped editor

The Master Continuity Guide was restored after detecting a branch documentation regression: active branch comparison against `27e856e23cb95cfdeee01bf4525384f1e269f9ec` showed 77 commits ahead, while the guide had been reduced from 4,445 lines to only §4.267. The full prior guide and current §4.267 were preserved; new §4.268 records the current implementation and boundaries. Restoration commit: `19d314e00bf0540d235898b9a7c5afcb876ec1dc`.

**Implemented in source, not yet operationally accepted:** repeated CURRENT rows are retained in ordered collections; the UserForm has draft-only grouped add/update/remove controls and read-only expansion validation; the bridge emits grouped SLOT rows. The new `patient_program_transaction.py` is an in-memory two-sheet coordinator with rollback, not a durable XLSM writer. It is not invoked by VBA. The UserForm's legacy save remains single-row only and blocks grouped state. No coordinated native Excel write/readback/save/rollback or Save/Close/Reopen proof exists.

**Native diagnostic:** Auto_Open regex and lowercase Windows bridge path corrections are present in current source. The latest operator diagnostic stopped on strict VBA runtime source mismatch (105 lines; line 9, column 30; P/p). CI for the exact current branch HEAD was not independently verified in this review. Keep the strict equality gate.

**Next:** verify exact-current-HEAD CI, then one PC rerun of the native patient-program form diagnostic. In parallel, implement the VBA-native two-sheet transaction and focused regression coverage, reusing the existing in-memory model where appropriate. Do not enable grouped save until native disposable readback and rollback evidence pass.

The 10/11/2026 uploaded manual remains historical, F=5/U=19/V=0, unchanged. Full real-data seed, clinical/outpatient approval and operator acceptance remain pending. Afternoon UI remains deferred for PC visual review. Gate 2, Apply/Restore and positive operational transactions remain closed.

### Additional blocker — grouped transaction must preserve MASTER

Source review confirms the in-memory grouped transaction clears legacy `PATIENT_PLANNER` cells, but the established `BuildTreatmentDisplay` in `patient_program_master_render_vba.py` reads only those cells. `reader.py` does overlay `PROGRAM_WEEKLY_SLOTS` for scheduling, but MASTER renderer does not. A naïve VBA integration would therefore lose the treatment display on MASTER. Do not enable grouped save until one-group legacy mirror and multi-group MASTER rendering are handled and verified. See Master Guide §4.269.

### 2026-11-29 — Grouped MASTER renderer source staged; pending verification

The renderer now prefers canonical PROGRAM_WEEKLY_SLOTS rows and groups them by clock plus optional display name, preserving repeated weekdays at different clocks. Legacy PATIENT_PLANNER display remains the fallback when no granular rows exist; malformed matching granular data stops rendering. Four source-contract tests were added. Code SHA `c1956ea38c5b719fe02e0246a2e9c569e019bc10`; test SHA `21671a349c184f49ddc3634f0b496497ab5f62fe`. No pytest/CI/native Excel result yet. The visual behavior and row-height/wrapping require a disposable native Excel check. Grouped Save remains blocked pending full coordinated transaction and independent MASTER readback. See §4.270.

### 2026-11-30 — Exact-HEAD CI GREEN

GitHub Actions run `46315266378`, exact HEAD `3b54f13fa13dff111a667b329236676db8cd39d8`: 4/4 jobs success. Windows and Ubuntu full suites each 3,095 passed; synthetic safety each 233 passed. Renderer source-contract tests are included. Native Excel/VBE installation, MASTER visual behavior, and durable Save/Close/Reopen remain unverified. Next: VBA-native grouped persistence transaction and three-surface readback/rollback; keep grouped Save fail-closed. See §4.271.

### 2026-11-30 — MASTER renderer source guard and native diagnostic prepared

Added strict SourceCell-to-PATIENT_PLANNER time-cell validation, an isolated renderer-only VBA installer, and a disposable native Excel install/save/read-only-reopen diagnostic. No patient data is written by this diagnostic.

Exact-HEAD CI run `46316572070` at `f1ab4ffbe8a1b07d40351f69e1ec797ba35f22b9`: Windows and Ubuntu full suites each 3,103 passed; synthetic safety 233 passed on both. All 4 jobs GREEN. Native diagnostic has not yet run on the user's PC; no visual render or durable grouped save is claimed. Next: PC disposable renderer install/readback, then a synthetic native render smoke test. See §4.272.

### 2026-11-30 — Native MASTER install diagnostic stopped; safe diagnosis improved

The PC native diagnostic stopped on unrelated VBA component inventory/source comparison (exit 2). The disposable output is deleted on failure; the final source-hash comparison was not reached. New diagnostic output identifies added/missing/changed component names only, without revealing VBA source or patient data. Exact-HEAD CI run `46317178297` at `cfe48548230fa1aa474bc229fe0e0a08d9a87e06`: 3,104 full regression tests passed on Windows and Ubuntu; synthetic safety 233 passed on both; 4/4 jobs GREEN. Rerun native diagnostic after syncing current HEAD to identify the exact component drift. No native MASTER render or grouped-save acceptance yet. See §4.273.

### 2026-11-30 — Grouped transaction module source and CI GREEN

Added isolated VBA transaction module `PatientProgramTransaction`, installer, source-only native install/readback diagnostic, and focused tests. The staged transaction validates SLOT response, existing weekly source, source-cell mapping, 45/30-minute patient interval overlaps, and writes weekly rows without shifting other patients. It preserves PATIENT_PLANNER only when one legacy clock/provider group is faithful; multi-group cells are cleared. It snapshots and verifies PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER, saves once, and restores in-memory snapshots on failure.

Exact-HEAD CI run `46413466606`: Windows and Ubuntu each 3,128 passed; synthetic safety 233 passed on each OS; 4/4 GREEN.

The module is not installed/executed natively, not wired to the form, and does not enable grouped Save. No native Save/Close/Reopen or durable rollback proof. Explicit group removal and therapist-capacity/cross-patient conflicts remain separate. Next PC gates: MASTER renderer install/readback, transaction module install/readback, then a separate synthetic native transaction fixture. See §4.274.

### 2026-11-30 — Synthetic native transaction harness prepared; CI GREEN

A from-scratch synthetic XLSM harness now covers single-group legacy mirror, multi-group legacy clear, ΕΦΑ same-weekday/different-time roundtrip, second-patient preservation, and forced post-write rollback across PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER. It checks exact VBA source after Save/Close/ReadOnly-Reopen and does not accept or open any patient-care workbook.

Exact-HEAD CI run `46416168595`: Windows and Ubuntu each 3,142 passed; synthetic safety 233 on each OS; all four jobs GREEN. Native harness still needs execution on the PC. The grouped transaction is not wired to the form and Save remains fail-closed. See §4.275.

### 2026-11-30 — Explicit CLEAR semantics added to grouped programme source

Implemented explicit `CLEAR\tPatientID\tTreatment\tSourceCell` records end-to-end through the editor bridge, UserForm validation and native VBA transaction parser. Only a treatment with prior CURRENT rows can be intentionally cleared after entering group-edit mode and removing all groups; an empty new draft cannot silently clear data. Native transaction verifies the exact source-cell mapping and includes the cleared partition in its snapshot, rollback and weekly/MASTER readback flow.

Exact-HEAD CI run `46419692577` at `fcac94ce2fb4b7b00a54d649b2c6886d8fe9c6a9`: Windows/Ubuntu full regression 3,155 passed each (31 warnings each); synthetic safety 233 passed each; 4/4 jobs GREEN. Native Excel execution and Save/Close/Reopen remain pending. Grouped Save remains disabled. See §4.276.

### 2026-11-30 — CLEAR safety refinement; all-program-empty remains blocked

The explicit CLEAR protocol is now deliberately restricted to a mixed SLOT+CLEAR response. The form builder, Python bridge and native VBA parser all reject CLEAR-only responses with zero SLOT records until the all-program-empty policy is explicitly approved. The form also tracks prior CURRENT groups and enters group-edit mode before removing a final single legacy group, preventing stale draft values from re-creating it. The native transaction rejects CLEAR when that patient+treatment has neither existing weekly rows nor a nonblank legacy planner schedule.

The synthetic native harness now covers mixed SLOT+CLEAR (clear synthetic ΦΘ while replacing with Εργο), in addition to single-group mirror, multi-group clear, ΕΦΑ repeated weekday/distinct clock and forced rollback. It retains five synthetic XLSM outputs and does not open a patient-care workbook.

Exact-HEAD CI run `46421724036` at code/test HEAD `9fd49327e098c76c34c3461650c3f5760dbcd250`: Windows full regression 3,159 passed / 32 warnings; Ubuntu 3,159 passed / 28 warnings; synthetic safety 233 passed on each OS; 4/4 SUCCESS. Native Excel execution remains pending.

The full Master Continuity Guide was restored from the intact prior version and re-verified at 4,772 lines after adding §4.276. The complete historical chapters and §4.275 synthetic-harness checkpoint remain present.

Next PC gates: rerun MASTER renderer diagnostic using component-name delta; run isolated transaction-module install/readback; then run the five-output synthetic native harness. Only after all native gates pass may the Save button be wired. Grouped Save remains disabled. See Master Guide §4.276.


### 2026-11-30 — Grouped editor draft-selection safety correction

A source review identified that the UserForm retained a module-level selected group index across treatment changes. This could misdirect a later Update into another treatment's ordered group collection. Uncommitted group edits/new-group values could also be silently discarded by switching treatments or pressing New.

The draft-only form now compares visible values with the selected group's stored values, blocks treatment switching until Update/Add, restores the prior treatment selection when blocked, resets the selected group index before loading a different treatment, and blocks New while visible values remain uncommitted. A source-contract regression test covers these guards.

Code/test HEAD: `442bac2dd5bcd7645d566476126f5827a1055342`. Exact-HEAD CI is pending; prior CI at `9fd49327e098c76c34c3461650c3f5760dbcd250` does not cover this change. No local/native Excel test is claimed. Grouped transaction remains unwired; grouped Save, Gate 2 and Apply/Restore remain closed.

### 2026-11-30 — Grouped Patient Program current continuation
The current grouped transaction and UserForm draft-safety checkpoint is in Master Guide §4.278. Tested code/test HEAD `4d240dc8e7248780994f6daa0dee5887e8375e28`; branch tip `783f7bb242df27abb6733cdb76ef180af15764d4` is documentation-only after that head. Exact-HEAD CI run `46441830773`: 3,169 passed Windows, 3,169 passed Ubuntu, synthetic safety 233 each, 4/4 SUCCESS. Native MASTER renderer, transaction-module install/readback and seven-output synthetic Excel execution remain PC-only. Grouped Save is not wired.


### 2026-11-30 — Legacy-only grouped patient overlap guard (source/test; CI pending)

The native grouped transaction previously compared incoming SLOT records with unchanged weekly rows but could miss an unchanged treatment represented only in legacy PATIENT_PLANNER. The production overlay contract preserves those legacy treatment pairs unless their own granular weekly partition exists.

The candidate validator now includes legacy-only PATIENT_PLANNER schedules for every unchanged treatment without weekly rows. Blank day patterns and all Python-reader daily aliases (`Καθ/να`, `Καθημερινά`, `Καθημερινό`) expand Monday-Friday; accepted legacy weekday aliases are normalized. The native synthetic fixture also seeds non-overlapping `Καθημερινά`, `Καθημερινό` and `Δ-Τρ-Τε-Πε-Π` schedules to exercise the parser. Missing headers, invalid time/day values and missing required ΦΘ/robotic therapist fail closed. All candidate intervals are checked before workbook writes.

Focused transaction tests and an additional native synthetic legacy-only overlap rejection case were added. The native harness now defines eight XLSM outputs. Current branch/code-test snapshot: `ba722d602b245523951e710c98ddd5e87b174ef1`; exact-HEAD CI is pending. Last GREEN baseline is run `46441830773` at `4d240dc8e7248780994f6daa0dee5887e8375e28` (3,169 Windows/Ubuntu tests, 233 safety tests per OS). Do not reuse that run as evidence for the new changes.

No native Excel execution, workbook save, or patient-data write is claimed. Grouped Save remains disabled; MASTER renderer and transaction-module native install/readback plus the eight-output synthetic native harness remain PC-only. See Master Guide §4.279.

### 2026-11-30 — Grouped Patient Program legacy-only overlap guard exact-HEAD CI GREEN

Code/test HEAD `a3912e1c5f0acbf60fd1c6b547fa28050b65b3f3`; GitHub Actions run `46450118539`, 4/4 SUCCESS. Windows full regression 3,176 passed / 30 warnings; Ubuntu 3,176 passed / 28 warnings; synthetic safety 233 passed on each OS.

The only failure in the prior run was a stale source-contract expectation using `weeklyTreatments.Exists(legacyTreatment)`. The VBA implementation stores the normalized treatment string in `treatment`; the test was aligned to the actual loop and dictionary key. No VBA behavior changed in this correction.

Status: SOURCE/PYTHON CI GREEN for exact HEAD. Native Excel install/readback and execution of all eight synthetic XLSM scenarios remain pending. Native UserForm interaction remains untested. Grouped Save remains disabled and transaction remains unwired. Cross-patient therapist capacity/overlap, all-program-empty policy and failed-Save crash durability remain unresolved. No patient-care workbook was opened or modified.

### 2026-11-30 — OPERATOR_RESOLUTION evidence artifact/reader source CI GREEN

Added `Python/rehab_excel/daily_input_operator_resolution.py` with an explicit record builder, strict canonical decoder, caller-record validator, exact operation/inventory binding validator, exclusive evidence-root writer and readback. The builder requires an explicit decision-record ID, resolution mode and exact target-session set; it does not treat the lifecycle enum as proof of operator review. `OPERATOR_RESOLUTION` verifier contract scope now includes operation ID linkage, pending inventory SHA-256, resolution mode and exact pending target set.

Exact code/test HEAD `88ccdc819bf37a404691e8547bc6b7d9b5f26825`; GitHub Actions run `46452119076`, 4/4 SUCCESS: Windows 3,193 passed / 31 warnings; Ubuntu 3,193 passed / 28 warnings; synthetic safety 233 per OS.

Status remains **artifact/reader source GREEN; trusted operator authentication NOT IMPLEMENTED**. The self-digest is not a signature. The `REPLACEMENTS_REOPEN` adapter still needs integration with this artifact, and both phase evidence obligations must remain distinct. No journal, Apply/Restore, Gate 2 or production workbook action is enabled.

### 2026-11-30 — OPERATOR_RESOLUTION / REPLACEMENTS_REOPEN paired report integration GREEN

The replacements-reopen phase adapter now requires an operator-resolution artifact, reads and rebinds it to the exact previous operation/resolved operation/pending inventory, rechecks its SHA-256 after native capture, and writes a separate `INDETERMINATE` OPERATOR_RESOLUTION report next to the REPLACEMENTS_REOPEN report. Distinct report IDs and evidence-root/path collision checks are enforced. The operator report deliberately remains non-authorizing; its verifier is NOT_IMPLEMENTED. REPLACEMENTS_REOPEN remains REPORT_ADAPTER_ONLY and is likewise rejected by positive phase validation.

Exact code/test HEAD `740875cd34d1ea8cebf9a0cf7dee426a9d4079a8`; run `46455405424`, 4/4 SUCCESS: Windows 3,197 passed / 29 warnings; Ubuntu 3,197 passed / 31 warnings; synthetic safety 233 per OS.

Status: paired artifact/report source path GREEN only. Native Excel capture was mocked in synthetic tests; no trusted operator authentication, phase receipt/journal integration, Apply/Restore, Gate 2 or operational acceptance. No production workbook touched.

### 2026-11-30 — INDETERMINATE-to-receipt promotion guard GREEN

Added a focused transaction-receipt regression. An OPERATOR_RESOLUTION report marked `INDETERMINATE` cannot be converted into a success receipt; the receipt codec continues to accept only `VERIFIED` evidence. No weakening of receipt or phase authorization rules.

Exact code/test HEAD `f890a0d312c1686beb24e36da5edc0b76fba3982`; run `46456086835`, 4/4 SUCCESS: Windows 3,198 passed / 29 warnings; Ubuntu 3,198 passed / 31 warnings; synthetic safety 233 per OS.

Next mobile-safe work: read-only audit of multiple-evidence receipt chaining and trusted verifier-registry/attestation provenance. No journal append, Apply/Restore or Gate 2.

### 2026-11-30 — Complete ordered receipt bundle structural validation GREEN

Implemented `validate_transition_receipt_bundle()` to enforce the complete evidence obligations for a single journal transition. The function derives required evidence internally, checks exact count/order, unique receipt IDs and evidence locators, validates the per-receipt operation/verifier binding, chains predecessor digests across receipts, and verifies exact artifact bytes within the evidence root. The pending-decision resolution transition requires OPERATOR_RESOLUTION then REPLACEMENTS_REOPEN.

Synthetic coverage includes valid paired bundle, missing/extra evidence, reordered/duplicate receipts, broken predecessor link and artifact tampering.

Exact code/test HEAD `b57d36f04e30579cc7464d3490eea7a56f10e7af`; run `46461929505`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety 233 per OS.

Status remains non-authorizing: verifier registry provenance is not authenticated; OPERATOR_RESOLUTION is INDETERMINATE / NOT_IMPLEMENTED; REPLACEMENTS_REOPEN is REPORT_ADAPTER_ONLY. No journal append, Apply/Restore, Gate 2 or production workbook mutation.

### 2026-11-30 — Trusted verifier deployment boundary documented

Reviewed the attestation threat model and current code. The untrusted claim parser does not verify signatures; `require_trusted_verifier_attestation()` always denies. Registry status: 5 REPORT_ADAPTER_ONLY, 5 NOT_IMPLEMENTED, 0 IMPLEMENTED. Structural receipt bundle validation does not authenticate report/receipt provenance.

Documented the required administrator decisions: trust-root/key custody, approved verifier build provenance, separation of duties, trusted time/revocation/replay/offline policy, and Windows deployment/evidence retention. No key generation or signer implementation.

Next safe work: read-only review of durable journal-to-receipt linkage and crash recovery. Current journal payload does not contain a receipt-bundle digest; schema and write paths remain untouched.

### 2026-11-30 — Journal-to-receipt linkage gap documented

Read-only audit confirms current journal rows have no receipt-bundle digest/pointer. The native sheet appender stages a row without saving; VBA supports only PREPARED persistence/readback; non-PREPARED transition tooling is proposal-only. No receipt orchestrator, durable receipt store or crash-recovery executor was found in the inspected code path.

The receipt bundle validator remains structural and standalone. Next safe work is a non-mutating linkage proposal and crash-state table. No journal schema, VBA, workbook or Apply-gate change.

### 2026-11-30 — Receipt-to-journal linkage proposal (design only)

Completed a read-only architecture proposal at `Documentation/DAILY_INPUT_RECEIPT_JOURNAL_LINKAGE_AND_RECOVERY_PROPOSAL_20261130.md`. It covers immutable bundle manifest design, journal payload pointer alternatives, PREPARED revision 0, legacy history/migration, persistence ordering, idempotency and crash-state recovery. Option A (journal payload stores bundle locator + digest) is recommended for review only and is not approved.

Status remains NOT IMPLEMENTED: no durable receipt-bundle store, journal pointer, receipt publisher, crash-recovery executor, trusted signer or phase orchestrator. No schema/VBA/workbook/Apply/Restore change. The proposal is non-authorizing and does not change Gate 2.

**Documentation CI confirmation:** proposal/documentation HEAD `6443c4d9e0c1f67cade14c1f567e8f006152bd8e`, run `46463880279`, 4/4 SUCCESS (Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety both SUCCESS). Code/test baseline remains `b57d36f04e30579cc7464d3490eea7a56f10e7af`.

### Proposal review refinement — genesis and report attestation binding

The linkage proposal now explicitly requires a dedicated PREPARED revision-0 genesis-bundle validator and receipt-v2 fields binding exact phase-report and attestation locators/digests. The complete chain must be receipt -> report -> evidence and attestation -> exact report. The existing bundle validator is structural only; current report contract statuses and unconditional attestation denial prevent any positive receipt today.

Proposal refinement commit `2177337cd3874ff93039a8e7d3a311d2b5eae2a5`. Design only; no code/schema/VBA/workbook changes.

**Proposal refinement CI:** exact documentation HEAD `070ea2bc3206bed004aabb80618d9a3e8c68a052`, run `46464712652`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety both SUCCESS. Refinement was documentation-only.


## 2026-11-30 — Patient Program native module gates GREEN; eight-output synthetic harness next

Both independent native module installation/readback gates have passed on the operator's PC. MASTER renderer output: `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm` (66 unrelated VBA components preserved; 67 after reopen). PatientProgramTransaction output: `H10_TRANSACTION_NATIVE_RETRY_20261130_231752.xlsm` (67 unrelated components preserved; 68 after reopen). Both source workbooks remained unchanged, macros were disabled during provisioning, and no patient data or grouped transaction execution occurred.

Exact executable code/test HEAD `bca66cd6bcf54b0154f6c7d6a638f10d8b481e49`, Actions run `46514246217`: 4/4 SUCCESS; Windows 3,207 passed / 29 warnings; Ubuntu 3,207 passed / 31 warnings; synthetic safety 233 per OS.

**Next PC action:** after closing all Excel windows and syncing the latest branch, run only `Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`. The harness builds eight synthetic XLSM candidates from scratch using fictional IDs and does not accept/open any source workbook. It executes transactions only in those isolated synthetic files, then saves/closes/reopens read-only and verifies all scenarios. Preserve all eight outputs and the complete log. Stop on any SAFETY_STOP.

Grouped Save remains unwired/disabled. Do not repeat the two module install/readback gates or the full regression. No patient-care workbook transaction is authorized; UserForm interaction, cross-patient therapist capacity, all-program-empty policy and failed-Save crash durability remain open.


## 2026-12-01 — Live GitHub/PC state reconciliation; Patient Program next gate unchanged

Live branch HEAD at review: `f880e074715551e42add1aba45500ae1fe914e3c`. The last executable code/test HEAD is `d4ef34ee7ae889c547e7f41eedc12c39631ca244`; GitHub Actions run `46522096891` is exact-HEAD **4/4 SUCCESS**:
- Windows full regression: **3,208 passed / 30 warnings**.
- Ubuntu full regression: **3,208 passed / 28 warnings**.
- Synthetic safety jobs: SUCCESS on both Windows and Ubuntu.

The three commits from `d4ef34ee7ae889c547e7f41eedc12c39631ca244` to branch HEAD `f880e074715551e42add1aba45500ae1fe914e3c` modify only the three continuation documents (SESSION_START_HERE, NEXT_SESSION_HANDOVER, POWERSHELL_OPERATOR_EXECUTION_STANDARD). No executable code or tests changed after the exact code/test GREEN baseline.

### Operator PC snapshot received 2026-12-01

- Local branch: `work/afternoon-medical-scope-20261115`.
- Local HEAD: `fdba7c7190ec3638493b4a1031f7e9bfe28e1051`.
- Local `git diff --stat`: empty; the supplied `git status --short` shows untracked items only, not modified tracked files.
- Untracked items include historical test/log outputs, forensic backups and extracted VBA sources, `PATIENT_SCHEDULING_PREVIEW.xlsm`, preview folders, and several oddly named root files. Preserve all of them. Do not use `git clean`, delete, stash or reset.
- GitHub compare confirms local HEAD is an ancestor of live branch HEAD: remote is **11 commits ahead, 0 behind**, with no divergence. The 11 commits affect five paths: the PatientProgramTransaction source, its source-contract tests, and three continuation documents.
- The previous PowerShell preflight stopped because it treated every untracked file as a dirty worktree. That guard was too broad. It correctly prevented the pull and harness from running, but it did not identify tracked modifications.

### Correct next PC sync procedure

Do not require an entirely empty `git status --short`. Require:
1. correct branch;
2. no staged or unstaged tracked modifications (`git diff --quiet` and `git diff --cached --quiet`);
3. fetch the exact branch;
4. verify local HEAD is an ancestor of `origin/<branch>` (fast-forward only);
5. compare incoming tracked paths against the full untracked list, case-insensitively on Windows, and stop if any exact path or file/directory ancestor collision exists;
6. only then `git merge --ff-only origin/<branch>`.

The supplied untracked inventory has no apparent overlap with the five incoming tracked paths, but the PC script must compute and print the conflict check rather than assume it. Preserve all untracked files and backups.

### Patient Program acceptance boundary

The two native module installation/readback gates remain GREEN and must not be repeated. The eight-output native synthetic transaction harness remains the next PC-only diagnostic. It must run only from a fresh output directory with fictional IDs, with all Excel windows closed, and preserve all eight XLSM candidates and the full log. Do not run it against H10 or any patient-care workbook.

Still open after that harness: native UserForm interaction; cross-patient therapist capacity/overlap; all-program-empty policy; failed-Save crash durability; and operational acceptance. The harness's forced post-write failure proves in-memory pre-save restoration and unchanged disk readback for its synthetic fixture, not crash durability during Save. Grouped Save remains unwired/disabled. No Gate 2, Apply/Restore or patient-care transaction is authorized.


## 2026-12-01 — Cross-patient therapist overlap review (design-only)

Read-only source review confirms the grouped transaction validates the target patient's complete candidate schedule only. The VBA interval validator filters pairs by equal PatientID. The bridge validates the selected patient's draft only. The existing recurring therapist conflict helper checks same provider + exact same start time + overlapping weekday pattern, but does not detect different-start interval overlaps and is not wired into the grouped transaction. The weekly source consistency validator is also patient-scoped. See Master Guide §4.290.

The therapist daily-capacity audit distinguishes occupied clock slots from delivered sessions and unique patients; multiple patients/sessions can share a slot. Do not infer a universal capacity limit from session/patient counts. A cross-patient rule needs an explicit shared-slot/capacity policy and source-bound exception semantics before implementation.

All-program-empty remains blocked. The forced rollback test is pre-Save/in-memory only, not failed-Save crash durability. No code/test/VBA/workbook change was made. Grouped Save remains disabled.


## 2026-12-01 — Current remote checkpoint and PC sync procedure

Live branch HEAD at this checkpoint: `de1815b37b8d5fe67127886d11aabf8c2a2d2a29`. Last executable code/test HEAD: `d4ef34ee7ae889c5477e41eedc12c39631ca244`, exact CI run `46522096891` was 4/4 SUCCESS (Windows 3,208 passed / 30 warnings; Ubuntu 3,208 passed / 28 warnings). The later documentation-only commit `de1815b` also completed exact-HEAD CI run `46680079410` 4/4 SUCCESS (Windows 3,208 passed / 30 warnings; Ubuntu 3,208 passed / 28 warnings; both synthetic safety jobs SUCCESS).

Local PC snapshot previously supplied: branch correct, HEAD `fdba7c7190ec3638493b4a1031f7e9bfe28e1051`; no staged/unstaged tracked modifications were shown, but untracked forensic backups, XLSM previews, VBA extracts and test/log artifacts exist. GitHub compare showed the remote 13 commits ahead and 0 behind. Preserve every untracked item.

The earlier STOP was caused by treating any untracked item as a dirty worktree. The corrected complete PowerShell block is in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md` under “Exact safe PC fast-forward block”. It checks tracked cleanliness, fetches, verifies fast-forward ancestry, checks all incoming tracked paths against untracked paths for case-insensitive exact/file-directory collisions, confirms Excel is closed, then performs only `git merge --ff-only`. No clean/stash/reset/delete is used.

The eight-output synthetic native transaction harness remains the next PC-only step after successful sync. It covers target-patient grouped transaction success/rejection and pre-Save rollback only. It does NOT validate cross-patient therapist overlap and does NOT prove crash-durable rollback during Excel Save. Keep grouped Save disabled until the separate open policy/validation and operational gates are satisfied.


## 2026-12-01 — Provider ownership reconciliation

Live branch HEAD reviewed: `5776c3b75a26602379e8f23840135dafc33a4e64`. Executable code/test HEAD: `6b6f6953c29fbb0fb3d764633f145f128a62cc27`, exact CI run `46692391925` 4/4 SUCCESS. Documentation-only live HEAD exact CI run `46692575785` 4/4 SUCCESS. The exact passed-test count was not extracted; do not reuse the pre-correction 3,216 count.

Read-only source reconciliation found a split contract: the automatic patient-program solver treats only ΦΘ as provider-owned; persisted grouped weekly storage and the native transaction require a named provider for ΦΘ and Ρομποτικό. Robot's persisted provider reservation meaning remains unresolved. Optional Εργο/Λογο/Ψυχ names are display metadata. The interval helper does not filter provider roles or build the effective all-patient schedule. No operational integration or code change is authorized until Robot resource semantics and exact shared-slot authorization are explicit. Details: `Documentation/PROVIDER_ROLE_CONTRACT_RECONCILIATION_20261201.md` and Master Guide §4.294.

Grouped Save remains disabled. PC next: safe fast-forward using the tracked-cleanliness/untracked-collision block, then the eight-output synthetic native transaction harness in a fresh output directory with Excel closed. Preserve all untracked evidence and outputs. No crash-durability, UserForm or operational acceptance is implied.


## 4.295 — Synthetic native transaction harness fresh-output-directory gate (2026-12-01)

**Code/test commit:** `6a2bc883ed8311c615d87c0b9cc08bcca535dc31`. A mobile-safe review of the next PC diagnostic found `Python/tools/diagnose_patient_program_transaction_synthetic_native.py` allowed an already existing `--output-dir` via `mkdir(parents=True, exist_ok=True)`. Although individual output names included timestamps, this allowed mixing a new native attempt with preserved prior failure/forensic evidence. The harness now creates the folder with `exist_ok=False`, failing before the first Excel instance if it already exists, whether empty or populated. No path is cleaned, deleted, reset, overwritten or reused. The caller must pass a unique **non-existing** directory; do not pre-create it.

Two focused tests in `Tests/test_diagnose_patient_program_transaction_synthetic_native.py` exercise existing-empty and existing-populated directory rejection. The populated-case test also verifies the prior XLSM evidence bytes remain unchanged. The already-established collision checks for eight candidate filenames are retained. The change is limited to the Python diagnostic and its tests; native VBA, grouped save, workbook schemas, patient data and unrelated code remain untouched.

**CI evidence:** GitHub Actions run `46701066783` was queued/running when recorded, so this new exact code/test SHA is **NOT YET CI GREEN**. Do not copy the earlier 3,215/OS result onto it. Once the exact run completes, record its four conclusions and test counts. The two native module installation/readback gates remain GREEN without rerun; the eight-output synthetic native transaction harness remains PENDING PC execution. No cross-patient provider/capacity policy, native UserForm, crash-durable rollback, operational acceptance, Gate 2 or Apply/Restore is proven or authorized.


## 2026-12-01 — Native synthetic evidence manifest preparation, exact CI GREEN

**Executable code/test HEAD:** `482f50c3a0036d79b2df600d4371b7ae56e2792b`. **Exact GitHub Actions run:** [46701601448](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/46701601448) **4/4 SUCCESS**. Windows full regression: **3,221 passed / 29 warnings**; Ubuntu: **3,221 passed / 28 warnings**. Synthetic safety jobs: **233 passed per OS**. Four new focused tests cover the evidence-manifest normal path, seven-case rejection, corrupt-XLSM rejection and existing-manifest no-overwrite. This is GitHub Python source evidence, **NOT** native Windows Excel COM execution of the eight cases.

The eight-output synthetic native harness now calls `_write_verified_evidence_manifest` **only after all eight native scenarios and their existing read-only reopen checks have succeeded**. It verifies eight distinct XLSM files, prevents outside-directory paths, rejects missing/empty/unreadable ZIP packages, verifies every VBA project member exists and the package's ZIP checksums, and records the exact filename, size and SHA-256 per case. A fresh `DIOMIL_SYNTH_GROUPED_EVIDENCE.json` is created exclusively with `schema_version=1`, `case_count=8`, `operational_acceptance=false`, and `crash_durable_save_proven=false`. Missing/corrupt cases do **not** create a success manifest and their artifacts remain untouched. Existing manifest cannot be overwritten.

**Current safety boundary:** no change to production VBA, UserForm save wiring, patient data or Excel source. The two native module installation/readback gates remain GREEN and are not repeated. The eight-output native harness is still **PC-only/PENDING**, and a manifest is mechanical artifact evidence, not proof of cross-patient provider/capacity policies, a failed-Save crash recovery path, native UserForm acceptance or real-data demo delivery. The next PC action remains tracked-cleanliness/collision-guarded fast-forward and an exclusive **non-existing** new output directory for the one eight-case run. Preserve all forensic outputs; Grouped Save remains disabled; no Gate 2 or Apply/Restore.


## 4.297 — Grouped Save wiring source audit: deliberately not connected

Read-only review of the exact source at executable HEAD `482f50c3a0036d79b2df600d4371b7ae56e2792b` confirms the UserForm has a read-only grouped validation path but no grouped persistence call. `cmdValidateGroups_Click` invokes `ExpandPatientProgramGroups`, counts SLOT/CLEAR results and explicitly reports that no Excel save occurred. `cmdSaveProgram_Click` still calls `SavePatientProgramAtomic`; `UpdateDraftStatus` disables the Save button when multiple current groups exist; and the old save routine itself rejects multiple groups rather than collapsing them. The native `PersistGroupedPatientProgram` routine exists but has no UserForm caller. Existing regression test `test_new_transaction_is_not_wired_and_grouped_save_remains_fail_closed` explicitly protects this fail-closed state.

The native UserForm diagnostic only installs the form on a disposable XLSM and reads back source/designer controls after save/close/reopen. Its own source explicitly says it does not invoke the form or write patient data. Therefore actual UserForm interaction remains untested. The eight-output native transaction harness directly calls the native transaction, independently of the UserForm.

The native transaction's interval check is intra-patient: `TxValidateSlotIntervals` compares PatientID and weekday equality. Cross-patient provider capacity is not checked. The isolated interval helper remains unintegrated, and provider ownership, Robot's persisted-provider resource meaning, exact shared-slot authorization, all-program-empty policy and failed-Save crash durability remain blockers as detailed in §§4.290-A, 4.290-B and 4.294. Do not enable multi-group Save by merely removing the UI guard.

Full source references, evidence boundaries and the safe six-step sequence are in `Documentation/PATIENT_PROGRAM_GROUPED_SAVE_WIRING_AUDIT_20261201.md`. No source code, tests, VBA, workbook, patient data or Save wiring changed in this audit. Keep Grouped Save disabled pending the required PC native run, UserForm interaction and business-policy decisions.


## 4.298 — Existing shared-slot approval precedents and scope boundary

A read-only review of the original requirements found two existing exact-membership approval patterns. `trial_admission_gate.py` uses optional local-only `ΕΓΚΡΙΣΕΙΣ_ΚΟΙΝΩΝ_SLOTS` with `Therapist | Weekday | StartTime | PatientIDs | Decision`, requiring `APPROVED_SHARED` and an exact current patient-ID member set; stale, partial, duplicate or malformed approval blocks trial admission. `afternoon_shared_slot_gate.py` independently implements exact-member approval for afternoon ΦΘ only and rejects staggered overlapping intervals. Both are useful design precedents, but neither is connected to Patient Program Grouped Save.

Do not copy the trial-admission gate unchanged: its current shared-group builder groups every nonblank `therapist_name` and its approval key has no provider-role/treatment-class dimension. Patient Program's optional Εργο/Λογο/Ψυχ names are display metadata, not exclusive physiotherapist reservations. The afternoon gate is expressly afternoon-only. Neither approval artifact automatically authorizes a new morning recurring shared appointment.

The operational requirements distinguish **capacity** from **conflict**: a legitimately approved shared clock slot counts once toward distinct-timeslot capacity, but same-provider/day/time across patients remains a conflict unless exact current membership is explicitly approved. H10 historical aggregate exception counts are not permission for a future recurring slot. A Patient Program approval design must therefore bind provider/resource identity and role, weekday, exact start time, exact current PatientID member set, treatment/resource class and applicable duration, decision and provenance. The effective all-patient schedule must be assembled with weekly-over-legacy overlay before applying it. Robot's persisted provider meaning remains unresolved. Full source reconciliation: `Documentation/SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

No code/tests/VBA/workbook/patient data changed. Grouped Save remains disabled; no existing local-only approval sheet is assumed present or populated.


## 2026-12-01 — Native grouped transaction VBA readback stop and forensic next action

Exact executable code/test HEAD `c0a43d2e6850d4ee90e6262893b1c7925a421430`, exact Actions run `46715816116`: 4/4 SUCCESS; Windows 3,224 passed / 30 warnings; Ubuntu 3,224 passed / 31 warnings; both synthetic safety jobs SUCCESS. This does not constitute native Excel COM acceptance.

PC sync reached `b7fdfe7cb1b81154353fd9744afa1a68a2340e31` safely: 19 incoming tracked files, 57 untracked files preserved, zero collisions. The native harness then stopped at its first single-group candidate in `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010`, log `DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010.log`, exit 2: `VBA source readback mismatch after reopen: PatientProgramMasterRender`. The macro returned and the candidate was saved, but read-only source verification failed before persisted-data assertions. The other seven cases did not run; no success manifest exists.

Preserve the output folder, XLSM and transcript unchanged. Do not open/save, delete, rename, overwrite, or rerun the native harness yet. New tool `Python/tools/inspect_patient_program_vba_readback.py` is read-only: Excel ReadOnly=True, AutomationSecurity=3, events disabled, no Save call. It compares both VBA modules against exact GitHub source, reports hashes/line counts/first differing line, column and Unicode code points, and can write exclusive text dumps to an existing folder. Three focused pure-Python tests validate newline normalization and detailed mismatch reporting.

After syncing the inspector commit, run this single forensic command sequence, not the transaction harness:

```powershell
$dir = Join-Path $PWD 'Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010'
$candidates = @(Get-ChildItem -LiteralPath $dir -Filter 'DIOMIL_SYNTH_GROUPED_SINGLE_*.xlsm' -File)
if ($candidates.Count -ne 1) { throw "SAFETY STOP: Expected exactly one SINGLE candidate, found $($candidates.Count)" }
python Python/tools/inspect_patient_program_vba_readback.py --workbook $candidates[0].FullName --dump-dir $dir
$inspectExit = $LASTEXITCODE
"READBACK_INSPECTOR_EXIT_CODE=$inspectExit"
```

Send complete output. It may add two new uniquely named text files only; it will not alter the XLSM. Stop if either dump path already exists. Do not weaken source equality/case rules until the measured diff establishes the exact Excel transformation. Retry native cases only after a narrowly tested correction. Grouped Save remains unwired/disabled; cross-patient provider/Robot semantics, shared-slot approvals, all-program-empty policy, failed-Save crash durability, real UserForm interaction and operational acceptance remain open. No Gate 2, Apply/Restore or patient-care transaction authorized.


## 2026-12-01 — VBA identifier case collision isolated; targeted native source-readback smoke added

**Exact code/test HEAD:** `9eaddd43393b6770fd9de24162d7cf9fed26b56d`. Exact GitHub Actions run `46718780446`: **4/4 SUCCESS**. Windows full regression: **3,228 passed / 30 warnings**; Ubuntu: **3,228 passed / 31 warnings**. Synthetic safety jobs: **233 passed on Windows and 233 passed on Ubuntu**.

Read-only Excel inspection found the renderer's sole first reported difference at line 238, column 18: `FirstLine` versus `firstLine`; both modules otherwise had equal line counts, and the transaction module matched exactly. Source review found the cause: the renderer function `FirstLine` and transaction module local variable `firstLine` share one case-insensitive VBA identifier. The VBE recased the renderer symbol when the second module was installed. Renamed the transaction local to `txMasterPatientDisplayLine` and added a regression guard; transaction logic/API unchanged.

New PC-only tool `Python/tools/diagnose_patient_program_vba_source_readback_native.py` installs both modules into a fresh synthetic XLSM, verifies exact source immediately after install and after the second module install, saves/closes, then reopens read-only with macros force-disabled and verifies both modules again. It requires a brand-new output directory and preserves all artifacts. It does not execute the transaction macro or access patient-care workbooks.

Preserve failed first attempt and its XLSM, readback dumps and log in `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010` unchanged. The eight-case harness is still incomplete: stopped in first case, seven not run, no success manifest. Run the new source-readback smoke first after safe sync to exact code/test HEAD `9eaddd43393b6770fd9de24162d7cf9fed26b56d`. Only after exact pre-save and post-reopen source checks are GREEN may a new eight-case harness run begin in another fresh output directory. Grouped Save remains disabled; no Gate 2/Apply/Restore or production transaction authorized.


## 2026-12-01 — Diagnostic wrapper focused tests reported GREEN

Operator reported `59 passed in 3.46s` and `DIAGNOSTIC_WRAPPER_TESTS=GREEN`. The result is recorded in `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. The supplied console excerpt did not include local HEAD, exact command or test-file list; do not infer them. This is focused Python diagnostic-wrapper evidence only, not native eight-case transaction acceptance. Before the next native run, verify the wrapper source exists at the synchronized live code/test HEAD. Keep Grouped Save disabled.
