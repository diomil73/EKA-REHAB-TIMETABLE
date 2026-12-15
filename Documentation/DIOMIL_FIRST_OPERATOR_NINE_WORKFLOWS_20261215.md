# DIOMIL — Πρώτες εννέα επιχειρησιακές δοκιμές που όρισε ο χειριστής

**Εντολή χειριστή, 15/12/2026.** Πρόκειται για την πρώτη πραγματική διαδρομή προς λειτουργικό demo. Δεν αλλάζει ο κατάλογος 72 κριτηρίων αποδοχής. Η καταχώριση πραγματικών ασθενών στο τρέχον ιδιωτικό V5 και οποιαδήποτε ενέργεια διαγραφής/αποχώρησης θεραπευτή **ΔΕΝ εγκρίνεται ακόμη**.

## Ρητή σειρά, χωρίς αυθαίρετες προσθήκες

| Βήμα | Πραγματική λειτουργία χειριστή | Σχετικά D IDs | Τρέχουσα τεκμηρίωση / κενό |
|---|---|---|---|
| 1 | Καταχώριση ασθενών και τοποθέτηση σε πρόγραμμα | D13.1, D06.1–D06.4, D05.1 | Το υφιστάμενο `patient_registration_form_vba.py::cmdSave_Click` κάνει validation και `MsgBox` μόνο. **Δεν κάνει write/commit**. Υπάρχει διακριτό `patient_registration_bridge_vba.py` με workbook write, αλλά δεν αποδεικνύεται ότι η φόρμα καλεί ασφαλώς το bridge στο ιδιωτικό V5. `frmPatientScheduling::cmdSaveProgram_Click` καλεί `SavePatientProgramAtomic`, όμως η πλήρης native click→disk ροή παραμένει μη αποδεκτή. |
| 2 | Καταχώριση φοιτητών | D13.3–D13.4 | `student_registration_form_vba.py::cmdSave_Click` καλεί εξωτερικό registration backend, κάνει authoritative commit flow και `ThisWorkbook.Close SaveChanges:=True`. Αυτό είναι **effectful**, όχι δοκιμή σε read-only walkthrough. Δεν έχει επιβεβαιωθεί V5-native συνδεδεμένη φόρμα/οριστική εγγραφή/επανέναρξη. |
| 3 | Αποχώρηση συνταξιοδοτημένου θεραπευτή | D13.3–D13.4, D11 | Η παρούσα ροή `therapist_registration.py` είναι append/new-therapist και όχι καταγεγραμμένη ασφαλής retirement operation. **Δεν διαγράφεται η εγγραφή από SETTINGS** προτού αποδειχθεί αποχώρηση με effective date, διατήρηση ιστορικού και χειρισμό ασθενών/εκκρεμών συνεδριών. |
| 4 | Παραγωγή ημερήσιου προγράμματος θεραπευτών | D18.1, D10.3, D11.1 | Υπάρχουν `THERAPIST_DAILY` projection/adapters και scoped readback GREEN, όχι αποδοχή ολόκληρης γραμμής εισαγωγής ασθενών→πρόγραμμα. |
| 5 | Αλλαγή ημερών/ωρών/θεραπευτών ανά ασθενή | D03.1–D03.4, D05–D06 | Υπάρχουν weekly slots, conflict gates και Patient Program atomic transaction, αλλά όχι αποδεδειγμένη επί του V5 πλήρης UI/commit ροή. |
| 6 | Απουσίες θεραπευτών, με τις ιστορικά εγκεκριμένες οδηγίες | D10.2, D11.1–D11.4 | Υπάρχουν daily input/replacement engines. Κανένα πραγματικό Apply/Restore/Journal write δεν είναι εγκεκριμένο. Απαιτείται cross-check με τις ήδη γραπτές οδηγίες χειριστή, όχι επινόηση νέων κανόνων. |
| 7 | Επιστροφή θεραπευτή μετά από απουσία | D11.3–D11.4, D12 | Ελεγχόμενη παύση/λήξη αναπληρώσεων και επαναφορά κανονικών αναθέσεων. Πρέπει να αποδειχθεί χωρίς orphan facts και χωρίς απώλεια ιστορικού. |
| 8 | Απουσίες ασθενών με λόγο και ολική/μερική ημερήσια αφαίρεση | D10.1–D10.4 | Η διάκριση λόγων και η επίδρασή τους στο πρόγραμμα πρέπει να εφαρμοσθούν όπως έχουν οριστεί. Καμία ολική διαγραφή θεραπείας/ατόμου επειδή λείπει για μία ημέρα. Το Journal παραμένει blocked στο native V5. |
| 9 | Εξιτήριο ασθενούς | D13.2, D18.2 | Υπάρχει `patient_exit_source.py` με ημερομηνία τελευταίας ενεργής ημέρας, διατήρηση ιστορικού και μελλοντική εξαίρεση από πρόγραμμα. `trial_demo_patient_exit_vba.py` είναι demo-only και απαιτεί ειδικό όνομα `_DEMO_`; δεν έχει αποδειχθεί εγκατάσταση και V5 click→disk. |

## Κρίσιμα τεκμηριωμένα ευρήματα κώδικα

- `Python/rehab_excel/registration_menu_vba.py`: τα κουμπιά `cmdPatient`, `cmdTherapist`, `cmdStudent` ανοίγουν αντίστοιχες φόρμες. Το ότι υπάρχει φόρμα **δεν αποδεικνύει write** ή εγκατάσταση στο συγκεκριμένο V5.
- `Python/rehab_excel/patient_registration_form_vba.py`:
  `cmdSave_Click` καλεί `ValidateForm`, συναρμολογεί ενημερωτικό μήνυμα και `MsgBox` «έτοιμα για αποστολή στο ασφαλές registration backend». **Δεν καλεί backend, bridge, αρχείο ή `RegisterPatientInWorkbook`**. Αυτό είναι το πρώτο ορατό gap του πρώτου βήματος.
- `Python/rehab_excel/patient_registration_bridge_vba.py` περιέχει `RegisterPatientInWorkbook`, που επεμβαίνει σε `PATIENTS`/`PATIENT_PLANNER`, αλλά δεν επιτρέπεται η ανεξέλεγκτη απευθείας σύνδεσή του με κλινικό Excel χωρίς τα απαιτούμενα readback/rollback/auth gates.
- `Python/rehab_excel/student_registration_form_vba.py` και `therapist_registration_form_vba.py` έχουν εσωτερικές commit/close/reopen διαδρομές. Δεν αποτελούν read-only/αβλαβές UI. Χρειάζεται evidence για το συγκεκριμένο candidate πριν από χρήση με πραγματικά στοιχεία.
- Ο τρέχων ιδιωτικός Ledger-only V5 candidate παραμένει SHA256 `AF92DDD0AC10118385C48E8AB40D9241C3A664F35D269040B10C7EDC17B04B44`. Η περιήγηση των τριών οθονών εκτελέστηκε με απενεργοποιημένα macros και χωρίς αποθήκευση, άρα **δεν** αποδεικνύει καμία από τις εννέα εγγραφές/ενέργειες.
- Full application contract still blocked on missing Journal module and UserForm/OLE resource preservation. Service identity/permissions also remain prototype-only; never declare ready for clinical operational use.

## Αμέσως επόμενο τεχνικό έργο

**Όχι νέο PIN prototype, όχι άλλο visual walkthrough, όχι εγγραφή πραγματικών ασθενών.**

1. Εντοπισμός της **ακριβούς εγκατεστημένης** διαδρομής `frmNewPatient` → `patient_registration_bridge` → `PATIENTS/PATIENT_PLANNER` → `frmPatientScheduling` → `THERAPIST_DAILY` στον κώδικα και στο ασφαλές δοκιμαστικό workbook. Χρησιμοποίηση της υφιστάμενης registration/transaction υποδομής, όχι δεύτερη παράλληλη.
2. Μόνο σε ολοκαίνουργιο fictional disposable workbook, ολοκληρωμένη δοκιμή **μία εγγραφή ασθενούς, δύο θεραπευτικές εβδομαδιαίες ομάδες, commit, save/reopen, Master και therapist daily readback**. Πριν από true VBA integration απαιτείται ασφαλής UserForm preservation strategy και ολοκλήρωση της αντίστοιχης άδειας write.
3. Παράλληλη στοχευμένη χαρτογράφηση student registration και retired-therapist effective-status ώστε ιστορικό και αναθέσεις να διατηρούνται. Αποφυγή φυσικής διαγραφής θεραπευτή.
4. Έπειτα διαδοχικά βήματα 4–9 ακριβώς με την παραπάνω σειρά. Για κάθε ένα PASS απαιτείται native operator evidence, όχι συνθετικό pytest.
5. Απαγορεύεται χρήση κλινικών ονομάτων, πραγματικών PIN, φωτογραφιών ή workbook στο δημόσιο GitHub. Κανένα μη εγκεκριμένο macro, save, apply, restore, grouped save σε ιδιωτικό source.

**Status:** FIRST_REAL_PATIENT_ENTRY=NOT_READY. FIRST_FULL_DAILY_WORKFLOW=NOT_ACCEPTED. Count 8/72 unchanged, privacy NO, operational acceptance NO. Documented defects are not proof that all underlying mechanisms are missing, only that end-to-end usable integration is not evidenced.


## ΣΗΜΑΝΤΙΚΗ ΔΙΟΡΘΩΣΗ SOURCE PROVENANCE — 15/12, μετά την αρχική απογραφή

Η πρώτη απογραφή εντόπισε σωστά ότι το **βασικό**
`patient_registration_form_vba.PATIENT_FORM_CODE` είναι μόνο
MsgBox/preview, αλλά θα ήταν **λανθασμένο** να συμπεράνουμε ότι
*όλες* οι διαθέσιμες φόρμες ασθενούς είναι preview-only.

Επαληθεύτηκε στον ίδιο κλάδο η ήδη υλοποιημένη αλυσίδα:
`patient_registration_bridge_diagnostics._patched_form_code`
→ `patient_registration_vertical_slice._vertical_form_code`
→ `patient_registration_scheduling_slice._scheduling_form_code`.
Η δεύτερη έκδοση καλεί το πραγματικό
`RegisterPatientInWorkbook` μέσω ενσωματωμένου VBA bridge,
περνά τον υποχρεωτικό υπεύθυνο γιατρό και προσθέτει
`OpenPatientScheduling patientId` μετά την επιτυχή εγγραφή.
Το `patient_registration_scheduling_slice` εγκαθιστά επίσης
`frmPatientScheduling`, `PatientProgramRuntime`,
`PatientProgramMasterRender` και σχετικά UI modules.
Υπάρχουν ήδη regression tests
`Tests/test_patient_registration_vertical_slice.py` και
`Tests/test_patient_registration_scheduling_slice.py`.

**Άρα το πραγματικό πρώτο blocker είναι η ταυτότητα της
εγκατεστημένης έκδοσης στο συγκεκριμένο V5**, όχι απόδειξη
ότι λείπει όλος ο πραγματικός κώδικας εγγραφής.
Δεν έχει γίνει ακόμη καμία έγκυρη native σύγκριση του
`frmNewPatient`, bridge και scheduling modules στον
hash-pinned Ledger-only candidate με τα source-approved
variant contracts. Επιπλέον, ο παλαιότερος in-session VBA
bridge κάνει `ThisWorkbook.Save` και δεν δικαιούται αυτόματη
έγκριση με πραγματικά κλινικά στοιχεία. Η αποδοχή D13/D06
παραμένει ανοικτή.

**Επόμενο διακριτό βήμα:** μικρή *read-only / macro-disabled*
native component-identity διερεύνηση στο ήδη γνωστό V5,
με επιστροφή μόνο σταθερών status ανά variant και χωρίς
εκτύπωση VBA/data. Αν αποδειχθεί παλιά preview-only φόρμα,
αξιοποιούμε τον υπάρχοντα integrated scheduling installer
σε νέο *fictional disposable* workbook αντί να γράψουμε
από την αρχή φόρμα. Αν η νεότερη έκδοση ήδη υπάρχει,
μετακινούμαστε κατευθείαν στο συγκεκριμένο κενό
ασφάλειας/αποθήκευσης. Δεν εγκαθιστούμε UserForms
στο ιδιωτικό V5 ούτε παρακάμπτουμε OLE/resource gate.

Το «FIRST_REAL_PATIENT_ENTRY=NOT_READY» παραμένει σωστό
ως **κατάσταση αποδοχής** και όχι ως δήλωση ανυπαρξίας
backend. Καμία αλλαγή 8/72.


## 15/12 — Operator's first actual V5 candidate patient-entry native result

Operator synchronized exact HEAD `47b67ac2f8d1705af4ae5dd1bb05a7f530f506f1`, ran the macro-disabled, ReadOnly source-identity inspector against the pinned private Ledger-only V5 and reported:
```
DIOMIL_GIT_SYNC=GREEN
V5_PATIENT_ENTRY_SOURCE_INSPECTION=COMPLETE
PATIENT_FORM=PRESENT
PATIENT_REGISTRATION=WIRED_SOURCE_ONLY
PATIENT_SCHEDULING=NOT_WIRED
REGISTRATION_BRIDGE=PRESENT_EFFECTFUL
INTEGRATED_SOURCE_MARKERS=INCOMPLETE
SOURCE_HASH_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PATIENTS_REGISTERED=NO
OPERATIONAL_ACCEPTANCE=NO
PRIVACY_ACCEPTANCE=NO
PATIENT_ENTRY_INSPECTION_EXIT_CODE=3
```
**Interpretation:** Actual V5 already has a UserForm with a VBA call to `RegisterPatientInWorkbook` and an effectful bridge; it **does not satisfy the full scheduling continuation predicate**. Exit 3 is the intentional incomplete-state classification, NOT a failed patient write. This scope should not be re-audited with the same coarse output. **Do not use the installed registration form with real patients**, because the existing backend may Save yet the subsequent program may not open or complete. No workbook was changed.

The first version of the inspector collapsed four possible causes into one `NOT_WIRED`: missing registration→scheduling call, missing `frmPatientScheduling`/save handler, missing `PatientProgramRuntime` entrypoint or missing `PatientProgramMasterRender`. Source change `019facc1` extends the **same diagnostic** to emit fixed classifications for each individual link, tests `c94e8ff7`. This is a one-time **new-information** triage of the failed predicate, not a repeat of GREEN tests. Only after exact-head CI GREEN consider this upgraded ReadOnly PC inspection. Then repair precisely the missing component(s) via the already implemented scheduling composition on an independently verified fictional disposable workbook. Do not copy/replace UserForms in the private candidate, bypass OLE checks or perform a clinical registration without safety/rollback/identity acceptance.

Accepted count remains 8/72, privacy and operational NO.


## 15/12 — Operator's precise native finding: 4 missing scheduling links

Operator ran upgraded read-only source inspection on exact
`HEAD=6868cecbd069bb609bcab8b6db4947a18b08abe1`:
```
DIOMIL_GIT_SYNC=GREEN
PATIENT_FORM=PRESENT
PATIENT_REGISTRATION=WIRED_SOURCE_ONLY
REGISTRATION_BRIDGE=PRESENT_EFFECTFUL
REGISTRATION_TO_SCHEDULING=MISSING
SCHEDULING_FORM_COMPONENT=MISSING
SCHEDULING_RUNTIME_COMPONENT=MISSING
MASTER_RENDER_COMPONENT=MISSING
PATIENT_SCHEDULING=NOT_WIRED
INTEGRATED_SOURCE_MARKERS=INCOMPLETE
SOURCE_HASH_UNCHANGED=YES
WORKBOOK_SAVED=NO
MACROS_EXECUTED=NO
PATIENTS_REGISTERED=NO
PATIENT_ENTRY_COMPONENT_EXIT_CODE=3
```
The bridge and existing patient form are **already present**, but
the post-registration scheduling call and all three scheduling
components are absent. These are four confirmed source-level gaps
on the private Ledger-only V5. No further read-only inventory of
these same four identities is needed.

**Concrete implementation following result:** Created
`Python/tools/build_synthetic_patient_entry_scheduling_native.py`
(commit `22cf19de`) to assemble the **existing approved source**
`_scheduling_form_code`, `_vertical_module_code`,
`install_patient_program_ui` and
`install_patient_program_master_render_module` into a
**newly created fictional workbook** (no --source argument).
It saves an XLSM once, closes/reopens read-only and validates
the existing component-classification predicate and key
form controls. It enforces an absent, prefixed output within
`Excel/previews`, does not read or open ANY private XLSM,
uses macros-disabled Excel with no VBA execution, and prints
only fixed outcomes. Synthetic tests in
`Tests/test_build_synthetic_patient_entry_scheduling_native.py`
(commit `03857bea`) verify source composition, fresh fictional
patient-free fixture, pathname and collision protection.
**Native execution and operator acceptance are pending**, and
this artifact is an installation/source assembly test, **NOT**
a patient-registration execution, rollback, access authorization
or Grouped Save proof. Do not copy its VBA components into the
operator's private V5 on a shortcut: UserForm/OLE resources
remain blocked there.

Next: first get exact-head CI 4/4 GREEN, then one
**new** synthetic native Windows assembly attempt (not a
repeat read-only inspection) in repo previews. Inspect the
result, fix synthetic installer defects as needed, and build
a separate fully end-to-end patient registration→weekly
program→daily therapist readback fixture before considering
real-data gating. Accepted count 8/72 unchanged.


## 15/12 — Operator GREEN synthetic component assembly; next fictional registration transaction

Operator synchronized exact HEAD `c58c9a0ab6528cbff8304a8548a0d94a054d26a9` and ran the from-scratch fictional native installer:
```
DIOMIL_GIT_SYNC=GREEN
SYNTHETIC_PATIENT_ENTRY_SCHEDULING_ASSEMBLY=GREEN
FRESH_FICTIONAL_WORKBOOK=YES
COMPONENT_SOURCE_AND_DESIGNER_READBACK=GREEN
NATIVE_SAVE_CLOSE_REOPEN=GREEN
EXISTING_PRIVATE_WORKBOOKS_OPENED=NO
CLINICAL_PATIENTS_REGISTERED=NO
MACROS_EXECUTED=NO
OPERATIONAL_ACCEPTANCE=NO
SYNTHETIC_PATIENT_ENTRY_EXIT_CODE=0
SYNTHETIC_PATIENT_ENTRY_BUILD=GREEN
```
**Closed for this synthetic scope:** all five existing code/designer components assemble, save and independently reopen in a newly created fictional workbook. **Do not rerun this assembly in isolation.** It does not imply a patient was written.

After this GREEN, prepared next **new** vertical test:
`Python/tools/diagnose_synthetic_patient_registration_native.py`
(one auto-generated fictional inpatient, exact fixed fake MRN/doctor),
with test suite `Tests/test_diagnose_synthetic_patient_registration_native.py`.
It accepts **only a fresh output path under repo `Excel/previews`**
and creates its own completely fictional XLSX/XLSM from scratch using
the already passed assembler (NO private source argument).
A hidden in-workbook fictional-provenance marker, empty patient
registry and native Excel preflight are enforced before invoking
`RegisterPatientInWorkbook` **only on that fictional file**.
The real existing VBA worker may Save the fictional workbook;
the runner then closes it and performs independent disk readback of
the new PATIENTS row, PATIENT_PLANNER formula links and MASTER
patient/doctor display. Native registration execution is **NOT
YET OPERATOR GREEN**; no form-click, weekly schedule save,
THERAPIST_DAILY write or clinical release has been proved.
Fixture now retains the existing A:E planner identity and
13-column Master schema rather than the earlier abbreviated
synthetic placeholders.

No clinical workbook is accepted or opened. No genuine patient
entry is allowed. Existing private UserForms are still untouched;
V5 Journal/OLE and trusted authorization remain blocked.
Count 8/72 unchanged, privacy/operational NO.


## 15/12 — Operator GREEN: first real VBA fictional patient registration; next weekly-therapy persistence

Operator reported the **first actual VBA execution** only on a newly
created fictional workbook, following previous assembly GREEN:
```
DIOMIL_GIT_SYNC=GREEN
SYNTHETIC_PATIENT_ENTRY_SCHEDULING_ASSEMBLY=GREEN
NATIVE_SAVE_CLOSE_REOPEN=GREEN
SYNTHETIC_PATIENT_REGISTRATION_NATIVE=GREEN
FICTIONAL_PATIENT_REGISTERED=YES
FICTIONAL_REGISTRY_PLANNER_MASTER_DISK_READBACK=GREEN
PRIVATE_WORKBOOKS_OPENED=NO
REAL_PATIENTS_REGISTERED=NO
OPERATIONAL_ACCEPTANCE=NO
SYNTHETIC_REGISTRATION_EXIT_CODE=0
SYNTHETIC_REGISTRATION=GREEN
```
Two nonfatal Python 3.14 `ZipFile.__del__` finalizer warnings
(`ValueError: I/O operation on closed file`) occurred, **without
reversing the verified VBA Save/readback or changing exit 0**.
Do not declare the ZipFile warning globally harmless without separate
reproduction; preserve full log if it develops into correctness
or cleanup failures. **Do not rerun this passed registration test**.

The next vertical continuation is the distinct
`Python/tools/diagnose_synthetic_patient_registration_program_native.py`
(commit `940b03b7`) and focused tests
`Tests/test_diagnose_synthetic_patient_registration_program_native.py`
(commit `8ec1a793`). It creates a new, empty fictional workbook
through the already GREEN assembler; performs the same one-patient
registration and disk readback; then installs and executes the
**existing** `PatientProgramTransaction.PersistGroupedPatientProgram`
on this specific workbook, saving two ΦΘ sessions (ΔΕ and ΤΕ at
09:00 for `Fictional Therapist`, source `F2`). After reopen it
checks the precise PROGRAM_WEEKLY_SLOTS rows, PATIENT_PLANNER
time/days/provider and MASTER_SCHEDULE display **from disk**.
All identifiers are predefined fictional literals, no source-workbook
argument is accepted, and existing/private XLSM files are blocked by
output-path preflight. It does NOT click the UserForm Save button
and does NOT update/accept THERAPIST_DAILY. Requires operator
native Excel evidence; cloud CI source tests do not count as that
proof.

**Next** after that succeeds: finish the same fictional
patient→daily therapist projection/readback (do not claim a
therapist daily schedule from weekly slots alone); then address
actual form click and final private VBA/JOURNAL/OLE/security gates
before any clinical operation. Official 8/72 unchanged.
