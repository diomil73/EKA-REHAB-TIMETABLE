# DIOMIL — Εξελισσόμενο λειτουργικό pilot

> **23/12/2026 · R03 αποδεκτή στο Excel · R04 έτοιμη για τη δοκιμή στα Windows** Νέα βάση `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Ο χειριστής ολοκλήρωσε τέσσερις ενέργειες σε μία συνεδρία. Επιβεβαιώθηκαν η προσθήκη ΦΘ και φοιτητή, η λήξη πρακτικής και η αποχώρηση ΦΘ. Διατηρήθηκαν μητρώο ασθενών, πρόγραμμα, κωδικοί, MASTER και το αρχείο R02 (`R03_SAVED_STEPS=4`, `R03_EXERCISE_ACCEPTED=YES`, `ACCEPTED_R02_UNCHANGED=YES`). Δεν επαναλαμβάνουμε τις R01–R03. Η R04 συνδέει τους υπάρχοντες μηχανισμούς με το THERAPIST_DAILY. Από MASTER επιλέγουμε Ημερήσιο πρόγραμμα → Αύριο → Ανανέωση → Τετάρτη → Σήμερα → MASTER → Save & Exit. Αναμενόμενα σύνολα 4, 4, 4, 0, 4 και ένα Enter μετά το κλείσιμο. Ακολουθούμε την εντολή `start_fictional_day_pilot.py --confirm-fictional-only --from-r03 DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm` του οδηγού `DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md`. Κώδικας `85bbec6e29adbfe78064bdb186218b2b49f2ccaa`. Πέρασαν 64 τοπικές δοκιμές και οι πέντε έλεγχοι GitHub Actions `51285158900`. Η R04 αναμένει `R04_EXERCISE_ACCEPTED=YES` και `ACCEPTED_R03_UNCHANGED=YES` στο Excel του χειριστή. Η επιλογή ημέρας δεν καταχωρίζει απουσίες ή αναπληρώσεις και δεν κλείνει την τρέχουσα ημέρα. Μόνο εικονικά δεδομένα, χωρίς παραγωγικό Apply.

## R04 · Ημερήσιο πρόγραμμα θεραπευτών σε μία συνεδρία

Η R03 ολοκληρώθηκε με ένα άνοιγμα για τέσσερις ενέργειες. Κρατάμε αυτόν τον τρόπο εργασίας. Συνδέουμε υπάρχοντες μηχανισμούς με κοινές πηγές δεδομένων στην ίδια έκδοση και ελέγχουμε τις ενδιάμεσες καταστάσεις αυτόματα. Νέο χειροκίνητο άνοιγμα χρειάζεται όταν το επόμενο βήμα εξαρτάται από το τι αποθηκεύτηκε σε πραγματικό Excel.

### Εκτέλεση

Με κλειστό το δοκιμαστικό Excel, από PowerShell στη ρίζα του έργου, στον κλάδο `work/afternoon-medical-scope-20261115`, εκτελούμε

```powershell
git status --short --branch
if ($LASTEXITCODE -eq 0 -and (git branch --show-current) -eq 'work/afternoon-medical-scope-20261115') {
    git pull --ff-only
    if ($LASTEXITCODE -eq 0) {
        python Python/tools/start_fictional_day_pilot.py --confirm-fictional-only --from-r03 DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm
    }
}
```

Ο εγκαταστάτης επαληθεύει τα αποθηκευμένα στοιχεία αποδοχής και τη σύνδεση με τις προηγούμενες εκδόσεις. Η αναβάθμιση γίνεται σε ένα νέο αντίγραφο της αποδεκτής R03 με τις υπάρχουσες εγγραφές και λειτουργίες. Δεν επαναλαμβάνουμε τις καταχωρίσεις R01–R03. Περιμένουμε την ένδειξη `R04_INSTALL_AND_REOPEN=GREEN` και χρησιμοποιούμε μόνο το δοκιμαστικό αρχείο που ανοίγει η εντολή. Επιτρέπουμε τις μακροεντολές μόνο για αυτό το συγκεκριμένο βιβλίο σύμφωνα με τις συνήθεις ρυθμίσεις του Excel.

Το «Σήμερα» του σεναρίου είναι η **Δευτέρα 23/11/2026**. Το «Αύριο» είναι η **Τρίτη 24/11/2026**. Κάθε κουμπί ημέρας αναφέρει και το πλήθος των συνεδριών της. Συνεχίζουμε χωρίς να κλείσουμε το βιβλίο ανάμεσα στις επιλογές.

| Επιλογή | Τι ελέγχουμε |
| --- | --- |
| MASTER → Ημερήσιο πρόγραμμα | Δευτέρα, δύο ΦΘ και δύο Εργοθεραπείες. Για τον αρχικό ασθενή 08:30 ΦΘ και 09:15 Εργο. Για τον DEMO PILOT 01 UPDATED 10:00 Εργο και 10:45 ΦΘ. |
| Αύριο | Τρίτη, οι ίδιες τέσσερις συνεδρίες λόγω του μοτίβου Δε-Τρ. Δεν κλείνει η Δευτέρα. |
| Ανανέωση | Η ημερομηνία μένει 24/11. Γίνεται νέα ανάγνωση του προγράμματος και των δύο ειδικοτήτων. |
| Τετάρτη | 25/11, μηδέν συνεδρίες. Τα ονόματα της Τρίτης έχουν φύγει και από τα δύο τμήματα του πίνακα. |
| Σήμερα | Επιστρέφουν η Δευτέρα και οι τέσσερις αρχικές συνεδρίες. |

Επιστρέφουμε με το **MASTER**, επιλέγουμε **Save & Exit** και πατάμε **Enter** στο PowerShell μία φορά μετά το κλείσιμο. Στη συγκεκριμένη δοκιμή αφήνουμε τις εγγραφές μητρώου και τα ωράρια της R03 ως έχουν. Κριτήρια αποδοχής είναι τα `R04_EXERCISE_ACCEPTED=YES`, `ACCEPTED_R03_UNCHANGED=YES` και το όνομα που δίνει το `KEEP_R04_PILOT`. Ως τότε η επαληθευμένη βάση παραμένει η R03.

### Τι συνδέθηκε και τι απομένει

- Το MASTER διασταυρώνεται με το μητρώο και το PATIENT_PLANNER σε κάθε επιλογή ημέρας. Χρησιμοποιούνται οι σταθεροί κωδικοί από το RECURRING_ASSIGNMENT_IDS. Για το πενθήμερο η ακολουθία είναι `read_recurring_change_events` → `recurring_entries_on_date` → `validate_effective_weekly_patient_slots` → `materialize_sessions_for_date`. Οι ατομικές θέσεις ΦΘ και Εργο ελέγχονται για ταυτόχρονη χρήση του ίδιου θεραπευτή. Άγνωστη ειδικότητα, ομαδική ώρα ή ενεργό ημερήσιο ιστορικό εκτός του σεναρίου σταματούν την προβολή.
- Η επιλεγμένη ημέρα χρησιμοποιεί τα `build_daily_session_states` και `build_therapist_daily_expected_grid` με τις αναθέσεις της συγκεκριμένης ημέρας. Κενή ημέρα προκύπτει μόνο μετά από έλεγχο της πηγής. Τα κουμπιά αλλάζουν την προβολή του THERAPIST_DAILY. Δεν αλλάζουν την ενεργή ημερομηνία του DAILY_INPUT, δεν κλείνουν ημέρα και δεν γράφουν ημερήσιες εξαιρέσεις.
- Το Excel δημιουργεί τοπικά αντίγραφα πριν και μετά από κάθε επιλογή με SaveCopyAs. Το κρυφό PILOT_DAY_VIEWS κρατά την ημερομηνία, την ενέργεια, τον φάκελο και το σύνολο. Μετά το κλείσιμο ελέγχονται και τα 126 κελιά κάθε ενδιάμεσου αποτελέσματος στα αποθηκευμένα αντίγραφα. Το τελικό αρχείο περνά επιπλέον ανεξάρτητη ανάγνωση σε Excel με ανενεργές μακροεντολές. Ελέγχονται ξανά προσωπικό, ιστορικό, μητρώο, αναθέσεις, MASTER και μενού.
- Σε διακοπή διατηρούμε XLSM, JSON και φακέλους `R04_*`. Μετά από μερική αποθήκευση η ίδια εντολή αναγνωρίζει το μοναδικό εγκατεστημένο αντίγραφο. Ακολουθούμε τα βήματα που εμφανίζει. Αν υπάρχουν πολλά αντίγραφα, δίνουμε `--resume` με το ακριβές όνομα του αντίστοιχου R04. Σε μήνυμα αποτυχίας κρατάμε και το `failure.log` εφόσον υπάρχει.
- Σειρά ενσωμάτωσης μετά την επιβεβαίωση του πίνακα στο Excel είναι η χρονολογημένη καταχώριση, οι απουσίες και ακυρώσεις, η επιστροφή και η επανεξέταση αναπληρώσεων. Προετοιμασία αύριο με τη σημερινή ημέρα ανοιχτή, αλλαγή το επόμενο πρωί και ενδοημερήσια διόρθωση χρειάζονται εκ νέου έλεγχο με ενημερωμένο MASTER όλων των ειδικοτήτων. Η R04 διαβάζει τις χρονολογημένες μεταβολές του μηχανισμού σε συνθετικές δοκιμές. Η καταχώρισή τους στο pilot και η παραγωγική εφαρμογή παραμένουν εκτός αυτής της έκδοσης.


## R03 · Ιστορικό ολοκληρωμένης δοκιμής μητρώου προσωπικού

Η ημερομηνία του εικονικού προγράμματος είναι η Δευτέρα 23/11/2026. Η εγκατάσταση ελέγχει τις αποδείξεις των R01 και R02 και το SHA-256 του αρχείου R02. Δημιουργεί μία αναβαθμισμένη κόπια με νέο όνομα στο `Excel/previews`. Διατηρεί τις εγγραφές ασθενών, τη φόρμα προγράμματος, τα ωράρια, τους κωδικούς των αναθέσεων και το MASTER. Το αρχείο R02 παραμένει ανέπαφο.

Με κλειστό Excel, από PowerShell στον κύριο φάκελο του έργου και στον κλάδο `work/afternoon-medical-scope-20261115` εκτελούμε

```powershell
git pull --ff-only
if ($LASTEXITCODE -eq 0) {
    python Python/tools/start_fictional_staff_pilot.py --confirm-fictional-only --from-r02 DIOMIL_FUNCTIONAL_PILOT_4b1fbeb33bc7.xlsm
}
```

Η εγκατάσταση και οι αυτοματοποιημένες αναγνώσεις γίνονται με απενεργοποιημένες μακροεντολές. Χρησιμοποιούμε μόνο το δοκιμαστικό αρχείο που ανοίγει η εντολή και τις συνήθεις άδειες μακροεντολών του συγκεκριμένου αρχείου. Καμία αλλαγή στις γενικές ρυθμίσεις ασφαλείας. Στο μενού μητρώου εκτελούμε κατά σειρά όσα βήματα απομένουν.

1. **Φυσικοθεραπευτές** → **Στοιχεία δοκιμής** → **Αποθήκευση**. Προστίθεται ο `DEMO PT 02` στον ενεργό κατάλογο ΦΘ που χρησιμοποιούν το εβδομαδιαίο πρόγραμμα και η λίστα εποπτών.
2. **Φοιτητές** → **Στοιχεία δοκιμής** → **Αποθήκευση**. Καταχωρίζεται ο `DEMO STUDENT 01` με αυτόματο κωδικό 1, πρακτική από 02/11/2026 έως 29/01/2027 και επόπτη τον `DEMO PT 02`. Επιτρέπονται αναπληρώσεις και η Ρομποτική παραμένει απενεργοποιημένη. Οι επιλογές αυτές καταγράφονται στο μητρώο. Δεν εκτελείται αναπλήρωση.
3. Ανοίγουμε ξανά **Φοιτητές**. Στην κάτω λίστα επιλέγουμε `DEMO STUDENT 01 [1]` → **Λήξη πρακτικής** → **Ναι**. Η 22/11/2026 είναι η τελευταία ενεργή ημέρα. Ο κωδικός, το όνομα, η εποπτεία και οι δυνατότητες παραμένουν στο STUDENTS. Το ιστορικό κρατά και την αρχική λήξη.
4. Ανοίγουμε ξανά **Φυσικοθεραπευτές**. Στην κάτω λίστα επιλέγουμε μόνο `DEMO PT 02` → **Αποχώρηση ΦΘ** → **Ναι**. Ο αρχικός `FICTIONAL PT` εξακολουθεί να έχει το πρόγραμμα των ασθενών και παραμένει ενεργός.

Μετά από κάθε επιτυχή ενέργεια κλείνει η αντίστοιχη φόρμα. Τέλος κλείνουμε το μενού, ελέγχουμε στο MASTER τις δύο θεραπείες της R02, πατάμε **Save & Exit** και επιστρέφουμε στο PowerShell για ένα **Enter**. Η δοκιμή ολοκληρώνεται όταν εμφανιστούν `R03_EXERCISE_ACCEPTED=YES` και `ACCEPTED_R02_UNCHANGED=YES`. Κρατάμε το αρχείο που υποδεικνύει το `KEEP_R03_PILOT`.

### Συνέχεια μετά τη διακοπή στο μενού R02

Η προηγούμενη εγκατάσταση έψαχνε τέσσερις συγκεκριμένες γραμμές απενεργοποίησης και απόκρυψης παλιών κουμπιών. Η έξοδος του Excel δεν προσδιορίζει ποια γραμμή διέφερε. Ο νέος εγκαταστάτης επιβεβαιώνει το μενού της R02 και προσθέτει τις δικές του εντολές στο αντίγραφο. Τα κουμπιά `cmdPilotStaffPT` και `cmdPilotStaffStudent` ανοίγουν απευθείας τις αντίστοιχες φόρμες. Οι παλιές εντολές δεν μετονομάζονται ούτε ενεργοποιούνται.

Η ένδειξη `STAGE=R03_EXTEND_ACCEPTED_MENU` σημαίνει ότι διαβάστηκε το αρχικό μενού. Η `STAGE=R03_ADD_DEDICATED_MENU_BUTTONS` εμφανίζεται κατά την εγκατάσταση στη νέα κόπια. Περιμένουμε την ένδειξη `R03_INSTALL_AND_REOPEN=GREEN` πριν χρησιμοποιήσουμε τις φόρμες. Η πρώτη διακοπή συνέβη πριν από το `R03_PILOT_FILE`, οπότε δεν χρειάζεται όνομα αρχείου `--resume` ή επανάληψη του σεναρίου R02.

### Έλεγχοι και διακοπή

- Η αποχώρηση ΦΘ απορρίπτεται αν εκκρεμεί ανάθεση στο πρόγραμμα ή ενεργή ή μελλοντική εποπτεία. Η λήξη πρακτικής δεν διαγράφει τον φοιτητή ούτε ανακυκλώνει τον κωδικό. Η R03 περιορίζεται στην ημερομηνία του εικονικού σεναρίου και στις μεμονωμένες εβδομαδιαίες ώρες της R02. Δεν παρέχει γενική μεταφορά συνεδριών, διαχείριση ομαδικών ωρών ή αλλαγές πολλών ημερομηνιών.
- Η Python ελέγχει πρώτα το `before.xlsm` και το αίτημα και κατόπιν το `staged.xlsm` που περιέχει τις αλλαγές πριν από την κανονική αποθήκευση. Η φόρμα αποθηκεύει το ενεργό βιβλίο μία φορά ανά επιτυχή πράξη. Η επανέναρξη ελέγχει το ιστορικό `PILOT_STAFF_LOG`. Η τελική επαλήθευση ξαναδιαβάζει την αποθηκευμένη κατάσταση και τα τέσσερα αντίγραφα πριν από τις πράξεις σε Excel, διασταυρώνει τα αιτήματα, τις απαντήσεις και τις ενδιάμεσες αλλαγές και ελέγχει την προηγούμενη λειτουργικότητα.
- Σε διακοπή διατηρούμε τα XLSM, JSON και τους φακέλους `R03_*`. Μετά από κανονική αποθήκευση μερικών μόνο βημάτων, η ίδια εντολή αναζητά το μοναδικό εγκατεστημένο R03 που συνδέεται με τη συγκεκριμένη R02. Το `COMPLETED_STEPS` δείχνει τι βρέθηκε. Αν ολοκληρώθηκαν και τα τέσσερα βήματα, παραλείπεται το άνοιγμα της φόρμας. Αν υπάρχουν πολλές κόπιες, απαιτείται `--resume` με το ακριβές όνομα του R03. Σε αβέβαιη αποθήκευση ή ασυμφωνία δεν επαναλαμβάνουμε τις εγγραφές. Κρατάμε ολόκληρη την έξοδο για διάγνωση.
- Η R04 αφορά την ημερήσια προβολή θεραπευτών και τις χρονολογημένες αλλαγές. Η προετοιμασία της επόμενης ημέρας παραμένει ανεξάρτητη από το κλείσιμο της τρέχουσας. Κάθε νέα αναπλήρωση χρειάζεται εκ νέου έλεγχο από ενημερωμένο MASTER όλων των ειδικοτήτων.

## Ιστορικό εκδόσεων

20/12/2026 — Ρητή αλλαγή προτεραιότητας χρήστη: **λειτουργικό, εξελισσόμενο pilot, όχι οπτικό preview.** Ο χρήστης θέλει ένα ενιαίο επεξεργάσιμο workbook, αρχικά μικρό σύνολο πραγματικά λειτουργικών ενεργειών, με κάθε επόμενη ολοκληρωμένη λειτουργία να προστίθεται στο ίδιο workbook και να διατηρεί τα δεδομένα/προηγούμενες λειτουργίες. Η εμφάνιση/διαμοιρασμός έπεται. Δεν εκτελείται η προαιρετική οπτική προεπισκόπηση ως επόμενο βήμα. Ο επίσημος κατάλογος τελικής κλινικής αποδοχής παραμένει χωριστός, δεν επαναλαμβάνεται ο αριθμός σε κάθε ενημέρωση. Δεν καταργούνται οι υφιστάμενες δικλείδες Apply, Grouped Save, Restore και ημερήσιου κλεισίματος.

## Release 01

Release 01 source `9a4f9bb7471e62ed3aa9f46e6817c211fa1a6dc0`: `Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --exercise` creates a persistent fresh XLSM directly under ignored Excel/previews from the fixed accepted canonical `DIOMIL_SYNTHETIC_OPEN_DAY_20261219_200206_032/fictional-application.xlsm` (before open-day/transaction fixture initialization, no unfinished journal). Validates synthetic provenance, complete canonical app, existing exact approved patient write code, empty journal and two original appointments. In new copy only, restricts normal landing/registry controls to patient create/edit, MASTER/therapist navigation, Save & Exit; unready buttons hidden, not authentication. Existing edit form's post-save scheduling launch deferred until that release; existing update worker unchanged. Existing weekly-aware MASTER renderer installed and called after the legacy rebuild, before existing owner Save, for every patient; no new scheduling algorithm, no added Save. Macro-disabled native install/reopen, then operator opens editable copy via Excel normal security and works on two actual patient forms consecutively (create, then edit same identity); macro permissions remain user-controlled. Independent saved registry, native planner/MASTER, original appointment source, PT/OT clock/provider and unchanged journal checked after each. Retain the same pilot and manifest/receipt, never recreate or replace it for a later feature. Pilot is fictional and single-operator only; no real records, no operational authorization, daily Apply/grouped/replacement/close remain locked. Four local pure groups GREEN, exact-source CI/native interactive checks pending. Two writes not declared functional until actual user roundtrip passes. If any stop, preserve and repair the same file or separately prepared version without discarding user edits. Full incremental release contract in DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md.

## Επόμενες λειτουργικές εκδόσεις (σειρά, όχι υπόσχεση αποδοχής)

- R02: native UI placement/change of treatment programme, using the existing canonical scheduling validation and verified save path. Do not enable the blocked grouped path until its prerequisites pass; preserve R01 registration/edit and original weekly programme.
- R03: therapist/student registration and retirement/withdrawal according to existing rules, after native form+worker persistence checks; no new priority algorithm.
- R04: real therapist daily grid and dated programme changes, today/tomorrow, patient absence/cancellation and therapist absence/return as dependent transactions become safe.
- R05: integrated replacement re-evaluation from freshly verified all-specialty MASTER, explicit decision path, discharge, then closing day/statistics. Preserve distinct drafts/applied states, no automatic finalization of today while planning tomorrow. Continue original user priorities thereafter.

Each next release must use a verified copy of the user's existing pilot as input, explicitly bind the current file hash, preserve original and current user records, verify old functionality and new feature in the same successor workbook, and only after acceptance adopt it as the new active pilot. Never rebuild from an old seed or overwrite/diverge the active file silently. Keep release history and backup; no cosmetic work before the practical flows. Separate clinical-use approval and existing safety gates remain in force.

## R01 exercise

Run from the repo root: `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --exercise`. Creates a new editable workbook only once, then guides the operator through create and edit in the same file. Operator should use only the named fictional data, save and close at each prompt. The command prints actual file path; after a stop preserve it, do not rerun creation by default. Local tests verify exact limited menu and edit continuation, no extra owner Save in renderer hook, and saved registry and projection negative criteria. Actual macro-enabled user action not yet observed.


**CI verification:** R01 code `9a4f9bb7471e62ed3aa9f46e6817c211fa1a6dc0` run 50609599222 SUCCESS, 5/5 jobs including Windows/Linux complete regression; local actual canonical VBA generator/patch contract also GREEN. Native editable pilot exercise ready. No UI write acceptance yet; the active workbook is created on the operator PC only.


## 20/12/2026 — R01 installation stop and exact approved new-patient form repair. Operator traceback stopped at native frmNewPatient cmdSave_Click source equivalence before install_pilot_surface mutated any component or saved the copied workbook; original business evidence preserved, no Apply/acceptance. Actual mismatching source not yet available; do not assume semantic or cosmetic difference. New R01 code `525ceb20ab7d533fa43ff16f31183f0e3b635d59` verifies unaffected exact patient bridge/edit and closed journal gate, requires the complete known form-control designer inventory, preserves old full form source and approved code/digests in exclusive local evidence JSON, intentionally reinstalls only the approved new-patient form code (canonical base + approved in-session Save handler), validates whole form readback with case/line-margin formatting tolerance only, and independently checks the fully installed pilot before/after Save. No unknown prior handler is executed or accepted. `--resume-uninstalled` selects only byte-identical uninstalled R01 copy with no manifest; if command was pasted twice chooses one exact copy and leaves all others intact, preserves an exact backup before modifying the selected same file. Refuses any changed/user-edited/accepted file. No rebuild or prior accepted stage repeat. Six local tests GREEN. Next native exercise: `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --resume-uninstalled --exercise`. Still no clinical use/production Apply and no functional acceptance until actual create/edit UI readback. Operator rejected empty visual preview; no more visual preview tasks; prioritize this editable pilot.


**R01 toolbar safety follow-up:** executable `ffe190d3d06960a21a7a08715e056fa6927f3646` explicitly qualifies every released MASTER/therapist button with the exact current fictional pilot workbook name and verifies the visible action inventory before and after the Save. Unreleased actions remain hidden. Prevents copied button bindings from targeting the immutable original or another open workbook. Seven local tests GREEN. No functional UI acceptance until PC exercise; same resumed file, no new seed.


**CI verification:** exact R01 repair executable `ffe190d3d06960a21a7a08715e056fa6927f3646` run 50679516821 SUCCESS, 5/5 jobs including full Windows/Linux regression. PC resume of untouched previous copy ready. No UI write acceptance or production Apply.


> 20/12/2026 — R01 installed pilot `DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`: user reported APPROVED_NEW_PATIENT_FORM_REINSTALLED=GREEN and FUNCTIONAL_PILOT_INSTALL_AND_NATIVE_REOPEN=GREEN; actual Excel form displayed and saved a second patient. Registry check reached field comparison, hence exactly two distinct identities and unchanged original registry record passed; new record's exact field mismatch remains UNKNOWN. User observed ΦΘ/ΕΘ programme; not yet independent projection acceptance. Synthetic SETTINGS seed contains one room A01 and one status παρών, explaining limited dropdown options; expand fixture in later incremental release without replacing this pilot. Do NOT repeat registration/installation, delete files, or waive mismatch. Code `54223812e0283d8e061b07a6c492e67cebd4333d`: resume on exact installed filename with `--confirm-fictional-only --resume-exercise DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`; prints exact REGISTRY_FIELD_MISMATCH with ASCII escapes, stops before native open/write on mismatch, otherwise independently verifies first save and preserves pre-edit bytes, then opens same pilot for edit. Eight local targeted tests passed; native continuation and full pilot acceptance pending. All production Apply, grouped programme save, replacement and close-day remain blocked. Preserve prior evidence and source. No change to operational acceptance.


> 20/12/2026 — R01, μεταγενέστερη συμπλήρωση ΑΜ. Ο χρήστης επιβεβαίωσε ότι άφησε τον προαιρετικό ΑΜ Νοσοκομείου κενό. Η Python διάβασε hospital_mrn=None και τα υπόλοιπα πεδία συμφώνησαν. Η διακοπή οφείλεται στην απαίτηση του αρχικού σεναρίου για ήδη συμπληρωμένο ΑΜ. Η εγκατάσταση και η καταχώριση δεν επαναλαμβάνονται. Συνέχεια με `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --resume-exercise DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm --mrn-on-edit`. Κώδικας `913864dbc36dd4555c78278be72af940e70fb788`. Ελέγχει μοναδική στήλη και κενό κελί ΑΜ στο Excel, ταυτότητα, εβδομαδιαίο πρόγραμμα και MASTER από την πραγματική επικεφαλίδα. Κρατά αντίγραφο πριν την επεξεργασία. Στη φόρμα επεξεργασίας του DEMO PILOT 01 συμπληρώνουμε ΑΜ DEMO-PILOT-01 και όνομα DEMO PILOT 01 UPDATED. Η τελική επαλήθευση απαιτεί ακριβή ΑΜ και αμετάβλητο Patient ID. Πέρασαν 11 τοπικές δοκιμές και 3 προσομοιώσεις συνέχισης. Αναμένεται το αποτέλεσμα του πραγματικού Excel για την επεξεργασία. Η δοκιμή αυτή δεν τεκμηριώνει εισαγωγή ΑΜ κατά την αρχική εγγραφή. Οι περιορισμοί παραγωγής παραμένουν σε ισχύ.


> R01 ολοκληρώθηκε στο Excel του χρήστη. Το `DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm` επέστρεψε `PATIENT_EDIT_NATIVE_READBACK=GREEN`, `DEFERRED_MRN_NATIVE_READBACK=GREEN`, `FUNCTIONAL_PILOT_FIRST_TWO_WRITES=GREEN` και `ORIGINAL_BUILD_UNCHANGED=YES`. Ο ΑΜ συμπληρώθηκε στην επεξεργασία. Διατηρούμε το R01 και το αποδεικτικό του. Επόμενο βήμα R02 με `python Python/tools/start_fictional_program_pilot.py --confirm-fictional-only --from-r01 DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`. Η αναβάθμιση συνεχίζει σε ένα επεξεργάσιμο αντίγραφο με τους ίδιους ασθενείς. Η δοκιμή καλύπτει τοποθέτηση ΦΘ, αλλαγή ώρας με διατήρηση του AssignmentID και προσθήκη Εργοθεραπείας. Αναμένεται έλεγχος του R02 σε Excel από τον χρήστη. Δεν επαναλαμβάνουμε την εγγραφή ή το στήσιμο R01. Παραμένουν κλειστά Grouped Save, ημερήσια εφαρμογή, αναπληρώσεις και κλείσιμο ημέρας. Μόνο εικονικά δεδομένα. Οδηγίες στο DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md. Κώδικας R02 `d688af597a403139170f94ad79d2fd1efc51c15f`, GitHub Actions `50682661755` με επιτυχία σε Windows και Ubuntu. Η δοκιμή με το Excel των Windows παραμένει χωριστή.

## R02 — Πρόγραμμα θεραπείας σε συνέχεια του R01

Η εγκατάσταση συγκρίνει το αποτύπωμα του αρχείου R01 με το αποδεικτικό της επιτυχούς δοκιμής. Αν το R01 έχει αλλάξει, κρατάμε τις αλλαγές για έλεγχο. Δεν επαναφέρουμε αυτόματα παλιότερη έκδοση. Ο εγκαταστάτης γράφει το νέο όνομα στο `R02_PILOT_FILE`. Το αρχείο μένει στον φάκελο Excel/previews. Η φόρμα χρησιμοποιεί την τοπική Python της εγκατάστασης και το script Python/tools/pilot_program_check.py του ίδιου repository.

1. Κλείνουμε το Excel. Από τον κύριο φάκελο του έργου τρέχουμε την εντολή R02 του σημειώματος. Περιμένουμε την ένδειξη `R02_INSTALL_AND_SCHEDULER=GREEN`. Ο εγκαταστάτης ελέγχει ότι η κατειλημμένη ώρα 08:30 απορρίπτεται και η 10:00 επιτρέπεται.
2. Στο μενού Μητρώου ανοίγουμε «Πρόγραμμα θεραπείας». Επιλέγουμε DEMO PILOT 01 UPDATED, ΦΘ, Δε-Τρ, 10:00, FICTIONAL PT. Αποθηκεύουμε, κλείνουμε τις φόρμες, ελέγχουμε το MASTER και κάνουμε Save & Exit. Πατάμε Enter στο PowerShell μετά το κλείσιμο. Το πρόγραμμα ελέγχει την πρώτη εγγραφή και κρατά αντίγραφο.
3. Στο ίδιο αρχείο και στον ίδιο ασθενή αλλάζουμε την ώρα ΦΘ σε 10:45. Πατάμε «Αποθήκευση προγράμματος». Μετά επιλέγουμε Εργο, Δε-Τρ, 10:00, FICTIONAL OT και αποθηκεύουμε δεύτερη φορά. Κλείνουμε τις φόρμες, ελέγχουμε το MASTER και κάνουμε Save & Exit. Πατάμε Enter στο PowerShell. Μετά τον τελικό έλεγχο κρατάμε το αρχείο της ένδειξης `KEEP_R02_PILOT`.
4. Σε διακοπή κρατάμε τα αρχεία και την έξοδο. Μετά την επιτυχή εγκατάσταση, η ίδια εντολή με `--resume ΟΝΟΜΑ_R02.xlsm` ελέγχει το συγκεκριμένο αντίγραφο και τις ολοκληρωμένες αποθηκεύσεις. Δεν επαναλαμβάνουμε την εγκατάσταση ή την πρώτη τοποθέτηση στα τυφλά.

### Εύρος και έλεγχοι

- Μία επαναλαμβανόμενη ώρα ανά ειδικότητα για παρόντα εσωτερικό ασθενή. Διαθέσιμες ΦΘ και Εργο. Θάλαμοι A01, A02, A03, B01, B02. Ημέρες Δε-Τρ, Δε-Τε-Πα, Τρ-Πε και Καθ/να. Το πρόγραμμα αφορά την εβδομαδιαία βάση και το MASTER. Η ημερήσια προβολή θεραπευτή, οι αλλαγές με ημερομηνία έναρξης, οι αφαιρέσεις και οι πολλαπλές ώρες μιας ειδικότητας εκκρεμούν.
- Ο προγραμματισμός χρησιμοποιεί το υπάρχον patient_program_draft και το propose_automatic_patient_schedule με δεσμευμένες επιλογές. Για ΦΘ ελέγχει επιπλέον τα διαστήματα του θεραπευτή. Η αυτόματη πρόταση θεωρεί το όνομα εργοθεραπευτή πληροφοριακό. Για το συγκεκριμένο πιλοτικό πλέγμα των 45 λεπτών προστέθηκε χωριστός έλεγχος σύμπτωσης ίδιου εργοθεραπευτή και ώρας σε κοινή ημέρα. Ο κανόνας περιορίζεται στο R02 και χρειάζεται επιβεβαίωση πριν από επέκταση.
- Κάθε προσπάθεια αποθήκευσης διατηρεί το τρέχον στιγμιότυπο `R02_*/before.xlsm` για έλεγχο. Η Python διαβάζει το στιγμιότυπο. Το VBA χρησιμοποιεί την προσαρμοσμένη ρουτίνα μεμονωμένης αποθήκευσης του patient_program_form_vba, την καταχώριση σταθερής ταυτότητας και το RefreshMasterPatientProgram. Σε σφάλμα πραγματικού Save διατηρούμε τα τεκμήρια και ελέγχουμε το αποθηκευμένο αρχείο πριν από άλλη ενέργεια. Δεν πιστοποιείται αυτόματη ανάκτηση μετά από αποτυχία αποθήκευσης.
- Η τοπική εκτέλεση κάλυψε 17 δοκιμές των R01/R02 με προσομοιωμένες τιμές κελιών και τον πραγματικό αλγόριθμο. Η τελική δοκιμή του VBA απαιτεί το Excel των Windows.




## Ιστορικό του ολοκληρωμένου ελέγχου R02

Το βήμα έχει ολοκληρωθεί. Η παρακάτω εντολή καταγράφεται για αναφορά και δεν επαναλαμβάνεται στο αποδεκτό αρχείο.

Από PowerShell στον κύριο φάκελο του έργου, στον κλάδο `work/afternoon-medical-scope-20261115`, με κλειστό Excel εκτελούμε

```powershell
git pull --ff-only
if ($LASTEXITCODE -eq 0) {
    python Python/tools/start_fictional_program_pilot.py --confirm-fictional-only --from-r01 DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm --resume DIOMIL_FUNCTIONAL_PILOT_4b1fbeb33bc7.xlsm --verify-final
}
```

Ο έλεγχος ανοίγει τα βιβλία στο Excel μόνο για ανάγνωση, με απενεργοποιημένες μακροεντολές. Δεν απαιτεί Enter μέσα στη δοκιμή, επανεγκατάσταση ή νέα εγγραφή στο πρόγραμμα. Τα αποτελέσματα καταγράφονται σε χωριστό JSON. Οι κανόνες των αναπληρώσεων και οι κλειδωμένες λειτουργίες της παραγωγικής εφαρμογής παραμένουν ως έχουν.

| Ένδειξη | Τι τεκμηριώνει |
| --- | --- |
| `R02_FINAL_NATIVE_READBACK=GREEN` | Οι δύο καταχωρίσεις συμφωνούν με το MASTER, το PATIENT_PLANNER και τον πίνακα κωδικών. Ελέγχθηκαν οι ασθενείς, το αρχικό πρόγραμμα και το κενό ημερολόγιο. |
| `R02_BEFORE_PT_MOVE` και `R02_BEFORE_OT` | Πλήθος σχετικών στιγμιοτύπων πριν από κάθε εγγραφή, όταν λείπει η ξεχωριστή επιβεβαίωση της πρώτης ΦΘ. |
| `R02_EXERCISE_ACCEPTED=YES` | Ελέγχθηκε και η προηγούμενη ΦΘ στις 10:00 με τον ίδιο κωδικό, με επιτυχή ανάγνωση των σχετικών βιβλίων. Το αρχείο `-exercise-accepted.json` αφορά μόνο το εικονικό pilot. |
| `PT_MOVE_HISTORY=NOT_PROVEN` και `R02_EXERCISE_ACCEPTED=NO` | Το τελικό πρόγραμμα πέρασε τον έλεγχο. Λείπει μοναδική τεκμηρίωση της μετακίνησης. Διατηρούμε το πρόγραμμα και την αναφορά `-final-state-*.json`. Ο κωδικός εξόδου 0 από μόνος του δεν τεκμηριώνει τη μετακίνηση. |
| `R02=SAFETY_STOP` | Διατηρούμε τα αρχεία. Εξετάζουμε την πλήρη έξοδο πριν από οποιαδήποτε επέμβαση. |

Αν υπάρχει ήδη `-PT-accepted.json`, ελέγχουμε το αντίστοιχο αντίγραφο, το αποτύπωμα SHA-256 και τον κωδικό ΦΘ. Διαφορετικά αναζητούμε σε `R02_*/before.xlsm` μία ΦΘ στις 10:00 πριν από την αλλαγή της και μία ΦΘ στις 10:45 πριν από την προσθήκη της Εργοθεραπείας. Η ΦΘ πρέπει να διατηρεί τον ίδιο κωδικό και στις τρεις καταστάσεις. Το `assignment.txt` πρέπει να αντιστοιχεί στην εκάστοτε ενέργεια. Το `check-status.txt`, αν υπάρχει, πρέπει να γράφει `ADMITTED`. Η ώρα δημιουργίας και το όνομα του φακέλου δεν χρησιμοποιούνται ως τεκμήρια. Δεν δημιουργούμε αναδρομικά απόδειξη για το πρώτο βήμα.

### Παλαιότερη διαδρομή για κενή ή μεμονωμένη πρώτη ΦΘ

Οι επόμενες οδηγίες ισχύουν μόνο αν δεν υπάρχουν ήδη και οι δύο θεραπείες. Για το συγκεκριμένο αποθηκευμένο R02 ακολουθούμε την εντολή `--verify-final` παραπάνω.

Με κλειστό Excel, από τον κύριο φάκελο του έργου μετά την ενημέρωση του κλάδου εκτελούμε

```powershell
python Python/tools/start_fictional_program_pilot.py --confirm-fictional-only --from-r01 DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm --resume DIOMIL_FUNCTIONAL_PILOT_4b1fbeb33bc7.xlsm --recover-first
```

- Το πρόγραμμα ελέγχει τις αποθηκευμένες τιμές. Η ένδειξη `R02_SAVED` αναφέρει ειδικότητα, ώρα, αριθμό επιλογής ημερών και εικονικό θεραπευτή. Η πρώτη επιλογή ημερών είναι Δε-Τρ.
- Με `R02_NEXT=CONTINUE` και επιτυχή επαλήθευση MASTER συνεχίζουμε στο δεύτερο άνοιγμα. Δεν επαναλαμβάνουμε την πρώτη τοποθέτηση.
- Με `ADD_PT` ή `EDIT_PT`, μετά την επιβεβαίωση των αρχικών στοιχείων, του MASTER και της διαθεσιμότητας, κρατάμε ακριβές αντίγραφο πριν ανοίξει η φόρμα. Επιλέγουμε DEMO PILOT 01 UPDATED, ΦΘ, Δε-Τρ, 10:00 και FICTIONAL PT. Πατάμε «Αποθήκευση προγράμματος», ελέγχουμε το MASTER και κλείνουμε με Save & Exit. Η διόρθωση απαιτεί διατήρηση του ίδιου AssignmentID. Η Python δεν τροποποιεί το πρόγραμμα μόνη της.
- Μετά το `PT_PLACEMENT_NATIVE_READBACK=GREEN`, μετακινούμε τη ΦΘ στις 10:45 και αποθηκεύουμε. Στη συνέχεια προσθέτουμε Εργο στις 10:00, Δε-Τρ, FICTIONAL OT και αποθηκεύουμε ξανά. Το Enter στο PowerShell δίνεται μετά από κάθε Save & Exit.
- Ασυμφωνία MASTER, μερική εγγραφή, ορφανός κωδικός, αλλαγές στον αρχικό ασθενή ή άγνωστο πρόγραμμα απαιτούν διατήρηση των στοιχείων για έλεγχο. Οι φάκελοι προηγούμενων προσπαθειών δεν τεκμηριώνουν από μόνοι τους ποια αποθήκευση πέτυχε. Οι νέες προσπάθειες αφήνουν διαγνωστικό check-status.txt όταν εκτελείται ο έλεγχος Python. Το ADMITTED αφορά την έγκριση πριν από την εγγραφή. Η αποθήκευση τεκμηριώνεται από την ανεξάρτητη ανάγνωση του βιβλίου.
