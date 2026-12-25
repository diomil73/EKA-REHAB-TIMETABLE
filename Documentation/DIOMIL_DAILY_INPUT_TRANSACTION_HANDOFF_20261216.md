<!-- DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216 -->

# DIOMIL | Ημερήσια συναλλαγή, Journal, Apply και Rollback

> **25/12/2026 — R04C αποδεκτή στο εικονικό pilot (8/8).** Σύμφωνα με την τοπική έξοδο PowerShell, κρατάμε το `DIOMIL_FUNCTIONAL_PILOT_856371116bce.xlsm` και όλα τα αποδεικτικά του. R04B `d232e4263961` ανέπαφη. Διακομιδή 23/11 και αναβολή μίας ΦΘ 24/11, ανεξάρτητες επαναφορές και προσομοίωση μετάβασης στην Τρίτη. Χωρίς Apply ή αποδοχή παραγωγής. Συνέχεια από R04C χωρίς επανάληψη, με διάκριση επαναφοράς κελιού και γραμμής και διαχείριση απουσίας ΦΘ.

> **25/12/2026 — R04B (PT_MOVE_2) αποδεκτή στο εικονικό pilot.** Σύμφωνα με την έξοδο PowerShell του χειριστή, διατηρούμε το `DIOMIL_FUNCTIONAL_PILOT_d232e4263961.xlsm` και τα αποδεικτικά του. Επιτυχία 4/4 μετά το άνοιγμα, A5=10:45 και A6=11:30, αποδεκτή R04 `cabacc5574e7` ανέπαφη. Χωρίς εφαρμογή ή αποδοχή παραγωγής. Επόμενο θέμα οι απουσίες, χωρίς επανάληψη R01–R04B.

> **25/12/2026 — R04 (PT_TEAM_1) αποδεκτή στο εξελισσόμενο ΕΙΚΟΝΙΚΟ pilot · νεότερο σημείο συνέχειας.** Βάση: `DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm`, release 4, parent `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Ο χειριστής ανέφερε από το PowerShell ότι το υπάρχον `-exercise-accepted.json` συμφωνεί με το manifest και το SHA-256 του αποθηκευμένου XLSM, με πέντε βήματα (23/11 TODAY → 24/11 TOMORROW → 24/11 REFRESH → 25/11 WED → 23/11 TODAY), DatedViews/Refresh/EmptyDay/ReturnToday/FictionalOnly=True, ProductionAcceptance=False. Το source receipt γράφεται μετά από verify_saved/verify_events. Η καταγραφή συμφιλιώνει το αναφερθέν τοπικό αποδεικτικό, όχι νέα native εκτέλεση ή ανεξάρτητη ανάγνωση των τοπικών αρχείων από το GitHub. Το `--inspect-r04` αφορά το παλαιό μικτό R04, όχι το διορθωμένο PT_TEAM_1· δεν επαναλαμβάνουμε τις R01–R04, δεν παρακάμπτουμε τους ελέγχους και διατηρούμε και τις δύο εκδόσεις, τα manifest/receipts και όλα τα traces. Δείτε την πλήρη έκθεση και τα όρια στο [DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md](DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md), ενότητα 25/12. **Επόμενο στάδιο (προτεινόμενη ονομασία R04B):** χρονολογημένη αλλαγή συγκεκριμένης ημέρας χωρίς αλλοίωση του εβδομαδιαίου προγράμματος, απουσίες/ακυρώσεις ασθενών, απουσία/επιστροφή ΦΘ, με επαλήθευση όλων των ειδικοτήτων στο date-effective MASTER. Μετά R05, ελεγχόμενες προτάσεις/αποφάσεις αναπληρώσεων, εξιτήρια, κλείσιμο ημέρας και στατιστικά. Δεν υλοποιήθηκε ακόμη R04B/R05. Apply/Grouped Save/production gates παραμένουν κλειστά, 8/72 κλινικής/πλήρους αποδοχής αμετάβλητο. Η παλαιότερη ένδειξη «εκκρεμεί R04» παρακάτω είναι ιστορική.

**Checkpoint ημερομηνίας:** 16/12/2026  
**Branch:** `work/afternoon-medical-scope-20261115`  
**Τελευταίο επιβεβαιωμένο τοπικό HEAD:** `518725e4664865967ac78b5d76fde6f8c9081355`

> Το HEAD παραπάνω είναι το τελευταίο που έδωσε ο χρήστης. Δεν αποτελεί απόδειξη ότι το remote είναι συγχρονισμένο. Ο συγχρονισμός remote πρέπει να ελεγχθεί ξεχωριστά πριν από οποιοδήποτε pull ή push.

## 1. Τρέχουσα κατάσταση repository και ασφάλειας

- Στο τελευταίο safety check: `git diff --name-only` κενό και `git diff --cached --name-only` κενό.
- Στο τελευταίο inventory: **407 untracked αρχεία**. Περιλαμβάνουν παλιά logs, forensic backups, previews και synthetic workbooks.
- Τα untracked αρχεία είναι στοιχεία εργασίας και πρέπει να διατηρηθούν. **Απαγορεύονται `git clean`, μαζικές διαγραφές, μετακινήσεις, reset ή stash ως τρόπος «καθαρισμού».**
- Οι τελευταίες επιθεωρήσεις πηγαίου κώδικα ήταν read-only: `SOURCE_MODIFIED=NO`, `WORKBOOKS_OPENED=NO`, `MACROS_EXECUTED=NO`.
- Δεν έχει δοθεί operational acceptance για την ημερήσια λειτουργία.

## 2. Επιχειρησιακή προτεραιότητα του έργου

Η σειρά που έχει ορίσει ο χρήστης παραμένει:

1. Να λειτουργούν σωστά οι καθημερινοί μηχανισμοί: εγγραφές ασθενών, τοποθέτηση στο πρόγραμμα, φοιτητές, αφαίρεση συνταξιοδοτημένου θεραπευτή, ημερήσιο πρόγραμμα θεραπευτών, αλλαγές ημερών/ωρών/θεραπευτών, απουσίες θεραπευτών και επιστροφή τους, απουσίες ασθενών με λόγους και μερική/ολική αφαίρεση συνεδριών, εξιτήριο.
2. Έπειτα σωστά στατιστικά, ημερήσιες εγγραφές και κλείσιμο ημέρας.
3. Έπειτα χρώματα και εικαστικό μέρος.
4. Έπειτα ορισμοί χρηστών και PIN για δοκιμαστική διανομή.
5. Έπειτα φύλλο Διοικητή.
6. Τέλος ατομική πρόοδος ασθενούς ανά 15ήμερο, σύμφωνα με τις ήδη δοθείσες απαιτήσεις.

Μην αλλάξεις αυτή τη σειρά χωρίς ρητή νέα οδηγία.

## 3. Επιβεβαιωμένα ευρήματα για Daily Input / Journal

### 3.1 Apply gate

Στο `Python/rehab_excel/daily_input_journal_vba.py`:

- `DailyInputJournalApplyEnabled()` επιστρέφει `False`.
- Υπάρχει ρητό σχόλιο ότι η πλήρης μηχανή Apply/Restore δεν έχει ενεργοποιηθεί.
- Υπάρχουν τεχνικές είσοδοι PREPARED (`ProbeDailyInputPreparedJournal`, `RunPreparedDailyInputJournalProbe`, `PersistPreparedDailyInputJournal`).
- Η γέφυρα αυτή δεν αποδεικνύει ολοκληρωμένη παραγωγική αλυσίδα Apply/Restore.

Στο `Python/rehab_excel/daily_input_action_vba.py` οι `ApplyDailyInputPreview()` και `ApplyValidatedDailyInputPayload()` προστατεύονται από το ίδιο gate. **Το gate πρέπει να παραμείνει False** μέχρι να περάσει ολόκληρη η συνθετική αποδοχή.

### 3.2 Lifecycle model

Στο `Python/rehab_excel/daily_input_operation.py` υπάρχει ήδη:

- `DailyInputOperationPhase`
- `DailyInputOperation`
- `advance_daily_input_operation()`
- `may_report_success`, το οποίο επιτρέπει αναφορά επιτυχίας μόνο στην κατάσταση `COMPLETE`.

Δεν έχει αποδειχθεί ότι αυτό το μοντέλο είναι συνδεδεμένο end-to-end με το VBA Apply, το Journal και την ανάκαμψη. Μην κατασκευάσεις δεύτερο lifecycle model.

### 3.3 Replacement transaction

Στο `Python/rehab_excel/global_replacement_action_vba.py`, η `PersistReplacementPayload()`:

1. Ελέγχει το `DailyInputJournalApplyEnabled()`.
2. Διαβάζει και διαχωρίζει `REPLACEMENT`, `SUSPENSION` και `PATCH` payload rows.
3. Δημιουργεί πλήρες αντίγραφο με `ThisWorkbook.SaveCopyAs rollbackPath`.
4. Γράφει replacement facts και suspensions.
5. Όταν `applyFinalPatches=True`, δημιουργεί patch payload και καλεί `ApplyValidatedDailyInputPayload(patchPath)`.
6. Αποθηκεύει ξανά με `ThisWorkbook.Save`.
7. Σε αποτυχία καλεί `RestoreReplacementTransaction(...)` και `ThisWorkbook.Save`.
8. Καταλήγει ρητά σε `RecoveryUnverified`, επειδή το copy-back δεν έχει ανεξάρτητη επαλήθευση.
9. Διατηρεί το rollback evidence όταν το replacement commit αποτυγχάνει.

Αυτό αποδεικνύει ότι υπάρχει ξεχωριστή replacement transaction με δικό της backup/save/recovery και εσωτερική κλήση Apply. Δεν αποδεικνύει ότι η replacement transaction έχει ενσωματωθεί σε μία ενιαία ημερήσια συναλλαγή. Πρέπει να εξεταστεί προσεκτικά η πιθανότητα εμφωλευμένου Apply και πολλαπλών ενδιάμεσων saves.

### 3.4 Operational views

Στο `Python/rehab_excel/daily_input_action_vba.py`, η `RefreshOperationalViews()`:

- Αποκτά `MASTER_SCHEDULE` και `THERAPIST_DAILY`.
- Καλεί `RenderTherapistWorkloadStrip`.
- Καλεί `ApplyMasterView`.
- Σε error γράφει diagnostic και εμφανίζει μήνυμα ότι οι αλλαγές έχουν αποθηκευτεί αλλά η κεντρική εικόνα δεν ενημερώθηκε.

Δεν εκτελεί συνολικό rollback σε αυτή τη διαδρομή.

Στο `Python/rehab_excel/master_toolbar_vba.py`, η `ApplyMasterView()` χρησιμοποιεί `On Error Resume Next`. Αυτό μπορεί να καταπιεί σφάλματα και πρέπει να αξιολογηθεί πριν θεωρηθεί αξιόπιστο το αποτέλεσμα της `RefreshOperationalViews()`.

Η `RenderTherapistWorkloadStrip` δεν βρέθηκε στην αναζήτηση των Python source files που έγινε. Αυτό **δεν αποδεικνύει ότι λείπει**: πρέπει να αναζητηθεί και σε embedded VBA components, exported `.bas/.cls/.frm`, generated component sources και designer code.

### 3.5 Double-booking review

Η `ShowDoubleBookingReview()` στο `double_booking_review_vba.py` προετοιμάζει review JSON/TSV και εμφανίζει modal review form. Η ύπαρξή της δεν αποδεικνύει ότι η απόφαση διπλοκράτησης συνδέεται ήδη με την ενιαία ημερήσια συναλλαγή.

## 4. Τι έχει ήδη περάσει και δεν πρέπει να επαναληφθεί χωρίς λόγο

- Η συνθετική κατασκευή patient-entry/scheduling workbook είχε `SYNTHETIC_PATIENT_ENTRY_SCHEDULING_ASSEMBLY=GREEN`, component source/designer readback GREEN και native save-close-reopen GREEN.
- Η συνθετική εγγραφή ενός fictional patient και το registry/planner/master disk readback είχαν GREEN.
- Η συνθετική αποθήκευση grouped patient program είχε `SYNTHETIC_PATIENT_PROGRAM_NATIVE=GREEN`, `FICTIONAL_WEEKLY_ROWS=2` και planner/master disk readback GREEN.
- Αυτά δεν αποτελούν operational acceptance: δεν έγινε εγγραφή πραγματικών ασθενών, δεν επιβεβαιώθηκε το click της πραγματικής φόρμας Save και δεν επαληθεύτηκε η ημερήσια προβολή θεραπευτών.
- Τα ήδη επιτυχημένα tests δεν επαναλαμβάνονται χωρίς συγκεκριμένη τεχνική αιτία ή αλλαγή που απαιτεί regression.

## 5. Ακριβώς τι απομένει

### Πρώτο επόμενο βήμα: κλείσιμο της χαρτογράφησης κλήσεων

Να εντοπιστούν οι **ορισμοί και όλοι οι callers** των:

- `RestoreReplacementTransaction`
- `ApplyValidatedDailyInputPayload`
- `RenderTherapistWorkloadStrip`

Η αναζήτηση πρέπει να καλύψει όλο το repository και όχι μόνο `Python/**/*.py`: embedded VBA source strings, exported `.bas`, `.cls`, `.frm`, form/designer code και component manifests. Να καταγραφούν file/module, γραμμή, caller και αν η κλήση προκαλεί Save, SaveCopyAs, Restore ή άλλη εγγραφή.

### Δεύτερο βήμα: ενιαίο transaction design

Με βάση τον πραγματικό call graph, να αποφασιστεί πώς θα επαναχρησιμοποιηθούν οι υπάρχοντες μηχανισμοί ώστε να υπάρχει ένας transaction coordinator, όχι παράλληλο δεύτερο σύστημα.

Η αποδεκτή λογική πρέπει να καλύπτει:

1. PREPARED journal με επαληθευμένη αρχική κατάσταση.
2. APPLY_STARTED πριν από την πρώτη workbook mutation.
3. Όλες τις ημερήσιες αλλαγές, replacement facts και suspensions μέσα στο ίδιο ελεγχόμενο όριο.
4. Ενημέρωση MASTER και THERAPIST_DAILY και όλων των απαιτούμενων operational projections.
5. Διαχείριση εκκρεμών αποφάσεων/αναπληρώσεων χωρίς ανεξάρτητο nested Apply ή ανεξέλεγκτο ενδιάμεσο Save.
6. Commit μόνο αφού ολοκληρωθούν οι εγγραφές και τα readbacks.
7. Save, Close και ανεξάρτητο read-only reopen.
8. Σε οποιαδήποτε αποτυχία, πλήρη επαναφορά όλων των επηρεασμένων workbook parts και ανεξάρτητη επαλήθευση.
9. `ROLLED_BACK` μόνο όταν η επαναφορά έχει αποδειχθεί. Διαφορετικά fail-closed κατάσταση αβεβαιότητας, διατήρηση όλων των evidence/backup artifacts και ρητή απαγόρευση συνέχισης εγγραφών.
10. `COMPLETE` μόνο όταν το lifecycle και όλα τα ανεξάρτητα readbacks συμφωνούν.

### Τρίτο βήμα: tests πριν από gate change

- Source-level regression tests για το call graph και τις απαγορευμένες nested saves.
- Synthetic native Excel success case.
- Synthetic failure injection σε κάθε ουσιώδες στάδιο: PREPARED, facts, suspensions, patches, MASTER projection, THERAPIST_DAILY projection, save, reopen, rollback και rollback readback.
- Επιβεβαίωση όλων των affected sheets/rows/values πριν και μετά.
- Επιβεβαίωση ότι τα πραγματικά/ιδιωτικά workbooks δεν ανοίχτηκαν και ότι δεν χρησιμοποιήθηκαν πραγματικά PIN ή δεδομένα ασθενών.
- Το Apply gate μένει κλειστό σε όλα αυτά τα στάδια. Αλλαγή του gate μόνο μετά από ρητή τεχνική αποδοχή του πλήρους synthetic lifecycle.

## 6. Safety και συνεργασία

- Μην ανοίγεις πραγματικά ιδιωτικά workbooks για αυτά τα διαγνωστικά.
- Μην εκτελείς macros σε ιδιωτικά βιβλία.
- Μην ενεργοποιείς `DailyInputJournalApplyEnabled`.
- Μην κάνεις `git clean`, `reset`, μαζικό delete, stash ή μετακίνηση των 407 untracked αρχείων.
- Μην υποθέτεις ότι local HEAD και remote HEAD ταυτίζονται. Έλεγξε remote μόνο με ασφαλές fetch/fast-forward preflight και χωρίς να συγκρουστεί με untracked files.
- Μην επαναλαμβάνεις ήδη GREEN tests χωρίς λόγο.
- Να ξεχωρίζεις πάντα source tests, CI, synthetic native Excel acceptance, private read-only inspection και operational acceptance. Είναι διαφορετικά επίπεδα απόδειξης.
- Όταν υπάρχει αποτυχία, διατήρησε ακριβώς το output και τα generated files. Μην κάνεις αυτόματο retry αν η κατάσταση μπορεί να είναι αβέβαιη.

## 7. Οδηγία εκκίνησης για νέα συνομιλία

Ξεκίνα διαβάζοντας αυτό το checkpoint και τους τέσσερις οδηγούς συνέχειας. Έπειτα ζήτησε/έλεγξε μόνο την τρέχουσα κατάσταση του τοπικού repository (branch, HEAD, tracked status, staged status, untracked count). Μην επαναλάβεις τις προηγούμενες απογραφές.

Συνέχισε από το πρώτο επόμενο βήμα της §5: πλήρης εντοπισμός definitions και callers των `RestoreReplacementTransaction`, `ApplyValidatedDailyInputPayload` και `RenderTherapistWorkloadStrip` σε όλες τις μορφές VBA/source. Μετά παράδωσε συγκεκριμένο call graph και gaps, και προχώρησε στην υλοποίηση χωρίς να περιμένεις έγκριση για read-only εργασία. Σταμάτα μόνο όταν απαιτείται ενέργεια του χρήστη στον υπολογιστή ή ρητή επιχειρησιακή απόφαση.

**Τρέχουσα τελική θέση:** Η ημερήσια Apply/Restore αλυσίδα δεν έχει αποδειχθεί end-to-end. Το Apply gate παραμένει `False`. Δεν υπάρχει operational acceptance.


## 20/12/2026 — Τρέχον checkpoint και ακριβής επόμενη ενέργεια

**Υπερισχύει παλαιότερων επόμενων βημάτων του παρόντος αρχείου.**
- Συνθετικό native roundtrip σήμερα → αύριο → σήμερα, draft/applied separation και ημερομηνιακή/ενδοημερήσια ανανέωση άλλης ειδικότητας έχουν ήδη GREEN evidence (αναλυτικά στον Operation Journal Gate).
- Το τελευταίο accepted artifact είναι `Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66/fictional-restored-reconstructed.xlsm` με `replacement-plan.tsv` και `replacement-response.json`. Ο χρήστης ανέφερε `FICTIONAL_RESTORE_AND_REPLAN=GREEN`, `REPLAN_EXIT_CODE=0`, `NEW_PROPOSED_CLOCK=08:30`, `OTHER_DATE_ACTIVE_COVER_PRESERVED=GREEN`, `STALE_CLOCK_NOT_REUSED=GREEN`, `ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES`, `NEW_REPLACEMENT_EXECUTED=NO`. Προηγούμενο native stopped witness και PREPARED evidence: `Excel/previews/DIOMIL_SYNTHETIC_REPLAN_8b39857e5bd6`. Μην επαναλάβεις την αποκατάσταση ή τον solver.
- Source/CI: commit `7d81b8e043ec7167c832723976a62627de031fc2`, Actions `50528782189` SUCCESS. Νέο fixture-only application code `649864752673c16833ef6fa0ba605529be760121`, Actions `50602489743` SUCCESS (ολοκληρώθηκε). 2 focused local package groups και Python compilation GREEN. Εκκρεμεί actual native εφαρμογή του ήδη υπολογισμένου 08:30.
- Επόμενο PC-only: σύμφωνα με `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`, από το repository root, ως **ένα** scriptblock, μόνο εφόσον το προηγούμενο τεστ δεν έχει ήδη εκτελεστεί και το exact executable CI είναι GREEN:

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python Python/tools/rehearse_fictional_replanned_replacement_native.py --replan-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66" --prior-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_8b39857e5bd6" --confirm-fictional-only
    $code = $LASTEXITCODE
    "REPLACEMENT_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

- Το test χρησιμοποιεί canonical fact validator, formula-aware ημερήσιο MASTER writer, therapist renderer και native patch worker σε νέο συνθετικό αντίγραφο, με μία parent Save. Δεν εκτελεί macros ή παραγωγικό Apply. Το υπάρχον PREPARED journal διατηρείται. Δεν συνιστά installed VBA routing, θετική authenticated journal μετάβαση, τελική επιχειρησιακή αποδοχή ή έγκριση πραγματικών δεδομένων.
- Επιχειρησιακός κανόνας: προετοιμασία αυριανού προγράμματος από σήμερα πριν ολοκληρωθεί η σημερινή ημέρα, αναθεώρηση αύριο το πρωί και μέσα στην ημέρα από κάθε νέο επαληθευμένο MASTER, με ωράρια όλων των ειδικοτήτων, λοιπές υπάρχουσες δεσμεύσεις και κανόνες αναπληρώσεων. Draft, applied και ιστορικό διαφορετικών ημερομηνιών παραμένουν διακριτά. Μη δημιουργηθεί νέος αλγόριθμος ή αλλαγή πολιτικής χωρίς οδηγία.
- Αμέσως μετά το native αποτέλεσμα συνέχισε στο επόμενο εφικτό βήμα (Applied Archive + τελική επαλήθευση και πιστοποιημένη lifecycle/rollback ενσωμάτωση), όχι σε επανάληψη προηγούμενων GREEN. Η αρίθμηση 8/72 είναι επίσημα κριτήρια αποδοχής, όχι αριθμός εκτελεσμένων tests. Παραμένει 8/72. Ενημέρωση των οδηγών σε κάθε ουσιαστικό checkpoint, με διάκριση source/CI/native/operational. Μην διακόπτεις την εργασία εκτός αν απαιτηθεί native PC test ή πραγματική απόφαση του χρήστη.


## 20/12/2026 — Νεότερο αποτέλεσμα: native replacement Save GREEN, resource gate STOP

- Ο χρήστης έλαβε `PRESERVED_PROPOSAL_AND_PATCH_PAYLOAD=GREEN`, `NATIVE_REPLACEMENT_SINGLE_SAVE=GREEN`, `ALL_ORIGINAL_EVIDENCE_UNCHANGED=YES`, exit 2 λόγω `Unexpected drawing/control delta`. Φάκελος `Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_344edb161a0e` περιέχει το αποθηκευμένο `fictional-applied-native-witness.xlsm`. Η πραγματική συνθετική εγγραφή και μία αποθήκευση ολοκληρώθηκαν· ανεξάρτητη τελική αποδοχή ΟΧΙ.
- **Μην επαναλάβεις την εγγραφή ή το Excel Save.** Το νέο mode `--resume-output` χρησιμοποιεί μόνο το αποθηκευμένο witness, δημιουργεί byte-exact αντίγραφο, επαληθεύει independently το νέο fact/άλλη ημέρα/MASTER/THERAPIST_DAILY/journal και ανασυνθέτει μόνο τους αρχικούς ακριβείς πόρους. Περιορισμένη γεωμετρική σύγκριση anchors και shape translation/extent, εκτύπωση μόνο paths/counts. Οποιαδήποτε άλλη αλλαγή σχήματος, macro binding, κειμένου, style ή controls σταματά. Οι προηγούμενοι αυστηροί και παραγωγικοί μηχανισμοί δεν αλλάζουν. Κώδικας `e2d7dd598c0167feba93070115628c33f5d272ec`, τέσσερις focused local ομάδες και compile GREEN, CI υπό επαλήθευση.
- Ακριβές επόμενο PC βήμα μετά τον έλεγχο CI, **μία** εντολή scriptblock σύμφωνα με τον PowerShell οδηγό:

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python Python/tools/rehearse_fictional_replanned_replacement_native.py --replan-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66" --prior-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_8b39857e5bd6" --resume-output "Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_344edb161a0e" --confirm-fictional-only
    $code = $LASTEXITCODE
    "REPLACEMENT_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

- Μετά GREEN: συνέχισε Applied Archive, journal lifecycle και authenticated owner/rollback, όχι επανάληψη προηγούμενων GREEN. Η ημερομηνιακή και ενδοημερήσια ανανέωση παραμένει υποχρεωτική. Το 8/72 παραμένει, production Apply/Grouped Save locked, operational acceptance NO. Διατήρησε όλες τις αποδείξεις.


## 20/12/2026 — Νέα αναπλήρωση 08:30 πλήρως native GREEN, συνέχεια Applied Archive

- Operator αποτέλεσμα `Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2`, exit 0, `PRESERVED_NATIVE_REPLACEMENT_READBACK=GREEN`, `NEW_REPLACEMENT_NATIVE_READBACK=GREEN`, `MASTER_AND_THERAPIST_NATIVE=GREEN`, `OTHER_DATE_ACTIVE_COVER_PRESERVED=GREEN`, `NEW_APPLIED_CLOCK=08:30`, `ORIGINAL_VBA_AND_DRAWING_EXACT=GREEN`, 8 row/rowOff geometry deltas και 0 other, `REPLACEMENT_STAGE_REPEATED=NO`, `EXCEL_SAVE_REPEATED=NO`. Αποδεκτό απομονωμένο συνθετικό native γραπτό αποτέλεσμα, όχι λειτουργική αποδοχή. Previous executable CI 50603177236 SUCCESS. Μην ξανατρέξεις αυτό ή προηγούμενα GREEN.
- Νέο code `b149592364f352245742035685e901d950709a8c`: πραγματικό native archive staging μέσω υφιστάμενου canonical archive planner και parent-owned protected writer σε νέο απομονωμένο αντίγραφο με μία Save. Ανεξάρτητο νέο Applied Archive, pending draft/άλλη ημερομηνία/ιστορικό/MASTER/θεραπευτές έλεγχος. Τελική ανασύνθεση μόνο των επιβεβαιωμένων archive digest/payload literals με ακριβή διατήρηση όλων των άλλων package δεδομένων. Περιορισμός same chunk layout για το συγκεκριμένο fixture, shared-string index μόνο αν όλες οι αναφορές είναι εγκεκριμένα archive cells. Προβλέπεται `--resume-output` αν native archive Save περάσει αλλά ο επόμενος έλεγχος σταματήσει, ώστε να μη γίνει ξανά η εγγραφή. Πέντε local focused groups/compile GREEN, CI υπό επαλήθευση. Ο πραγματικός authenticated route απαιτεί REPLACEMENTS_RESOLVED, δεν κατασκευάζουμε τέτοια journal φάση.
- Επόμενο PC-only τεστ μετά exact code CI GREEN, **ένα** scriptblock από το repo root:

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python Python/tools/rehearse_fictional_replacement_applied_archive_native.py --applied-output "Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2" --replan-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66" --prior-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_8b39857e5bd6" --confirm-fictional-only
    $code = $LASTEXITCODE
    "ARCHIVE_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

- Μετά GREEN, προχώρησε στην authenticated full transaction lifecycle, final/readback/rollback και UI integration. Τα προηγούμενα συνθετικά GREEN δεν επαναλαμβάνονται. Η προετοιμασία αύριο από σήμερα και οι αναθεωρήσεις κατά την ημέρα με όλους τους κλάδους παραμένουν κανόνας. Production Apply/Grouped Save locked, 8/72 operational acceptance unchanged. Διατήρηση όλων των untracked τεκμηρίων.


## 20/12/2026 — Applied Archive exact no-op

> **20/12/2026 — Νεότερο checkpoint: Applied Archive ήδη ενημερωμένο, native no-op εκκρεμεί.** `DIOMIL_SYNTHETIC_ARCHIVE_99ac285e2284`, exit 2, σταμάτησε στο υποχρεωτικό nonempty archive delta πριν εγγραφή. Canonical planner πέρασε· δεν απαιτείται τεχνητή αλλαγή. Νέο εκτελέσιμο commit `0478af17c9fe97819954d0ac66da83b3b3a12923`: exact date/chunk identity και native protected writer no-op σε byte-exact αντίγραφο, χωρίς Save, ακολούθως independent native readback και πλήρης SHA256 ισότητα. 7 focused local groups + compile GREEN, CI υπό επαλήθευση. **ΜΗΝ επαναλάβεις την αναπλήρωση των 08:30 ούτε το replan/restore.** Επόμενο ίδιο archive command χωρίς --resume-output (δεν δημιουργήθηκε saved witness), στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` νεότερη ενότητα. Ακόμη PREPARED, 8/72 unchanged, production Apply/Grouped Save locked. Μετά native GREEN, authenticated transaction lifecycle/final/rollback/UI. Διατήρησε όλα τα evidence.

**Επόμενο PC τεστ (μετά CI GREEN):**

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python Python/tools/rehearse_fictional_replacement_applied_archive_native.py --applied-output "Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2" --replan-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66" --prior-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_8b39857e5bd6" --confirm-fictional-only
    $code = $LASTEXITCODE
    "ARCHIVE_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

Αναμενόμενα: `APPLIED_ARCHIVE_ALREADY_MATCHED=YES`, `NATIVE_APPLIED_ARCHIVE_NOOP=GREEN`, `EXCEL_SAVE_PERFORMED=NO`, `ALL_PACKAGE_MEMBERS_BYTE_EXACT=GREEN`, `APPLIED_ARCHIVE_NATIVE_READBACK=GREEN`, `TODAY_APPLIED_INPUT_ALREADY_CURRENT=GREEN`, `ARCHIVE_EXIT_CODE=0`. Το νέο artifact δεν είναι απόδειξη αλλαγής archive, μόνο πραγματικού native no-op. Καμία νέα φάση ή operational acceptance.


**CI verification:** executable `0478af17c9fe97819954d0ac66da83b3b3a12923`, run `50604758530` completed SUCCESS; all four Windows/Linux synthetic safety and complete regression jobs passed. Native Excel no-op command is now ready. Operational acceptance remains NO, 8/72 unchanged.


## 20/12/2026 — Native Applied Archive no-op accepted; detached evidence transport

> **20/12/2026 — Νεότερο checkpoint: Applied Archive native GREEN, συνέχεια detached evidence transport.** `DIOMIL_SYNTHETIC_ARCHIVE_8a46227f65f6` exit 0: exact no-op, ολόκληρο workbook byte-exact, native independent Applied Archive, σήμερα ήδη ενημερωμένο, αύριο/drafts, replacement 08:30, MASTER/THERAPIST, finalized/PREPARED journal όλα GREEN. Zero Save/positive phase/production Apply. ΜΗΝ επαναλάβεις προηγούμενες εγγραφές. Νέο source-only Ed25519 detached audit και ασφαλής file bridge (7 local unittest groups GREEN), actual native report transport test στο `rehearse_fictional_archive_detached_audit_native.py`, εκτελέσιμο `ed3d7feccdf07e35dcc629e85996a0a3077c3425`, CI υπό επαλήθευση. Test-only ephemeral key, χωρίς enrollment, actual PREPARED prefix δεν επιτρέπει skip, πραγματική production gate παραμένει κλειστή. Πλήρης εντολή στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`, όρια στο `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Μετά native transport GREEN, πραγματική external trust/owner lifecycle και rollback/UI. 8/72 unchanged· όλα τα evidence διατηρούνται.

**Επόμενο PC τεστ (μετά exact code CI GREEN):**

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python -c "from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey"
    if ($LASTEXITCODE -ne 0) {
        python -m pip install "cryptography>=41,<51"
        if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: cryptography dependency unavailable" }
    }
    python Python/tools/rehearse_fictional_archive_detached_audit_native.py --archive-output "Excel/previews/DIOMIL_SYNTHETIC_ARCHIVE_8a46227f65f6" --applied-output "Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2" --replan-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66" --confirm-fictional-only
    $code = $LASTEXITCODE
    "DETACHED_AUDIT_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

Αναμενόμενα: `NATIVE_PROPOSED_ARCHIVE_REPORT=GREEN`, `NATIVE_REPORT_FILE_SIGNATURE_AUDIT=GREEN`, `ACTUAL_PREPARED_PREFIX_CANNOT_SKIP_PHASES=GREEN`, `UNENROLLED_TEST_KEY_DENIED=GREEN`, `PRODUCTION_PHASE_AUTHORIZATION_DENIED=GREEN`, `PREPARED_JOURNAL_UNCHANGED=GREEN`, `FICTIONAL_NATIVE_DETACHED_ARCHIVE_AUDIT=GREEN`, exit 0. No Excel Save, real attestation or persisted positive journal phases.


**CI verification:** detached signature audit `372dfa709634a3f165aa53033f37a628a1243829` run 50605836190 SUCCESS; file transport `981a728a5fe9c257fa6a74083a963443301e8a95` run 50605956212 SUCCESS; exact native diagnostic code `ed3d7feccdf07e35dcc629e85996a0a3077c3425` run 50606143170 SUCCESS (Windows/Linux full regression and synthetic safety). PC-only native transport command now ready. No operational authority or count uplift.


## 20/12/2026 — Windows transport identity correction; preserve native report

> **20/12/2026 — Νεότερο checkpoint: native archive report GREEN, Windows file identity safety stop.** `DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac` exit 2: cryptography 50.0.2 installed, native source/report GREEN, all evidence unchanged. Stop at incompatible lstat/fstat identity comparison, no Excel Save/phase append/Apply. New native Windows path/descriptor FileIdInfo + stable metadata snapshots, no fallback, 8 local groups pass; focused Windows Python 3.14 CI added. Source `97b531de50d6a6ee412cdea7a5d1b7e6f62ed5c2`. Next PC test only preserved fictional signature transport via --preserved-test-output; do NOT regenerate report/key or repeat native Excel. Historical issuance clock strictly test-only, expiry still denied, actual PREPARED and production gates remain closed. Full command in `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`. Count 8/72 unchanged.

**Επόμενο PC τεστ (μόνο μετά CI GREEN):**

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python Python/tools/rehearse_fictional_archive_detached_audit_native.py --archive-output "Excel/previews/DIOMIL_SYNTHETIC_ARCHIVE_8a46227f65f6" --applied-output "Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2" --replan-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66" --preserved-test-output "Excel/previews/DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac" --confirm-fictional-only
    $code = $LASTEXITCODE
    "DETACHED_AUDIT_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

Expected: `PRESERVED_NATIVE_REPORT_REBOUND=GREEN`, `HISTORICAL_TEST_CLOCK_ONLY=YES`, `NATIVE_REPORT_REPEATED=NO`, `NEW_TEST_KEY_GENERATED=NO`, `NATIVE_REPORT_FILE_SIGNATURE_AUDIT=GREEN`, `EXPIRED_TEST_PROOF_DENIED=GREEN`, `ACTUAL_PREPARED_PREFIX_CANNOT_SKIP_PHASES=GREEN`, `UNENROLLED_TEST_KEY_DENIED=GREEN`, `PRODUCTION_PHASE_AUTHORIZATION_DENIED=GREEN`, `FICTIONAL_NATIVE_DETACHED_ARCHIVE_AUDIT=GREEN`, exit 0. No user dependency reinstall necessary. Historical proof test, not fresh or operational authorization.


**CI verification:** Windows native handle identity + preserved fictional transport revision `97b531de50d6a6ee412cdea7a5d1b7e6f62ed5c2` run 50606766473 SUCCESS, including dedicated Windows Python 3.14 identity test and existing Windows/Linux full regressions. Operator may now run the preserved-proof command; actual PC transport still pending, native report generation already GREEN. No operational authority/count uplift.


## 20/12/2026 — Detached transport accepted; actual first saved phase request

> **20/12/2026 — Νεότερο checkpoint: Windows detached native transport GREEN, πραγματικό PREPARED handoff.** `DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac` exit 0: preserved report native signature audit passed, expired proof/skip/unenrolled key/production phase denied, no new report/key/Save/journal append/Apply, source evidence unchanged. Do NOT repeat. New actual saved-phase handoff checks durable protected journal bytes and exact owner checkpoint, report scope, candidate/prefix and artifact hashes; 10 local unittest groups pass. Executable `44e7947f1887903b4367d302ef1f572e5bf7585d`. Next PC test only new unsigned request + actual native input/ledger report for immediately legal INPUT_AND_LEDGER_COMMITTED from preserved initial checkpoint, not a fictional phase skip. No key enrollment/authority; external independent trust and full transaction/rollback/UI still open. Full command in `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`. Count 8/72 unchanged.

**Επόμενο PC τεστ (μόνο μετά CI GREEN):**

```powershell
& {
    $branch = "work/afternoon-medical-scope-20261115"
    if ((git branch --show-current) -ne $branch) { throw "SAFETY STOP: wrong branch" }
    if ((git diff --name-only) -or (git diff --cached --name-only)) { throw "SAFETY STOP: tracked changes" }
    git pull --ff-only origin $branch
    if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git update failed" }
    python Python/tools/rehearse_fictional_first_saved_phase_handoff_native.py --prior-output "Excel/previews/DIOMIL_SYNTHETIC_REPLAN_8b39857e5bd6" --confirm-fictional-only
    $code = $LASTEXITCODE
    "FIRST_HANDOFF_EXIT_CODE=$code"
    if ($code -ne 0) { throw "SAFETY STOP: preserve all evidence" }
}
```

Expected: `ACTUAL_DURABLE_PREPARED_NATIVE=GREEN`, `ACTUAL_PREPARED_FIRST_PHASE_REQUEST=GREEN`, `NATIVE_INPUT_LEDGER_REPORT=GREEN`, `ACTUAL_SAVED_REQUEST_REPORT_BOUND=GREEN`, `HYPOTHETICAL_PREFIX_REFUSED=GREEN`, `UNSIGNED_REPORT_NOT_OPERATIONAL=GREEN`, `FICTIONAL_FIRST_SAVED_PHASE_HANDOFF=GREEN`, exit 0. External signature request only, no enrollment or persisted phase.


**CI verification:** exact actual saved-phase handoff revision `44e7947f1887903b4367d302ef1f572e5bf7585d` run 50607550795 SUCCESS including Windows/Linux full regression and Windows 3.14. PC native report/request test now ready; no operational authority or count uplift.


## 20/12/2026 — Actual saved-phase handoff native GREEN; tangible fictional visual review. Operator `DIOMIL_SYNTHETIC_PHASE_HANDOFF_d4e06a9a2f9a`, exit 0: ACTUAL_DURABLE_PREPARED_NATIVE, ACTUAL_PREPARED_FIRST_PHASE_REQUEST, NATIVE_INPUT_LEDGER_REPORT, ACTUAL_SAVED_REQUEST_REPORT_BOUND, HYPOTHETICAL_PREFIX_REFUSED, UNSIGNED_REPORT_NOT_OPERATIONAL, PREPARED_JOURNAL_UNCHANGED all GREEN. Original evidence unchanged, external signature request only, no test key, Save, positive phase, Apply, macros or operational acceptance. Exact earlier CI 50607550795 SUCCESS. Do not repeat this accepted test. The next actual lifecycle barrier is an independently administered verifier trust/actor and real single-owner durable integration; no fabricated key or phase allowed. Do not silently relax the documented gate or scheduling rules. The operator is understandably frustrated with repeated unchanged acceptance-count announcements: report newly closed technical subgates and tangible outputs, do not misrepresent official acceptance.

New optional visual review (not functional demo acceptance): `Python/tools/review_fictional_demo_native.py --confirm-fictional-only --open-excel` uses four fixed previously accepted fictional artifacts (today/returned and tomorrow from the earlier roundtrip; restored-before-cover and applied-archive-after-new-08:30 cover from the later intraday scenario). These are two separate scenarios, not a single live file. The tool requires the existing fictional provenance, complete sheets and VBA package, refuses external refresh/embedding/macro-sheet resources, reads exact sources via existing identity transport, writes new isolated byte-exact copies and a README/SHA manifest, opens only the copies read-only in a dedicated Excel instance with macros and events disabled, enables sheet tabs for visual navigation, and closes without Save when operator presses Enter. It does not execute or re-test any scheduling stage, does not alter original files, does not enable Apply or demonstrate operational UI switching. Local 3 pure test groups passed; real PC viewing not yet performed. Executable f36cfd55895375351cb82aa3af844a337476d990. The command is a visual preview, not a request to repeat another accepted diagnostic; retain all evidence.


**CI verification:** visual review code `f36cfd55895375351cb82aa3af844a337476d990` run 50608352781 SUCCESS (all five jobs, including complete Windows/Linux regression). Native visual preview command ready. No operational acceptance; copies generated only on operator PC.


## 20/12/2026 — Ρητή αλλαγή προτεραιότητας χρήστη: **λειτουργικό, εξελισσόμενο pilot, όχι οπτικό preview.** Ο χρήστης θέλει ένα ενιαίο επεξεργάσιμο workbook, αρχικά μικρό σύνολο πραγματικά λειτουργικών ενεργειών, με κάθε επόμενη ολοκληρωμένη λειτουργία να προστίθεται στο ίδιο workbook και να διατηρεί τα δεδομένα/προηγούμενες λειτουργίες. Η εμφάνιση/διαμοιρασμός έπεται. Δεν εκτελείται η προαιρετική οπτική προεπισκόπηση ως επόμενο βήμα. Ο επίσημος κατάλογος τελικής κλινικής αποδοχής παραμένει χωριστός, δεν επαναλαμβάνεται ο αριθμός σε κάθε ενημέρωση. Δεν καταργούνται οι υφιστάμενες δικλείδες Apply, Grouped Save, Restore και ημερήσιου κλεισίματος.

Release 01 source `9a4f9bb7471e62ed3aa9f46e6817c211fa1a6dc0`: `Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --exercise` creates a persistent fresh XLSM directly under ignored Excel/previews from the fixed accepted canonical `DIOMIL_SYNTHETIC_OPEN_DAY_20261219_200206_032/fictional-application.xlsm` (before open-day/transaction fixture initialization, no unfinished journal). Validates synthetic provenance, complete canonical app, existing exact approved patient write code, empty journal and two original appointments. In new copy only, restricts normal landing/registry controls to patient create/edit, MASTER/therapist navigation, Save & Exit; unready buttons hidden, not authentication. Existing edit form's post-save scheduling launch deferred until that release; existing update worker unchanged. Existing weekly-aware MASTER renderer installed and called after the legacy rebuild, before existing owner Save, for every patient; no new scheduling algorithm, no added Save. Macro-disabled native install/reopen, then operator opens editable copy via Excel normal security and works on two actual patient forms consecutively (create, then edit same identity); macro permissions remain user-controlled. Independent saved registry, native planner/MASTER, original appointment source, PT/OT clock/provider and unchanged journal checked after each. Retain the same pilot and manifest/receipt, never recreate or replace it for a later feature. Pilot is fictional and single-operator only; no real records, no operational authorization, daily Apply/grouped/replacement/close remain locked. Four local pure groups GREEN, exact-source CI/native interactive checks pending. Two writes not declared functional until actual user roundtrip passes. If any stop, preserve and repair the same file or separately prepared version without discarding user edits. Full incremental release contract in DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md.


**CI verification:** R01 code `9a4f9bb7471e62ed3aa9f46e6817c211fa1a6dc0` run 50609599222 SUCCESS, 5/5 jobs including Windows/Linux complete regression; local actual canonical VBA generator/patch contract also GREEN. Native editable pilot exercise ready. No UI write acceptance yet; the active workbook is created on the operator PC only.


## 20/12/2026 — R01 installation stop and exact approved new-patient form repair. Operator traceback stopped at native frmNewPatient cmdSave_Click source equivalence before install_pilot_surface mutated any component or saved the copied workbook; original business evidence preserved, no Apply/acceptance. Actual mismatching source not yet available; do not assume semantic or cosmetic difference. New R01 code `525ceb20ab7d533fa43ff16f31183f0e3b635d59` verifies unaffected exact patient bridge/edit and closed journal gate, requires the complete known form-control designer inventory, preserves old full form source and approved code/digests in exclusive local evidence JSON, intentionally reinstalls only the approved new-patient form code (canonical base + approved in-session Save handler), validates whole form readback with case/line-margin formatting tolerance only, and independently checks the fully installed pilot before/after Save. No unknown prior handler is executed or accepted. `--resume-uninstalled` selects only byte-identical uninstalled R01 copy with no manifest; if command was pasted twice chooses one exact copy and leaves all others intact, preserves an exact backup before modifying the selected same file. Refuses any changed/user-edited/accepted file. No rebuild or prior accepted stage repeat. Six local tests GREEN. Next native exercise: `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --resume-uninstalled --exercise`. Still no clinical use/production Apply and no functional acceptance until actual create/edit UI readback. Operator rejected empty visual preview; no more visual preview tasks; prioritize this editable pilot.


**R01 toolbar safety follow-up:** executable `ffe190d3d06960a21a7a08715e056fa6927f3646` explicitly qualifies every released MASTER/therapist button with the exact current fictional pilot workbook name and verifies the visible action inventory before and after the Save. Unreleased actions remain hidden. Prevents copied button bindings from targeting the immutable original or another open workbook. Seven local tests GREEN. No functional UI acceptance until PC exercise; same resumed file, no new seed.


**CI verification:** exact R01 repair executable `ffe190d3d06960a21a7a08715e056fa6927f3646` run 50679516821 SUCCESS, 5/5 jobs including full Windows/Linux regression. PC resume of untouched previous copy ready. No UI write acceptance or production Apply.


> 20/12/2026 — R01 installed pilot `DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`: user reported APPROVED_NEW_PATIENT_FORM_REINSTALLED=GREEN and FUNCTIONAL_PILOT_INSTALL_AND_NATIVE_REOPEN=GREEN; actual Excel form displayed and saved a second patient. Registry check reached field comparison, hence exactly two distinct identities and unchanged original registry record passed; new record's exact field mismatch remains UNKNOWN. User observed ΦΘ/ΕΘ programme; not yet independent projection acceptance. Synthetic SETTINGS seed contains one room A01 and one status παρών, explaining limited dropdown options; expand fixture in later incremental release without replacing this pilot. Do NOT repeat registration/installation, delete files, or waive mismatch. Code `54223812e0283d8e061b07a6c492e67cebd4333d`: resume on exact installed filename with `--confirm-fictional-only --resume-exercise DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`; prints exact REGISTRY_FIELD_MISMATCH with ASCII escapes, stops before native open/write on mismatch, otherwise independently verifies first save and preserves pre-edit bytes, then opens same pilot for edit. Eight local targeted tests passed; native continuation and full pilot acceptance pending. All production Apply, grouped programme save, replacement and close-day remain blocked. Preserve prior evidence and source. No change to operational acceptance.


> 20/12/2026 — R01, μεταγενέστερη συμπλήρωση ΑΜ. Ο χρήστης επιβεβαίωσε ότι άφησε τον προαιρετικό ΑΜ Νοσοκομείου κενό. Η Python διάβασε hospital_mrn=None και τα υπόλοιπα πεδία συμφώνησαν. Η διακοπή οφείλεται στην απαίτηση του αρχικού σεναρίου για ήδη συμπληρωμένο ΑΜ. Η εγκατάσταση και η καταχώριση δεν επαναλαμβάνονται. Συνέχεια με `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --resume-exercise DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm --mrn-on-edit`. Κώδικας `913864dbc36dd4555c78278be72af940e70fb788`. Ελέγχει μοναδική στήλη και κενό κελί ΑΜ στο Excel, ταυτότητα, εβδομαδιαίο πρόγραμμα και MASTER από την πραγματική επικεφαλίδα. Κρατά αντίγραφο πριν την επεξεργασία. Στη φόρμα επεξεργασίας του DEMO PILOT 01 συμπληρώνουμε ΑΜ DEMO-PILOT-01 και όνομα DEMO PILOT 01 UPDATED. Η τελική επαλήθευση απαιτεί ακριβή ΑΜ και αμετάβλητο Patient ID. Πέρασαν 11 τοπικές δοκιμές και 3 προσομοιώσεις συνέχισης. Αναμένεται το αποτέλεσμα του πραγματικού Excel για την επεξεργασία. Η δοκιμή αυτή δεν τεκμηριώνει εισαγωγή ΑΜ κατά την αρχική εγγραφή. Οι περιορισμοί παραγωγής παραμένουν σε ισχύ.


> R01 ολοκληρώθηκε στο Excel του χρήστη. Το `DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm` επέστρεψε `PATIENT_EDIT_NATIVE_READBACK=GREEN`, `DEFERRED_MRN_NATIVE_READBACK=GREEN`, `FUNCTIONAL_PILOT_FIRST_TWO_WRITES=GREEN` και `ORIGINAL_BUILD_UNCHANGED=YES`. Ο ΑΜ συμπληρώθηκε στην επεξεργασία. Διατηρούμε το R01 και το αποδεικτικό του. Επόμενο βήμα R02 με `python Python/tools/start_fictional_program_pilot.py --confirm-fictional-only --from-r01 DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`. Η αναβάθμιση συνεχίζει σε ένα επεξεργάσιμο αντίγραφο με τους ίδιους ασθενείς. Η δοκιμή καλύπτει τοποθέτηση ΦΘ, αλλαγή ώρας με διατήρηση του AssignmentID και προσθήκη Εργοθεραπείας. Αναμένεται έλεγχος του R02 σε Excel από τον χρήστη. Δεν επαναλαμβάνουμε την εγγραφή ή το στήσιμο R01. Παραμένουν κλειστά Grouped Save, ημερήσια εφαρμογή, αναπληρώσεις και κλείσιμο ημέρας. Μόνο εικονικά δεδομένα. Οδηγίες στο DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md. Κώδικας R02 `d688af597a403139170f94ad79d2fd1efc51c15f`, GitHub Actions `50682661755` με επιτυχία σε Windows και Ubuntu. Η δοκιμή με το Excel των Windows παραμένει χωριστή.


> **23/12/2026 · R04 · Ημερήσιο μόνο για την ομάδα ΦΘ** Ημερήσιες στήλες για φυσικοθεραπευτές και φοιτητές ΦΘ. Οι άλλες ειδικότητες παραμένουν στο MASTER και δεσμεύουν ώρες του ασθενή για τον έλεγχο συγκρούσεων. Ενεργός φοιτητής με πράσινο όνομα, μετά τη λήξη ουδέτερη αριθμημένη θέση με διατήρηση ιστορικού. Η πρώτη R04 `DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm` άνοιξε και αποθηκεύτηκε με μικτό πίνακα. Το `R04_SAVED_STEPS=1` τεκμηριώνει ένα βήμα που ταίριαξε στη σειρά, όχι τον αριθμό όλων των προβολών. Διατηρούμε το αρχείο για ανάγνωση με `--inspect-r04`. Η διορθωμένη R04 δημιουργείται από την αποδεκτή R03 `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Οδηγίες στο `DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md`. Μία συνεδρία Excel με Ημερήσιο πρόγραμμα → Έλεγχος εβδομάδας → MASTER → Save & Exit. Αναμένονται 2, 2, 2, 0, 2 συνεδρίες ΦΘ. Κώδικας `c58a0f10a321347e79cd990b1cc67c06f1ff6c3f`, 71 τοπικές δοκιμές και πέντε επιτυχείς έλεγχοι GitHub Actions `51288606753`. Εκκρεμεί `R04_EXERCISE_ACCEPTED=YES` στο Excel των Windows. Χωρίς παραγωγικό Apply ή ενεργοποίηση αναπληρώσεων.
