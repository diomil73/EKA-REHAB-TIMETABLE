> **25/12/2026 — R04C αποδεκτή στο εικονικό pilot (8/8).** Σύμφωνα με την τοπική έξοδο PowerShell, κρατάμε το `DIOMIL_FUNCTIONAL_PILOT_856371116bce.xlsm` και όλα τα αποδεικτικά του. R04B `d232e4263961` ανέπαφη. Διακομιδή 23/11 και αναβολή μίας ΦΘ 24/11, ανεξάρτητες επαναφορές και προσομοίωση μετάβασης στην Τρίτη. Χωρίς Apply ή αποδοχή παραγωγής. Συνέχεια από R04C χωρίς επανάληψη, με διάκριση επαναφοράς κελιού και γραμμής και διαχείριση απουσίας ΦΘ.

> **25/12/2026 — R04B (PT_MOVE_2) αποδεκτή στο εικονικό pilot.** Σύμφωνα με την έξοδο PowerShell του χειριστή, διατηρούμε το `DIOMIL_FUNCTIONAL_PILOT_d232e4263961.xlsm` και τα αποδεικτικά του. Επιτυχία 4/4 μετά το άνοιγμα, A5=10:45 και A6=11:30, αποδεκτή R04 `cabacc5574e7` ανέπαφη. Χωρίς εφαρμογή ή αποδοχή παραγωγής. Επόμενο θέμα οι απουσίες, χωρίς επανάληψη R01–R04B.

> **25/12/2026 — R04 (PT_TEAM_1) αποδεκτή στο εξελισσόμενο ΕΙΚΟΝΙΚΟ pilot · νεότερο σημείο συνέχειας.** Βάση: `DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm`, release 4, parent `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Ο χειριστής ανέφερε από το PowerShell ότι το υπάρχον `-exercise-accepted.json` συμφωνεί με το manifest και το SHA-256 του αποθηκευμένου XLSM, με πέντε βήματα (23/11 TODAY → 24/11 TOMORROW → 24/11 REFRESH → 25/11 WED → 23/11 TODAY), DatedViews/Refresh/EmptyDay/ReturnToday/FictionalOnly=True, ProductionAcceptance=False. Το source receipt γράφεται μετά από verify_saved/verify_events. Η καταγραφή συμφιλιώνει το αναφερθέν τοπικό αποδεικτικό, όχι νέα native εκτέλεση ή ανεξάρτητη ανάγνωση των τοπικών αρχείων από το GitHub. Το `--inspect-r04` αφορά το παλαιό μικτό R04, όχι το διορθωμένο PT_TEAM_1· δεν επαναλαμβάνουμε τις R01–R04, δεν παρακάμπτουμε τους ελέγχους και διατηρούμε και τις δύο εκδόσεις, τα manifest/receipts και όλα τα traces. Δείτε την πλήρη έκθεση και τα όρια στο [DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md](DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md), ενότητα 25/12. **Επόμενο στάδιο (προτεινόμενη ονομασία R04B):** χρονολογημένη αλλαγή συγκεκριμένης ημέρας χωρίς αλλοίωση του εβδομαδιαίου προγράμματος, απουσίες/ακυρώσεις ασθενών, απουσία/επιστροφή ΦΘ, με επαλήθευση όλων των ειδικοτήτων στο date-effective MASTER. Μετά R05, ελεγχόμενες προτάσεις/αποφάσεις αναπληρώσεων, εξιτήρια, κλείσιμο ημέρας και στατιστικά. Δεν υλοποιήθηκε ακόμη R04B/R05. Apply/Grouped Save/production gates παραμένουν κλειστά, 8/72 κλινικής/πλήρους αποδοχής αμετάβλητο. Η παλαιότερη ένδειξη «εκκρεμεί R04» παρακάτω είναι ιστορική.

> **23/12/2026 · R04 · Ημερήσιο μόνο για την ομάδα ΦΘ** Ημερήσιες στήλες για φυσικοθεραπευτές και φοιτητές ΦΘ. Οι άλλες ειδικότητες παραμένουν στο MASTER και δεσμεύουν ώρες του ασθενή για τον έλεγχο συγκρούσεων. Ενεργός φοιτητής με πράσινο όνομα, μετά τη λήξη ουδέτερη αριθμημένη θέση με διατήρηση ιστορικού. Η πρώτη R04 `DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm` άνοιξε και αποθηκεύτηκε με μικτό πίνακα. Το `R04_SAVED_STEPS=1` τεκμηριώνει ένα βήμα που ταίριαξε στη σειρά, όχι τον αριθμό όλων των προβολών. Διατηρούμε το αρχείο για ανάγνωση με `--inspect-r04`. Η διορθωμένη R04 δημιουργείται από την αποδεκτή R03 `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Οδηγίες στο `DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md`. Μία συνεδρία Excel με Ημερήσιο πρόγραμμα → Έλεγχος εβδομάδας → MASTER → Save & Exit. Αναμένονται 2, 2, 2, 0, 2 συνεδρίες ΦΘ. Κώδικας `c58a0f10a321347e79cd990b1cc67c06f1ff6c3f`, 71 τοπικές δοκιμές και πέντε επιτυχείς έλεγχοι GitHub Actions `51288606753`. Εκκρεμεί `R04_EXERCISE_ACCEPTED=YES` στο Excel των Windows. Χωρίς παραγωγικό Apply ή ενεργοποίηση αναπληρώσεων.

> R01 ολοκληρώθηκε στο Excel του χρήστη. Το `DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm` επέστρεψε `PATIENT_EDIT_NATIVE_READBACK=GREEN`, `DEFERRED_MRN_NATIVE_READBACK=GREEN`, `FUNCTIONAL_PILOT_FIRST_TWO_WRITES=GREEN` και `ORIGINAL_BUILD_UNCHANGED=YES`. Ο ΑΜ συμπληρώθηκε στην επεξεργασία. Διατηρούμε το R01 και το αποδεικτικό του. Επόμενο βήμα R02 με `python Python/tools/start_fictional_program_pilot.py --confirm-fictional-only --from-r01 DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`. Η αναβάθμιση συνεχίζει σε ένα επεξεργάσιμο αντίγραφο με τους ίδιους ασθενείς. Η δοκιμή καλύπτει τοποθέτηση ΦΘ, αλλαγή ώρας με διατήρηση του AssignmentID και προσθήκη Εργοθεραπείας. Αναμένεται έλεγχος του R02 σε Excel από τον χρήστη. Δεν επαναλαμβάνουμε την εγγραφή ή το στήσιμο R01. Παραμένουν κλειστά Grouped Save, ημερήσια εφαρμογή, αναπληρώσεις και κλείσιμο ημέρας. Μόνο εικονικά δεδομένα. Οδηγίες στο DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md. Κώδικας R02 `d688af597a403139170f94ad79d2fd1efc51c15f`, GitHub Actions `50682661755` με επιτυχία σε Windows και Ubuntu. Η δοκιμή με το Excel των Windows παραμένει χωριστή.

> 20/12/2026 — R01, μεταγενέστερη συμπλήρωση ΑΜ. Ο χρήστης επιβεβαίωσε ότι άφησε τον προαιρετικό ΑΜ Νοσοκομείου κενό. Η Python διάβασε hospital_mrn=None και τα υπόλοιπα πεδία συμφώνησαν. Η διακοπή οφείλεται στην απαίτηση του αρχικού σεναρίου για ήδη συμπληρωμένο ΑΜ. Η εγκατάσταση και η καταχώριση δεν επαναλαμβάνονται. Συνέχεια με `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --resume-exercise DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm --mrn-on-edit`. Κώδικας `913864dbc36dd4555c78278be72af940e70fb788`. Ελέγχει μοναδική στήλη και κενό κελί ΑΜ στο Excel, ταυτότητα, εβδομαδιαίο πρόγραμμα και MASTER από την πραγματική επικεφαλίδα. Κρατά αντίγραφο πριν την επεξεργασία. Στη φόρμα επεξεργασίας του DEMO PILOT 01 συμπληρώνουμε ΑΜ DEMO-PILOT-01 και όνομα DEMO PILOT 01 UPDATED. Η τελική επαλήθευση απαιτεί ακριβή ΑΜ και αμετάβλητο Patient ID. Πέρασαν 11 τοπικές δοκιμές και 3 προσομοιώσεις συνέχισης. Αναμένεται το αποτέλεσμα του πραγματικού Excel για την επεξεργασία. Η δοκιμή αυτή δεν τεκμηριώνει εισαγωγή ΑΜ κατά την αρχική εγγραφή. Οι περιορισμοί παραγωγής παραμένουν σε ισχύ.

> 20/12/2026 — R01 installed pilot `DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`: user reported APPROVED_NEW_PATIENT_FORM_REINSTALLED=GREEN and FUNCTIONAL_PILOT_INSTALL_AND_NATIVE_REOPEN=GREEN; actual Excel form displayed and saved a second patient. Registry check reached field comparison, hence exactly two distinct identities and unchanged original registry record passed; new record's exact field mismatch remains UNKNOWN. User observed ΦΘ/ΕΘ programme; not yet independent projection acceptance. Synthetic SETTINGS seed contains one room A01 and one status παρών, explaining limited dropdown options; expand fixture in later incremental release without replacing this pilot. Do NOT repeat registration/installation, delete files, or waive mismatch. Code `54223812e0283d8e061b07a6c492e67cebd4333d`: resume on exact installed filename with `--confirm-fictional-only --resume-exercise DIOMIL_FUNCTIONAL_PILOT_d117fcd063c7.xlsm`; prints exact REGISTRY_FIELD_MISMATCH with ASCII escapes, stops before native open/write on mismatch, otherwise independently verifies first save and preserves pre-edit bytes, then opens same pilot for edit. Eight local targeted tests passed; native continuation and full pilot acceptance pending. All production Apply, grouped programme save, replacement and close-day remain blocked. Preserve prior evidence and source. No change to operational acceptance.

> 20/12/2026 — R01 installation stop and exact approved new-patient form repair. Operator traceback stopped at native frmNewPatient cmdSave_Click source equivalence before install_pilot_surface mutated any component or saved the copied workbook; original business evidence preserved, no Apply/acceptance. Actual mismatching source not yet available; do not assume semantic or cosmetic difference. New R01 code `525ceb20ab7d533fa43ff16f31183f0e3b635d59` verifies unaffected exact patient bridge/edit and closed journal gate, requires the complete known form-control designer inventory, preserves old full form source and approved code/digests in exclusive local evidence JSON, intentionally reinstalls only the approved new-patient form code (canonical base + approved in-session Save handler), validates whole form readback with case/line-margin formatting tolerance only, and independently checks the fully installed pilot before/after Save. No unknown prior handler is executed or accepted. `--resume-uninstalled` selects only byte-identical uninstalled R01 copy with no manifest; if command was pasted twice chooses one exact copy and leaves all others intact, preserves an exact backup before modifying the selected same file. Refuses any changed/user-edited/accepted file. No rebuild or prior accepted stage repeat. Six local tests GREEN. Next native exercise: `python Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --resume-uninstalled --exercise`. Still no clinical use/production Apply and no functional acceptance until actual create/edit UI readback. Operator rejected empty visual preview; no more visual preview tasks; prioritize this editable pilot.

> 20/12/2026 — Ρητή αλλαγή προτεραιότητας χρήστη: **λειτουργικό, εξελισσόμενο pilot, όχι οπτικό preview.** Ο χρήστης θέλει ένα ενιαίο επεξεργάσιμο workbook, αρχικά μικρό σύνολο πραγματικά λειτουργικών ενεργειών, με κάθε επόμενη ολοκληρωμένη λειτουργία να προστίθεται στο ίδιο workbook και να διατηρεί τα δεδομένα/προηγούμενες λειτουργίες. Η εμφάνιση/διαμοιρασμός έπεται. Δεν εκτελείται η προαιρετική οπτική προεπισκόπηση ως επόμενο βήμα. Ο επίσημος κατάλογος τελικής κλινικής αποδοχής παραμένει χωριστός, δεν επαναλαμβάνεται ο αριθμός σε κάθε ενημέρωση. Δεν καταργούνται οι υφιστάμενες δικλείδες Apply, Grouped Save, Restore και ημερήσιου κλεισίματος.
>
> Release 01 source `9a4f9bb7471e62ed3aa9f46e6817c211fa1a6dc0`: `Python/tools/start_fictional_functional_pilot.py --confirm-fictional-only --exercise` creates a persistent fresh XLSM directly under ignored Excel/previews from the fixed accepted canonical `DIOMIL_SYNTHETIC_OPEN_DAY_20261219_200206_032/fictional-application.xlsm` (before open-day/transaction fixture initialization, no unfinished journal). Validates synthetic provenance, complete canonical app, existing exact approved patient write code, empty journal and two original appointments. In new copy only, restricts normal landing/registry controls to patient create/edit, MASTER/therapist navigation, Save & Exit; unready buttons hidden, not authentication. Existing edit form's post-save scheduling launch deferred until that release; existing update worker unchanged. Existing weekly-aware MASTER renderer installed and called after the legacy rebuild, before existing owner Save, for every patient; no new scheduling algorithm, no added Save. Macro-disabled native install/reopen, then operator opens editable copy via Excel normal security and works on two actual patient forms consecutively (create, then edit same identity); macro permissions remain user-controlled. Independent saved registry, native planner/MASTER, original appointment source, PT/OT clock/provider and unchanged journal checked after each. Retain the same pilot and manifest/receipt, never recreate or replace it for a later feature. Pilot is fictional and single-operator only; no real records, no operational authorization, daily Apply/grouped/replacement/close remain locked. Four local pure groups GREEN, exact-source CI/native interactive checks pending. Two writes not declared functional until actual user roundtrip passes. If any stop, preserve and repair the same file or separately prepared version without discarding user edits. Full incremental release contract in DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md.

> **20/12/2026 — Actual saved-phase handoff native GREEN; tangible fictional visual review.** Operator `DIOMIL_SYNTHETIC_PHASE_HANDOFF_d4e06a9a2f9a`, exit 0: ACTUAL_DURABLE_PREPARED_NATIVE, ACTUAL_PREPARED_FIRST_PHASE_REQUEST, NATIVE_INPUT_LEDGER_REPORT, ACTUAL_SAVED_REQUEST_REPORT_BOUND, HYPOTHETICAL_PREFIX_REFUSED, UNSIGNED_REPORT_NOT_OPERATIONAL, PREPARED_JOURNAL_UNCHANGED all GREEN. Original evidence unchanged, external signature request only, no test key, Save, positive phase, Apply, macros or operational acceptance. Exact earlier CI 50607550795 SUCCESS. Do not repeat this accepted test. The next actual lifecycle barrier is an independently administered verifier trust/actor and real single-owner durable integration; no fabricated key or phase allowed. Do not silently relax the documented gate or scheduling rules. The operator is understandably frustrated with repeated unchanged acceptance-count announcements: report newly closed technical subgates and tangible outputs, do not misrepresent official acceptance.
>
> New optional visual review (not functional demo acceptance): `Python/tools/review_fictional_demo_native.py --confirm-fictional-only --open-excel` uses four fixed previously accepted fictional artifacts (today/returned and tomorrow from the earlier roundtrip; restored-before-cover and applied-archive-after-new-08:30 cover from the later intraday scenario). These are two separate scenarios, not a single live file. The tool requires the existing fictional provenance, complete sheets and VBA package, refuses external refresh/embedding/macro-sheet resources, reads exact sources via existing identity transport, writes new isolated byte-exact copies and a README/SHA manifest, opens only the copies read-only in a dedicated Excel instance with macros and events disabled, enables sheet tabs for visual navigation, and closes without Save when operator presses Enter. It does not execute or re-test any scheduling stage, does not alter original files, does not enable Apply or demonstrate operational UI switching. Local 3 pure test groups passed; real PC viewing not yet performed. Executable f36cfd55895375351cb82aa3af844a337476d990. The command is a visual preview, not a request to repeat another accepted diagnostic; retain all evidence.

# DIOMIL — Σταθερό μητρώο δοκιμασιών αποδοχής μέχρι το πραγματικό λειτουργικό demo
**Evidence reconciliation checkpoint:** 2026-12-06, **8/72 PASSED** (historical and newly recorded scoped evidence), **64/72 not yet PASSED**. The first actionable numbered gate remains **D01.1 (part 01/18, test 1/4)**, IN PROGRESS: the MASTER clear range is schema-bounded; scoped native ownership/persistence checks for DAILY_STATISTICS and THERAPIST_DAILY are GREEN; complete five-sheet ownership, schema-path reconciliation, and focused MASTER/backend verification remain open. This does not claim that 66 untouched pytest scripts remain, and it does not authorize Restore or Grouped Save.\n\n**Καταγραφή:** 2026-12-06. **Branch:** `work/afternoon-medical-scope-20261115`. **Κατάσταση:** αριθμημένο μητρώο v1, αντιστοίχιση τεκμηρίων 8/72. Δεν αποτελεί υπόσχεση ημερομηνίας.

## Κανόνας αρίθμησης και στόχος
**18 μέρη × 4 διακριτά κριτήρια αποδοχής = 72 αριθμημένες δοκιμασίες (D01.1–D18.4).** Ο αριθμός είναι **σχεδιασμένος σταθερός κατάλογος επιχειρησιακής αποδοχής**, όχι 72 εκτελέσεις pytest ούτε μετρημένο πλήθος αναγκαίων προσπαθειών.

Ο κατάλογος αντιστοιχεί στο **ιδιωτικό, εγκεκριμένο, λειτουργικό demo με πραγματικά τρέχοντα δεδομένα** όπως ζητεί το `REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md`. Το τεχνικό synthetic demo είναι διαφορετικό ορόσημο και δεν δίνει αυτόματα τελική αποδοχή. Απογευματινό και πρόοδος ασθενών περιλαμβάνονται επειδή καταγράφονται ως απαιτήσεις, αλλά προϋποθέτουν ξεχωριστή συμφωνία για την πραγματική μορφή/UI. Στάθμιση/απόφαση για MVP υποσύνολο μόνο με ρητή αλλαγή έκδοσης καταλόγου.

**Προσοχή στις παλιές αποδείξεις:** Ιστορικά GREEN native και χιλιάδες Python tests παραμένουν έγκυρα **στο δικό τους ακριβές scope** και δεν επαναλαμβάνονται. Κατά την πρώτη τεκμηριωμένη συμφιλίωση **8 από τις 72 θέσεις** καλύπτονται από παλαιότερο, ακριβώς οριοθετημένο native evidence· **66 δεν έχουν περάσει ακόμη στο μητρώο**. Τα προγενέστερα άλλα GREEN παραμένουν έγκυρα στο επιμέρους scope τους, χωρίς να πιστώνονται αυτομάτως στο σύνολο.

## Σταθερή απογραφή μερών
| Μέρος | Λειτουργία | Δοκιμασίες | Επίσημα αποδεκτές στο μητρώο | Κατάσταση |
|---|---|---:|---:|---|
| 01 | Restore: όρια φύλλων | 4 | 2/4 | ΜΕΡΙΚΩΣ ΑΠΟΔΕΚΤΟ · D01.1 IN PROGRESS |
| 02 | Restore: πλήρης ανάκτηση | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 03 | Εβδομαδιαίες συγκρούσεις | 4 | 1/4 | ΜΕΡΙΚΩΣ ΑΠΟΔΕΚΤΟ |
| 04 | Εγκρίσεις κοινών συνεδριών | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 05 | Grouped Save συναλλαγή | 4 | 1/4 | ΜΕΡΙΚΩΣ ΑΠΟΔΕΚΤΟ |
| 06 | Grouped Save φόρμα | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 07 | PIN και sessions | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 08 | Trusted service και ταυτότητα | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 09 | Ορατότητα / κλείδωμα / εξουσιοδότηση | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 10 | Daily input εφαρμογή | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 11 | Αναπληρώσεις | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 12 | Κλείσιμο ημέρας / ιστορικό | 4 | 2/4 | ΜΕΡΙΚΩΣ ΑΠΟΔΕΚΤΟ |
| 13 | Μητρώα | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 14 | Εξωτερικοί και απογευματινό | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 15 | Patient stats και πρόοδος | 4 | 1/4 | ΜΕΡΙΚΩΣ ΑΠΟΔΕΚΤΟ |
| 16 | Therapist stats / διοίκηση | 4 | 1/4 | ΜΕΡΙΚΩΣ ΑΠΟΔΕΚΤΟ |
| 17 | Ιδιωτική εισαγωγή πραγματικών δεδομένων | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |
| 18 | Τελική λειτουργική αξιολόγηση demo | 4 | 0/4 | ΕΚΚΡΕΜΕΙ |

## Αναλυτικές 72 δοκιμασίες
`S` = μικρό καθημερινό παράθυρο 10–20 λεπτών· `M` = μεσαίο παράθυρο 20–45 λεπτών· `L` = σύνθετο παράθυρο 45–90 λεπτών **χρόνου συμμετοχής χρήστη**. Είναι **μπλοκ προγραμματισμού**, όχι εκτίμηση διάρκειας ή εγγύηση ολοκλήρωσης, και μπορεί να σπάσουν σε πολλαπλές συνεδρίες. Ο χρόνος μηχανής δεν ισούται με χρόνο επίλυσης.

| Test ID | Αμετάβλητο κριτήριο PASS | Παράθυρο | Αποδοχή |
|---|---|:---:|---|
| D01.1 | Επιτρεπόμενες περιοχές και τύποι για 5 φύλλα | S | IN PROGRESS (MASTER schema-bounded change; DAILY_STATISTICS and THERAPIST_DAILY scoped native ownership GREEN; full five-sheet closure pending) |
| D01.2 | Δυναμικά trailing όρια και αρνητικές περιοχές | M | PENDING |
| D01.3 | Native merged/protected/formula/shape δοκιμή | M | PASSED (synthetic native primitive scope) |
| D01.4 | Μη εξουσιοδοτημένο clear δεν αλλάζει workbook | L | PASSED (synthetic native persistence scope) |
| D02.1 | Preview→commit και ακριβής readback | S | PENDING |
| D02.2 | Αποτυχία ενδιάμεσης αντιγραφής και rollback | M | PENDING |
| D02.3 | Save failure/διακοπή και snapshot recovery | M | PENDING |
| D02.4 | Missing sheet/άκυρο fact πριν από Save | L | PENDING |
| D03.1 | Ενιαία effective weekly-over-legacy κατάσταση | S | PENDING |
| D03.2 | ΦΘ και επώνυμο Ρομπότ δεσμεύουν πόρο | M | PENDING |
| D03.3 | Αρνητικές επικαλύψεις ημερών/ωρών/διάρκειας | M | PENDING |
| D03.4 | Θετικές πολυομαδικές και ΕΦΑ επαναλήψεις | L | PASSED (historical scoped evidence) |
| D04.1 | Θετική ακριβής έγκριση με πλήρες membership | S | PENDING |
| D04.2 | Stale/λάθος/διπλά μέλη απορρίπτονται | M | PENDING |
| D04.3 | Επικαλυπτόμενες μη όμοιες ώρες απορρίπτονται | M | PENDING |
| D04.4 | Epoch/provenance/revocation απορρίπτουν παλιές εγκρίσεις | L | PENDING |
| D05.1 | PATIENT_PLANNER+WEEKLY+MASTER ατομικό write | S | PENDING |
| D05.2 | CLEAR-only και κενό πρόγραμμα με ρητή πολιτική | M | PENDING |
| D05.3 | Renderer exception rollback όλων των φύλλων | M | PASSED (historical scoped evidence) |
| D05.4 | Save/Close/Reopen και αποτυχία Save ασφαλή | L | PENDING |
| D06.1 | Πολλαπλές εβδομαδιαίες ομάδες UI σωστές | S | PENDING |
| D06.2 | Save μόνο σε έγκυρο draft και wired worker | M | PENDING |
| D06.3 | Direct forged/stale macro payload απορρίπτεται | M | PENDING |
| D06.4 | Πλήρης native UserForm click→disk→Master | L | PENDING |
| D07.1 | Shared specialty και ξεχωριστά observer/admin/super PIN | S | PENDING |
| D07.2 | Αλλαγή PIN και Superuser recovery μόνο στη φόρμα | M | PENDING |
| D07.3 | Lockout, timeout, role-switch απορρίπτουν | M | PENDING |
| D07.4 | Audit χωρίς PIN και χωρίς ψευδή staff attribution | L | PENDING |
| D08.1 | Εγκεκριμένο service/identity/deployment μοντέλο | S | PENDING |
| D08.2 | Service-side επαλήθευση κάθε write | M | PENDING |
| D08.3 | Outage/replay/copy/stale epoch fail closed | M | PENDING |
| D08.4 | ACL/κρυπτογράφηση/backup και recovery | L | PENDING |
| D09.1 | Ιστορικές εντολές cell locking συμφωνημένες | S | PENDING |
| D09.2 | Κάθε role ακριβή write scopes και εκτύπωση Master | M | PENDING |
| D09.3 | Physio/Admin Observer/Superuser ακριβής ορατότητα | M | PENDING |
| D09.4 | Direct VBA/COM/worksheet/report bypass κλείνει | L | PENDING |
| D10.1 | Απουσία ασθενούς/ακύρωση σωστά | S | PENDING |
| D10.2 | Απουσία θεραπευτή/ικανότητα θεραπείας σωστά | M | PENDING |
| D10.3 | Daily projections και statistics συμφωνούν | M | PENDING |
| D10.4 | Journal receipt/atomic apply και failure recovery | L | PENDING |
| D11.1 | Auto/manual σωστή διαθεσιμότητα/καταλληλότητα | S | PENDING |
| D11.2 | Duplicate/λάθος ημέρα/πάροχος απορρίπτονται | M | PENDING |
| D11.3 | Undo/active facts/projections readback | M | PENDING |
| D11.4 | Fault injection χωρίς orphan facts | L | PENDING |
| D12.1 | Οριστικοποίηση χωρίς duplicate facts | S | PENDING |
| D12.2 | Amendment version chain immutable | M | PASSED (historical scoped evidence) |
| D12.3 | Patient/therapist history readback | M | PASSED (historical scoped evidence) |
| D12.4 | Ιστορικό και stats μετά failure recovery | L | PENDING |
| D13.1 | Patient registration/edit identity/clinical fields | S | PENDING |
| D13.2 | Εισαγωγή/εξιτήριο διατηρεί history | M | PENDING |
| D13.3 | Therapist/student registries ακριβή | M | PENDING |
| D13.4 | Reopen/duplicate/unauthorized edit rejection | L | PENDING |
| D14.1 | Εγκεκριμένος ανεξάρτητος outpatient source | S | PENDING |
| D14.2 | Outpatient create/edit ημερών/ωρών | M | PENDING |
| D14.3 | Απογευματινοί ως επιλεγμένοι πρωινοί με ημέρες | M | PENDING |
| D14.4 | Afternoon/deferral native UI, save και conflicts | L | PENDING |
| D15.1 | Ιστορικές finalized patient μετρήσεις | S | PENDING |
| D15.2 | Native patient report/chart/navigation | M | PASSED (historical scoped evidence) |
| D15.3 | 15ήμερη πρόοδος schema και milestones | M | PENDING |
| D15.4 | Admin Observer πρόοδος χωρίς stats leakage | L | PENDING |
| D16.1 | Therapist history όλων των περιόδων | S | PASSED (historical scoped evidence) |
| D16.2 | Attendance metrics πραγματική πηγή ή unavailable | M | PENDING |
| D16.3 | Management export privacy/readback/visual | M | PENDING |
| D16.4 | Stats macro denied σε μη Superuser | L | PENDING |
| D17.1 | Εγκεκριμένο fresh manual/review/shell/clinical approval | S | PENDING |
| D17.2 | Patient IDs, θάλαμοι, γιατροί, therapist/provider parity | M | PENDING |
| D17.3 | Outpatients και F/U/V χωρίς σιωπηρές απώλειες | M | PENDING |
| D17.4 | Νέο ιδιωτικό XLSM, immutable source hashes | L | PENDING |
| D18.1 | ΔΕ-ΠΑ πλήρης οπτική συμφωνία με χειροκίνητο | S | PENDING |
| D18.2 | Operator admission/absence/replacement/save/restore | M | PENDING |
| D18.3 | Κλείσιμο/άνοιγμα, roles, buttons, printing, macros | M | PENDING |
| D18.4 | Τελική sign-off ιδιωτικού demo με blocker log | L | PENDING |

## Κλειδωμένες αποδοχές και scoped native evidence (7/72)

- **D03.4 PASSED:** Stage 8 seven-case native synthetic: MULTI and EFA_REPEAT, `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md` §Stage 8 (2026-12-02). Δεν απαιτείται επανεκτέλεση του frozen evidence· κάθε αποδοχή περιορίζεται στο ιστορικά δοκιμασμένο scope.
- **D05.3 PASSED:** Stage 7 synthetic renderer-failure handler and baseline readback of all three snapshots, same checkpoint §Stage 7 (2026-12-02). Δεν απαιτείται επανεκτέλεση του frozen evidence· κάθε αποδοχή περιορίζεται στο ιστορικά δοκιμασμένο scope.
- **D12.2 PASSED:** H3 native v1→v2 final-day amendment and persisted version readback, `INTEGRATED_TEST_BASELINE_MATRIX_20261115.md` §1 (H3). Δεν απαιτείται επανεκτέλεση του frozen evidence· κάθε αποδοχή περιορίζεται στο ιστορικά δοκιμασμένο scope.
- **D12.3 PASSED:** H5 version-aware native patient-session readback + H4 therapist history, integrated baseline §1 (H4/H5). Δεν απαιτείται επανεκτέλεση του frozen evidence· κάθε αποδοχή περιορίζεται στο ιστορικά δοκιμασμένο scope.
- **D15.2 PASSED:** H7/H8 native accepted patient report/navigation/chart scope, integrated baseline §1 (H7/H8). Δεν απαιτείται επανεκτέλεση του frozen evidence· κάθε αποδοχή περιορίζεται στο ιστορικά δοκιμασμένο scope.
- **D16.1 PASSED:** H4 native daily/weekly/monthly/overall therapist history report, integrated baseline §1 (H4). Δεν απαιτείται επανεκτέλεση του frozen evidence· κάθε αποδοχή περιορίζεται στο ιστορικά δοκιμασμένο scope.

**Ανοιχτά όρια:** Το D01.1 παραμένει IN_PROGRESS και το D01.2 PENDING: έχουν πλέον GREEN scoped native ownership proofs για DAILY_STATISTICS και THERAPIST_DAILY, αλλά δεν έχουν αποδειχθεί οι νόμιμες επιτρεπόμενες περιοχές/τύποι και τα δυναμικά trailing όρια και για τα πέντε φύλλα. D01.3 και D01.4 είναι PASSED μόνο στα αντίστοιχα synthetic native primitive scopes, όχι ως αποδοχή του πλήρους VBA Restore. D05.3 αφορά μόνο rollback πριν το Save, όχι D05.4 crash durability. H8 UI αποδοχή δεν δίνει D15.3 (15ήμερη πρόοδος). H4 history δεν δίνει D16.2 (πραγματικά dated attendance/absence). Τα υπόλοιπα 66 IDs είναι PENDING, όχι `FAILED`.

## Διαδικασία μέτρησης
1. Για κάθε θέση: ID, `PENDING/IN_PROGRESS/BLOCKED/PASSED`, κύρια υπεύθυνη διαδρομή, commit SHA, απαραίτητο αποτέλεσμα, ημερομηνία, λεπτά πραγματικής προσωπικής συμμετοχής, και σύνδεση προς αποδεικτικό χωρίς στοιχεία ασθενών.
2. Μία αποτυχημένη προσπάθεια **δεν αυξάνει** το 72 ούτε τον αριθμό ολοκληρωμένων κριτηρίων. Καταγράφεται ως attempt μέσα στο ίδιο ID. Επιτυχές, αντιστοιχισμένο ιστορικό proof μπορεί να καλύψει ένα ID χωρίς ξανάτρεγμα. Αν αλλάξει υλοποίηση σχετική με το ID, η αποδοχή επανεξετάζεται.
3. Πρόοδος δύο επιπέδων: `Μέρος 05/18, δοκιμασία 02/04, συνολικό κριτήριο 18/72` (το παρόν παράδειγμα είναι **μορφή**, όχι πραγματική πρόοδος) και επιπλέον `Χ/PASSED, Ψ/BLOCKED, Ω/PENDING`.
4. Για προγραμματισμό ημερών: μετράμε `planned user minutes` ανά θέση και πραγματικά `spent user minutes` ανά attempt. Χρησιμοποιούμε τα πραγματικά ιστορικά λεπτά ανά S/M/L για να βελτιώνουμε **διαθέσιμο ημερήσιο μπλοκ**, χωρίς αυθαίρετη πρόβλεψη τελικής ημερομηνίας. Ένα καθημερινό μπλοκ 30–60 λεπτών είναι δυνατό σημείο εκκίνησης, όχι υποχρέωση.
5. Κάθε νέα συνομιλία ξεκινά από **το πρώτο ID με PENDING/BLOCKED, του οποίου οι εξαρτήσεις έχουν κλείσει**. Δεν επαναλαμβάνεται GREEN gate χωρίς σχετική αλλαγή. Δεν ξεκλειδώνονται απαγορευμένες ενέργειες μόνο για να συμπληρωθεί η αρίθμηση.
6. Αλλαγή συνολικού scope: νέα έκδοση `DEMO_ACCEPTANCE_TRACKER_v2` με ρητή αιτιολόγηση και αναπροσαρμογή παρονομαστή. Ο παρονομαστής **παραμένει 72** για την τρέχουσα v1.

## Πραγματικές εκκρεμότητες/αποδεικτικά που ήδη ξέρουμε
- Restore: native trailing-cell `Range.Copy` risk reproduced; candidate bounded `ClearContents` GREEN σε fictional five-sheet experiments, συμπεριλαμβανομένου default Protect/Unprotect, αλλά **όχι πλήρες Restore acceptance**. Pure geometry `13 passed / exit 0` στο operator PC. Τα μέρη 01/02 **δεν είναι PASSED**.
- Grouped patient Save: Stage 7 rollback-only και Stage 8 επτά μη-rollback synthetic cases GREEN, χωρίς operational UserForm integration· **μην επαναλάβετε** αυτά τα native cases χωρίς αλλαγή.
- Role policy: pure allow/deny registry CI GREEN ιστορικά, **δεν** είναι λειτουργικό PIN, trusted service ή sheet protection.
- Real-data demo: απαιτούνται ιδιωτικά εγκεκριμένα τρέχοντα δεδομένα και εβδομαδιαία συμφωνία 1:1· synthetic τεστ δεν αποδεικνύουν αυτό το ορόσημο.
- Gate 2 / Apply / Restore, Grouped Save και αντικαταστάσεις παραμένουν μη εξουσιοδοτημένες/ανενεργές μέχρι τα ανεξάρτητα safety gates τους.

## Πρώτη ενέργεια διαχείρισης
**Πριν την επόμενη native δοκιμή:** συμφιλίωση των `D01.1–D18.4` με `INTEGRATED_TEST_BASELINE_MATRIX_20261115.md`, `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`, `CURRENT_HANDOFF.md` και τα νεότερα operator αποτελέσματα. Αποδέξου μόνο πλήρως καλυπτόμενα κριτήρια, χωρίς over-claim. Έτσι προκύπτει το **πραγματικό Χ που απομένει**. Δείξε κάθε επόμενο βήμα `Μέρος n/18 · δοκιμασία m/4 · ID Dnn.m · Χ/72 accepted`.

- **D01.3 PASSED (synthetic native primitive scope, 2026-12-06):** `Python/tools/diagnose_restore_merged_protected_copy_native.py` executed on operator PC; `MERGED_PROTECTED_COPY_SYNTHETIC_RESULT=GREEN`, exit 0, Save/Close/Reopen. JSON confirms all 11 assertions true on each of the five sheets: protected clear rejected, unchanged after rejection, merged area preserved, formula/number format/color/shape preserved, protection restored, and merged/formula/protection persisted after reopen. Output: `Excel/previews/DIOMIL_MERGED_PROTECTED_SYNTH_20261206_161907_024`. Scope is fictional native Excel primitive only; no existing workbook opened, no VBA Restore/Apply invoked. This credits D01.3 only, not D01.1, D01.2, D01.4, D02, or operational Restore acceptance.

- **D01.4 PASSED (synthetic native persistence scope, 2026-12-06):** Operator-run `Python/tools/diagnose_restore_rejected_clear_persistence_native.py`; `REJECTED_CLEAR_PERSISTENCE_RESULT=GREEN`, exit 0, Save/Close/Reopen. JSON confirms on all five sheets: unauthorized clear rejected; complete before/after-attempt snapshots identical; and after-reopen snapshots identical, including title, formula, sentinel content, number format, color, shape names, protection and merged area. No protection removal, existing workbook, VBA, Restore or Apply. Credits D01.4 only; does not establish operational Restore acceptance.

- **D01.1 implementation checkpoint (2026-12-06):** `Python/tools/restore_daily_replacement_facts.py::_apply_master_projection` no longer clears fixed A:P. It now selects K for the 11-column schema or M for the 13-column schema, and clears only A:K/A:M respectively. This addresses the confirmed out-of-schema column clear risk in N:P. Regression coverage in `Tests/test_authoritative_bulk_daily_restore.py` now asserts the detected-schema bound and absence of fixed A:P clearing. Commits: `f59a4944c70c8e04357f601bf06d7e4525ed13a1`, `e96224e1da054924090145f889ff62e6eb62c090`. **Not yet executed locally/CI; D01.1 remains IN_PROGRESS, not PASSED.** Additional ownership and negative tests for the other four sheets remain required.

- **DAILY_STATISTICS native ownership diagnostic GREEN (2026-12-06):** Operator-run `Python/tools/diagnose_daily_statistics_owned_range_native.py`; exit 0, `DAILY_STATISTICS_OWNERSHIP_NATIVE=GREEN`, `SAVE_CLOSE_REOPEN=YES`, `FOREIGN_TITLE_FAIL_CLOSED=YES`, no existing workbooks opened and no VBA Restore/Apply. Output directory: `Excel/previews/DIOMIL_STATISTICS_NATIVE_20261206_164850_703`. This is scoped native evidence for the DAILY_STATISTICS A:C ownership guard; inspect its JSON before finalizing detailed assertion coverage. D01.1 remains IN_PROGRESS until all sheet-ownership cases are closed.

- **THERAPIST_DAILY ledger-control ownership native GREEN (2026-12-06, scoped evidence only):** operator-run `Python/tools/diagnose_therapist_daily_ledger_controls_native.py`; `THERAPIST_DAILY_LEDGER_NATIVE=GREEN`, exit 0, `LEDGER_SOURCE_MATCH=YES`, `EMPTY_LEDGER_NOOP=YES`, `FOREIGN_CONTROLS_PRESERVED=YES`, `PROGRAM_CELLS_PRESERVED=YES`, `SAVE_CLOSE_REOPEN=YES`, `EXISTING_WORKBOOKS_OPENED=NO`, `RESTORE_OR_APPLY_INVOKED=NO`. Synthetic output: `Excel/previews/DIOMIL_THERAPIST_LEDGER_ACCEPTANCE_20261206_174437_538`. Verified empty-ledger no-op; selective ledger control refresh; preservation of foreign Form Controls, a foreign non-Control shape and their `OnAction`; schedule/program sentinels; and persistence after Save/Close/ReadOnly Reopen. This tests the modern `daily_change_ledger_in_place_vba.py` renderer in a fictional workbook only. It does **not** prove which ledger schema/module is installed in the current demo, the legacy A:S bridge path, the five-sheet Restore copy, or operational Restore/Apply. It is supporting D01.1 evidence only and does not increase the 8/72 accepted count; D01.1 remains IN_PROGRESS.

- **MASTER projection writer ownership correction (2026-12-06, PC verification pending):** source review found `Win32ComMasterProjectionBackend._last_value_row` included N:P even for the 11-column schema and the general writer cleared A:P row-by-row. Updated `Python/rehab_excel/master_projection_writer.py` to derive the last row only from columns within the detected 11/13-column schema and clear only A:K or A:M accordingly; removed the verifier assumption that N:P must be empty. Added focused regression tests for both schemas and for the bounded clear. Commits: implementation `78aa276d47a9b4700a60c5f57d6581bbc163ff82`; tests `967ac2678501e95f27937b6b33ec787bdc192d88`. **Not yet run on operator PC or CI; do not mark MASTER native acceptance or D01.1 passed.**

### 2026-12-06 — D01.1 progress update after exact CI and MASTER native acceptance

- Exact code/test HEAD `8be70481b177cb3dfef40e5d10e51e5941ca6eb1`, Actions [47676219465](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47676219465): 4/4 SUCCESS; Windows 3,482 passed / 32 warnings; Ubuntu 3,481 passed / 1 skipped / 31 warnings; synthetic safety 233 passed per OS. This includes the legacy A:S batch Restore schema guard, modern A:L and malformed rejection, preflight-before-write, duplicate-ID rejection and L/Q-only ledger marking tests.
- Operator-PC `diagnose_master_projection_schema_ownership_native.py`: MASTER_SCHEMA_OWNERSHIP_NATIVE GREEN; 11- and 13-column schemas GREEN; N:P sentinels preserved; no existing workbook, macros, Restore or Apply. Output `Excel/previews/DIOMIL_MASTER_SCHEMA_ACCEPTANCE_20261206_183308_536`.
- D01.1 remains IN_PROGRESS and the accepted total remains **8/72**. This MASTER-only native proof and Python CI do not establish all five sheet ownership extents or identify the embedded ledger schema in the current demo.
- Next: a focused native disposable Excel test of the batch backend's ledger preflight (legacy accepted; modern/malformed rejected before mutation; Save/Close/ReadOnly-Reopen), then fresh-disposable build-path/schema identification. Do not repeat the successful full CI or MASTER schema test absent a relevant code change.

- **D01.1 ledger native diagnostic prepared (2026-12-06):** Commit `7d4eb42229761f0fd5ed6067d7eb16d0ff75a986`, Actions [47677314286](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47677314286), 4/4 SUCCESS. Windows 3,484 passed / 29 warnings; Ubuntu 3,483 passed / 1 skipped / 30 warnings; synthetic safety 233 passed per OS. Added `diagnose_daily_restore_ledger_schema_native.py` with three fictional cases (legacy A:S accepted; modern A:L and malformed A:S rejected), production Excel-COM preflight invocation, sentinel checks, and Save/Close/ReadOnly-Reopen readback. **Native execution remains PENDING PC.** CI does not count as native acceptance. D01.1 remains IN_PROGRESS and total remains 8/72.

### 2026-12-06 — First native ledger schema probe analyzed; expectation fix CI GREEN

The operator-PC native run `DIOMIL_DAILY_RESTORE_LEDGER_SCHEMA_NATIVE_20261206_191323_414` was overall RED because the modern A:L fixture incorrectly expected acceptance. Its JSON proves the actual production guard rejected modern A:L with the expected legacy A:S schema-mismatch error. Legacy A:S was accepted; malformed A:S was rejected. In all three cases, no business writes occurred and Save/Close/ReadOnly-Reopen was unchanged. No existing workbook, macros, Restore or Apply.

Fixed the diagnostic expectation and added a regression assertion in commit `0545ec78242bae88667ecf08950f5743090ccb63`. Exact Actions [47677944599](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47677944599): 4/4 SUCCESS; Windows 3,485 passed / 32 warnings; Ubuntu 3,484 passed / 1 skipped / 30 warnings; synthetic safety 233 passed per OS.

**Pending:** rerun the corrected native diagnostic after syncing PC to `0545ec78`, in a fresh output directory. Do not claim overall native diagnostic GREEN until the corrected run completes. D01.1 remains IN_PROGRESS; accepted total remains **8/72**.

### 2026-12-06 — Corrected native DAILY_CHANGE_LEDGER preflight GREEN

Operator-PC retry `DIOMIL_DAILY_RESTORE_LEDGER_SCHEMA_NATIVE_RETRY_20261206_192858_632`, exit 0: legacy A:S accepted; modern A:L and malformed A:S rejected; Save/Close/Read-only-Reopen YES; no existing workbook opened, macros enabled, or Restore/Apply. This is native Excel COM proof for the batch Restore backend's legacy ledger schema preflight only.

**D01.1 remains IN_PROGRESS; total remains 8/72.** Scoped evidence now includes MASTER, DAILY_STATISTICS, THERAPIST_DAILY and DAILY_CHANGE_LEDGER. The remaining direct five-sheet ownership gap is DAILY_REPLACEMENT_FACTS, plus installed-ledger/module identity and final reconciliation of the allowed write boundaries. Do not repeat the successful ledger, MASTER, statistics or therapist-native diagnostics without relevant code change.

Next focused diagnostic: fictional Excel COM check of DAILY_REPLACEMENT_FACTS exact headers, selected status-only mutation, duplicate/missing/malformed fail-before-write, and Save/Close/Read-only-Reopen persistence. No existing workbook or Restore/Apply.

### 2026-12-06 — DAILY_REPLACEMENT_FACTS native ownership diagnostic prepared

The batch `DAILY_CHANGE_LEDGER` native schema preflight is GREEN (operator-PC run `DIOMIL_DAILY_RESTORE_LEDGER_SCHEMA_NATIVE_RETRY_20261206_192858_632`, exit 0): legacy A:S accepted, modern A:L and malformed rejected, Save/Close/Read-only-Reopen YES, no existing workbook/macros/Restore/Apply.

Added commit `bf49f2783cba6fcb27d0508209d218d60fe56ea6`: `diagnose_daily_replacement_facts_ownership_native.py` and focused tests. Four fictional scenarios cover exact schema and selected J/Status-only update, malformed header, duplicate ID, missing ID; includes unrelated row and K/L sentinel preservation plus Save/Close/Read-only-Reopen. Exact CI [47679845988](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47679845988) is pending. Run on PC only after CI GREEN, in a fresh output directory. D01.1 remains IN_PROGRESS; accepted total 8/72.

### 2026-12-06 — DAILY_REPLACEMENT_FACTS native diagnostic CI GREEN

Exact commit `bf49f2783cba6fcb27d0508209d218d60fe56ea6`, Actions [47679845988](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47679845988): 4/4 SUCCESS; Windows 3,488 passed / 32 warnings; Ubuntu 3,487 passed / 1 skipped / 30 warnings; synthetic safety 233 passed per OS.

The new `diagnose_daily_replacement_facts_ownership_native.py` has passed CI validation and is ready for its first native PC run. It tests valid selected J/Status-only update, malformed schema, duplicate ID, missing ID, unrelated row and K/L sentinels, plus Save/Close/Read-only-Reopen. Four fictional workbooks only; no existing workbook, macros, full Restore or Apply. Next: sync to `bf49f278`, run once in a fresh output directory and return full output plus JSON. D01.1 remains IN_PROGRESS; accepted total 8/72.

### 2026-12-06 — DAILY_REPLACEMENT_FACTS native ownership GREEN

Exact commit `cd04740facb8ffd0adb23f7fa49430c060ca9eb0`, Actions [47684233856](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/47684233856): **4/4 SUCCESS**.

Operator-PC native run `DIOMIL_REPLACEMENT_FACTS_FINAL_NATIVE_20261206_202049_034`, exit 0. Exact A:J headers, selected J/Status-only update, VeryHidden before/after read-only reopen, malformed schema rejection, duplicate ID rejection, missing ID rejection and Save/Close/Read-only-Reopen all GREEN. Existing workbooks opened NO; macros enabled NO; full Restore/Apply invoked NO.

The earlier COM failure was caused by the synthetic fixture having no second visible sheet when the production worker correctly set DAILY_REPLACEMENT_FACTS to VeryHidden. The fixture now includes a visible companion sheet; no production worker change was made.

This is scoped native evidence for the isolated replacement-facts status worker only. It does not close the five-sheet Restore copy/rollback, actual final-demo ledger identity, or operational acceptance. **D01.1 remains IN_PROGRESS / NOT PASSED; accepted count remains 8/72.**

Next: use the fresh-disposable build/install path evidence in the D01.1 installer and ledger-path notes to establish the actual final-demo pipeline and embedded ledger schema/module; then reconcile the five-sheet write boundaries. Do not repeat this GREEN native test or other closed native scopes absent relevant changes.

## 2026-12-06 — Final private demo shell inheritance path clarified (source-only)

Read-only source trace:
- `Python/tools/prepare_real_data_practice_demo.py::run_private_trial` passes the explicit `--shell` input as `intake` to `seed_trial_demo_workbook`.
- `Python/rehab_excel/trial_demo_native_seed.py::seed_trial_demo_workbook` byte-copies that intake shell to a fresh private staging XLSM, seeds PATIENTS/planner data, refreshes the existing MASTER renderer/style/navigation/census, verifies, and publishes. It does **not** call either ledger installer, replace `modDailyChangeLedger`, or migrate DAILY_CHANGE_LEDGER.
- `assert_clean_native_demo_shell` checks that any existing DAILY_CHANGE_LEDGER has no old data rows, but it does not validate its header signature or embedded VBA module identity.
- Separately, `build_unified_preview.py` invokes `build_registration_menu_preview.py`, which installs the modern A:L ledger. `build_daily_restore_bridge_preview.py` is a separate legacy A:S bridge-preview tool; source review does not show it being invoked by the private trial-demo seed path.

**Consequence:** the actual private demo's ledger schema/module is inherited from the exact `--shell` file supplied to `prepare_real_data_practice_demo.py`. Source alone does not establish which shell the operator will supply. Do not infer modern A:L or legacy A:S from the module name or from either standalone builder.

**Next fail-closed action:** identify the approved empty intake shell and its provenance, then inspect a fresh disposable copy's DAILY_CHANGE_LEDGER header row and embedded `modDailyChangeLedger` source read-only (macros disabled). Before any build/Restore, add a schema/module identity gate to the shell preflight or reject an unrecognized signature. No production workbook, ledger migration, Restore or Apply. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.


### 2026-12-10 CI closeout — V5 ledger module diagnostic source GREEN

- Latest branch HEAD checked: `0548df3bebb2b4365a53acc1798f8870b40c91a6`.
- GitHub Actions run **48569677256** for this HEAD completed `success`; all four jobs passed: full Python regression on Windows and Ubuntu, plus synthetic safety on Windows and Ubuntu. This resolves the prior CI failure: commit `8846f11a` exposed 17 stale synthetic fixture header values; commit `bd5ef425` corrected only the two stale fixture header spellings to the approved **Μολυσματικός**, and the follow-up full workflow passed. No XLSM or private candidate was changed.
- The macro-disabled, read-only V5 ledger module identity diagnostic and its four source-level tests are now CI-covered. The diagnostic sets `AutomationSecurity=3` and disables events before opening the candidate with `ReadOnly=True`, checks exact modern A:L headers and compares embedded `modDailyChangeLedger` source to the approved Python VBA source, then closes with `SaveChanges=False`. This is source/CI validation only, **not proof about the private V5 workbook**.
- **Next step is PC-only and remains unperformed:** after local Git sync, run `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` against `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. Expected: `H10_V5_LEDGER_MODULE_STATUS=GREEN`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`. Requires native Windows Excel and Trust access to VBA project object model. A mismatch/access denial is a fail-closed diagnostic only; do not install/replace modules or save the workbook.
- Status unchanged: acceptance **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**, privacy acceptance NO, operational acceptance NO. No live Restore/Apply/Grouped Save. Keep private XLSM and clinical data off GitHub.


## 2026-12-13 D01.1 update — Restore ledger schema dispatch

Source-level dual-schema dispatch is implemented and CI GREEN (run `49092534884`, 4/4 jobs): exact modern A:L maps Status J / RestoredAt K / DisplayRow L; exact legacy A:S maps Status L / RestoredAt Q / DisplayRow S. Unknown/mixed headers fail closed. Native Excel COM synthetic proof is still pending; see `DIOMIL_RESTORE_D01_1_SHEET_OWNERSHIP_20261206.md` addendum. This does not pass D01.1 or change the accepted count: **8/72 remains unchanged**. No real workbook Restore/Apply or clinical write is authorized.

## 2026-12-20 — scoped native evidence, 8/72 unchanged

**20/12/2026 — ΝΕΟΤΕΡΟ ΣΗΜΕΙΟ ΣΥΝΕΧΕΙΑΣ (προτεραιότητα έναντι των παλιών checkpoints):** Βλ. `Documentation/DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` (νέα ενότητα 20/12) και `Documentation/DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Στο πραγματικό Excel η συνθετική επιλεκτική αποκατάσταση, διατήρηση αυριανής ενεργής αναπλήρωσης, ενημερωμένο MASTER/THERAPIST_DAILY και κανονική νέα global πρόταση **08:30** πέρασαν GREEN, exit 0 (`DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66`). ΜΗΝ επαναλάβεις αυτά τα τεστ, seed, εγκατάσταση ή αποθήκευση. **Ακριβές επόμενο βήμα:** native εφαρμογή της ήδη παραχθείσας πρότασης σε νέο συνθετικό αντίγραφο με `Python/tools/rehearse_fictional_replanned_replacement_native.py` (εκτελέσιμο commit `649864752673c16833ef6fa0ba605529be760121`, CI run `50602489743` SUCCESS). Χρήση των ίδιων αποθηκευμένων αποδεικτικών και όχι νέου solver. Μετά: Applied Archive, πιστοποιημένα journal phases/οριστική επαλήθευση και λειτουργικό UI demo. Apply/Grouped Save παραγωγής παραμένουν κλειδωμένα, επιχειρησιακή αποδοχή **8/72**, χωρίς τεχνητή αύξηση. Αποφάσεις αναπληρώσεων λαμβάνονται κάθε φορά από το νέο date-effective MASTER και όλα τα ωράρια ειδικοτήτων· η προετοιμασία αύριο από σήμερα και οι πρωινές/ενδοημερήσιες αλλαγές παραμένουν υποχρεωτικές απαιτήσεις. Διατήρησε όλα τα untracked/forensic αρχεία.


## 2026-12-20 — replacement staging and single native Save GREEN, final resource/native readback pending

**20/12/2026 — Νεότερο native checkpoint (υπερισχύει της προηγούμενης οδηγίας εφαρμογής):** `DIOMIL_SYNTHETIC_REPLACEMENT_344edb161a0e` έδωσε `PRESERVED_PROPOSAL_AND_PATCH_PAYLOAD=GREEN` και `NATIVE_REPLACEMENT_SINGLE_SAVE=GREEN`, αλλά σταμάτησε μετά την αποθήκευση σε drawing/control delta, exit 2. Όλα τα αρχικά τεκμήρια αμετάβλητα. **ΜΗΝ επαναλάβεις την εφαρμογή, τον solver, την αποκατάσταση ή το Save.** Συνέχισε τη read-only επαλήθευση του ήδη αποθηκευμένου witness με `rehearse_fictional_replanned_replacement_native.py --resume-output Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_344edb161a0e` μαζί με τα ίδια δύο prior/replan arguments και `--confirm-fictional-only`. Εκτελέσιμο commit `e2d7dd598c0167feba93070115628c33f5d272ec`, έλεγχος CI εκκρεμεί κατά την καταγραφή. Ακριβής εντολή και όρια στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` (νεότερη ενότητα) και `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Ολοκληρωμένη native readback, Applied Archive και authenticated lifecycle εκκρεμούν. Production Apply/Grouped Save LOCKED, 8/72 unchanged.


## 2026-12-20 — new native replacement independently GREEN; applied archive next

**20/12/2026 — Νεότερο checkpoint: νέα αναπλήρωση native GREEN.** `DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2` exit 0: saved witness, exact original VBA/drawing, actual 08:30 replacement readback, refreshed MASTER/THERAPIST_DAILY, tomorrow active cover all GREEN. Drawing3: 8 μόνο row/rowOff γεωμετρικές διαφορές, 0 άλλες· δεν έγινε νέα Save/εγγραφή. CI του ακριβούς προηγούμενου κώδικα 50603177236 SUCCESS. ΜΗΝ επαναλάβεις αποκατάσταση, solver, εγγραφή αναπλήρωσης ή Save. **Επόμενο:** `Python/tools/rehearse_fictional_replacement_applied_archive_native.py` με accepted replacement output και τα προηγούμενα replan/PREPARED folders. Εκτελέσιμο commit `b149592364f352245742035685e901d950709a8c`, CI υπό επαλήθευση. Δες πλήρη εντολή στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` (νεότερη ενότητα) και όρια στο `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Ακόμη PREPARED, χωρίς ψεύτικη επιτυχία ή production Apply. Διατήρηση σημερινής/αυριανής applied/draft διάκρισης και all-specialty MASTER. 8/72 unchanged· μετά archive, authenticated journal/final/rollback και UI demo.



## 20/12/2026 — Applied Archive exact no-op

> **20/12/2026 — Νεότερο checkpoint: Applied Archive ήδη ενημερωμένο, native no-op εκκρεμεί.** `DIOMIL_SYNTHETIC_ARCHIVE_99ac285e2284`, exit 2, σταμάτησε στο υποχρεωτικό nonempty archive delta πριν εγγραφή. Canonical planner πέρασε· δεν απαιτείται τεχνητή αλλαγή. Νέο εκτελέσιμο commit `0478af17c9fe97819954d0ac66da83b3b3a12923`: exact date/chunk identity και native protected writer no-op σε byte-exact αντίγραφο, χωρίς Save, ακολούθως independent native readback και πλήρης SHA256 ισότητα. 7 focused local groups + compile GREEN, CI υπό επαλήθευση. **ΜΗΝ επαναλάβεις την αναπλήρωση των 08:30 ούτε το replan/restore.** Επόμενο ίδιο archive command χωρίς --resume-output (δεν δημιουργήθηκε saved witness), στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` νεότερη ενότητα. Ακόμη PREPARED, 8/72 unchanged, production Apply/Grouped Save locked. Μετά native GREEN, authenticated transaction lifecycle/final/rollback/UI. Διατήρησε όλα τα evidence.

Το native no-op δεν αυξάνει τον operational demo tracker, ούτε πιστοποιεί εφαρμογή αλλαγμένου archive. 8/72 unchanged.


## 20/12/2026 — Native Applied Archive no-op accepted; detached evidence transport

> **20/12/2026 — Νεότερο checkpoint: Applied Archive native GREEN, συνέχεια detached evidence transport.** `DIOMIL_SYNTHETIC_ARCHIVE_8a46227f65f6` exit 0: exact no-op, ολόκληρο workbook byte-exact, native independent Applied Archive, σήμερα ήδη ενημερωμένο, αύριο/drafts, replacement 08:30, MASTER/THERAPIST, finalized/PREPARED journal όλα GREEN. Zero Save/positive phase/production Apply. ΜΗΝ επαναλάβεις προηγούμενες εγγραφές. Νέο source-only Ed25519 detached audit και ασφαλής file bridge (7 local unittest groups GREEN), actual native report transport test στο `rehearse_fictional_archive_detached_audit_native.py`, εκτελέσιμο `ed3d7feccdf07e35dcc629e85996a0a3077c3425`, CI υπό επαλήθευση. Test-only ephemeral key, χωρίς enrollment, actual PREPARED prefix δεν επιτρέπει skip, πραγματική production gate παραμένει κλειστή. Πλήρης εντολή στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`, όρια στο `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Μετά native transport GREEN, πραγματική external trust/owner lifecycle και rollback/UI. 8/72 unchanged· όλα τα evidence διατηρούνται.

No operational count uplift; actual authenticated lifecycle, trust enrollment and UI remain outstanding. 8/72.


## 20/12/2026 — Windows transport identity correction; preserve native report

> **20/12/2026 — Νεότερο checkpoint: native archive report GREEN, Windows file identity safety stop.** `DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac` exit 2: cryptography 50.0.2 installed, native source/report GREEN, all evidence unchanged. Stop at incompatible lstat/fstat identity comparison, no Excel Save/phase append/Apply. New native Windows path/descriptor FileIdInfo + stable metadata snapshots, no fallback, 8 local groups pass; focused Windows Python 3.14 CI added. Source `97b531de50d6a6ee412cdea7a5d1b7e6f62ed5c2`. Next PC test only preserved fictional signature transport via --preserved-test-output; do NOT regenerate report/key or repeat native Excel. Historical issuance clock strictly test-only, expiry still denied, actual PREPARED and production gates remain closed. Full command in `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`. Count 8/72 unchanged.

No operational count uplift; no new native read or production transaction.


## 20/12/2026 — Detached transport accepted; actual first saved phase request

> **20/12/2026 — Νεότερο checkpoint: Windows detached native transport GREEN, πραγματικό PREPARED handoff.** `DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac` exit 0: preserved report native signature audit passed, expired proof/skip/unenrolled key/production phase denied, no new report/key/Save/journal append/Apply, source evidence unchanged. Do NOT repeat. New actual saved-phase handoff checks durable protected journal bytes and exact owner checkpoint, report scope, candidate/prefix and artifact hashes; 10 local unittest groups pass. Executable `44e7947f1887903b4367d302ef1f572e5bf7585d`. Next PC test only new unsigned request + actual native input/ledger report for immediately legal INPUT_AND_LEDGER_COMMITTED from preserved initial checkpoint, not a fictional phase skip. No key enrollment/authority; external independent trust and full transaction/rollback/UI still open. Full command in `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`. Count 8/72 unchanged.

No operational count uplift. Accepted transport does not authenticate execution or external verifier trust.
