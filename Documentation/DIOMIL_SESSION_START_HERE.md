> **Συνέχεια 27/12/2026 • H8** — [Ευρήματα και δοκιμή προσωρινού αντιγράφου σε Windows](DIOMIL_H8_CHECKPOINT_20261227.md). Επόμενο αποτέλεσμα που χρειαζόμαστε είναι H8_REHEARSAL ή H8_STOP. Δεν έχει επιβεβαιωθεί ακόμη η λειτουργία της αναβάθμισης στο Excel.

> **27/12/2026 • Συνέχεια από H8** — [Έλεγχοι H8 και επόμενες δοκιμές](DIOMIL_H8_CHECKPOINT_20261227.md). Προτεραιότητα η λειτουργική εφαρμογή. Μην ξεκινάς ξανά από την παρουσίαση R08. Ελέγχθηκαν επιπλέον τα ονόματα των παραμέτρων γραμμής εντολών ανά ομάδα κλήσεων VBA στα 15 προγράμματα Python. Δεν εντοπίστηκε άγνωστη παράμετρος. Εκκρεμούν έλεγχοι των δεδομένων που ανταλλάσσουν και εκτέλεση σε απομονωμένο Windows Excel. Το [R09](https://github.com/diomil73/EKA-REHAB-TIMETABLE/tree/archive/r09-fictional-workspace-20261227) διασώθηκε χωριστά στο 3bb83015. Πέρασαν 189 επιλεγμένα τεστ Python στο τοπικό περιβάλλον του πρωτοτύπου. Δεν πιστοποιούν το H8. Το ιδιωτικό H8 παραμένει εκτός Git.

> **27/12/2026 · R08 · Έλεγχος Windows επιτυχής** — [Αποτέλεσμα χειριστή και εκκίνηση παρουσίασης](DIOMIL_DEMO_PROGRESS.md). Η αυτόματη δοκιμή με το τοπικό μητρώο πέρασε. Δεν ζητάμε ξανά το ίδιο τεστ. Για την παρουσίαση χρησιμοποίησε το [DIOMIL_DEMO.cmd](../DIOMIL_DEMO.cmd) από τη ρίζα του έργου στα Windows. Απομένει η οπτική επιβεβαίωση της διαδραστικής εκκίνησης και του πρώτου πατήματος «Αύριο». Έλεγξε πρώτα νεότερες καταγραφές.

> **27/12/2026 · R08 · Εικονικό μητρώο και κοινή ημέρα** — [Νεότερη καταγραφή και εντολή δοκιμής](DIOMIL_DEMO_PROGRESS.md). Το `--registry-demo` διαβάζει το αποδεκτό εικονικό αρχείο R05D και ανοίγει χωριστή συνεδρία με νέα εγγραφή, εβδομαδιαίο πρόγραμμα και τις δύο ημερήσιες προβολές. Πρώτα ελέγξτε αν υπάρχει νεότερο αποτέλεσμα Windows για R08. Η R07 των 100 παραμένει στο `--large-demo`. Το προηγούμενο `R07_NATIVE_REOPEN=PASS` έχει καταγραφεί.

> **27/12/2026 · R07 · Έλεγχος Windows επιτυχής** — Ο χειριστής επιβεβαίωσε την αυτόματη δοκιμή της έκδοσης `72b72c7f`. [Αποτέλεσμα και επόμενα βήματα](DIOMIL_DEMO_PROGRESS.md). Δεν χρειάζεται επανάληψη του αυτόματου ελέγχου της R07. Η οπτική χρήση των νέων κουμπιών και το πρώτο πάτημα του τεστ 9 παραμένουν ξεχωριστά.

> **27/12/2026 · R07 · Νεότερο σημείο συνέχειας** — [Πέντε επιλογές απουσίας, αποθήκευση και ανάκτηση](DIOMIL_DEMO_PROGRESS.md). Πέρασαν 163/163 επιλεγμένες δοκιμές Python. Η παλαιότερη απογραφή περιγράφει την κατάσταση πριν από τη διόρθωση. Εκκρεμεί το αποτέλεσμα του νέου `--large-demo --check-excel` σε Windows και η συμπεριφορά των νέων κουμπιών στο Excel. Μην επαναλαμβάνεις τα τεστ 1–8, 10 και 11. Έλεγξε πρώτα νεότερες καταγραφές και commits.

> **27/12/2026 · Συνέχεια R07** — Διάβασε πρώτα την [απογραφή του λειτουργικού demo](DIOMIL_R07_AUDIT_20261226.md) και την [τελευταία ενημέρωση](DIOMIL_DEMO_PROGRESS.md). Ο χειριστής επιβεβαίωσε τα τεστ 1–8, 10 και 11. Στο 9 μένει ο έλεγχος του πρώτου πατήματος. Επόμενος στόχος είναι να εμφανίζεται ο ίδιος νέος εικονικός ασθενής από τις φόρμες R01–R03 στο MASTER και στο PT DAILY και μετά την ανάκτηση.
>
> Σε κάθε ουσιαστικό βήμα κατέγραψε στο GitHub τις αλλαγές, τα αποτελέσματα, τις εκκρεμότητες και το επόμενο βήμα. Ενημέρωσε εδώ την παραπομπή στο νεότερο σημείο συνέχειας. Διαχώρισε τις επιβεβαιώσεις του χειριστή στο Excel από τις δοκιμές Python. Χρησιμοποίησε μόνο εικονικά δεδομένα.

> **26/12/2026 • Συνέχεια του εικονικού pilot.** Ξεκίνησε από τον [χάρτη λειτουργίας, ρόλων, 25 φύλλων και τεκμηρίων](DIOMIL_SYSTEM_MAP.md) και έλεγξε [την τελευταία αποδοχή](DIOMIL_DEMO_PROGRESS.md) μαζί με τις νεότερες αλλαγές του κλάδου. Η R05D πέρασε σε Windows Excel. Η R06 είναι χωριστή προσομοίωση, χωρίς αποδοχή XLSM ή παραγωγής. Τα παλαιότερα σημεία R04C και R04D διατηρούνται ως ιστορικό. Δεν επαναλαμβάνουμε ολοκληρωμένες δοκιμές χωρίς συγκεκριμένη αιτία. Το MASTER δείχνει την κοινή ημέρα. Ο χειρισμός και οι δυναμικές ενδείξεις ανήκουν στις επιτρεπόμενες λειτουργίες εργασίας.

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

> **20/12/2026 — Νεότερο checkpoint: Windows detached native transport GREEN, πραγματικό PREPARED handoff.** `DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac` exit 0: preserved report native signature audit passed, expired proof/skip/unenrolled key/production phase denied, no new report/key/Save/journal append/Apply, source evidence unchanged. Do NOT repeat. New actual saved-phase handoff checks durable protected journal bytes and exact owner checkpoint, report scope, candidate/prefix and artifact hashes; 10 local unittest groups pass. Executable `44e7947f1887903b4367d302ef1f572e5bf7585d`. Next PC test only new unsigned request + actual native input/ledger report for immediately legal INPUT_AND_LEDGER_COMMITTED from preserved initial checkpoint, not a fictional phase skip. No key enrollment/authority; external independent trust and full transaction/rollback/UI still open. Full command in `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`. Count 8/72 unchanged.

> **20/12/2026 — Νεότερο checkpoint: native archive report GREEN, Windows file identity safety stop.** `DIOMIL_SYNTHETIC_ATTESTATION_8b0b167bf5ac` exit 2: cryptography 50.0.2 installed, native source/report GREEN, all evidence unchanged. Stop at incompatible lstat/fstat identity comparison, no Excel Save/phase append/Apply. New native Windows path/descriptor FileIdInfo + stable metadata snapshots, no fallback, 8 local groups pass; focused Windows Python 3.14 CI added. Source `97b531de50d6a6ee412cdea7a5d1b7e6f62ed5c2`. Next PC test only preserved fictional signature transport via --preserved-test-output; do NOT regenerate report/key or repeat native Excel. Historical issuance clock strictly test-only, expiry still denied, actual PREPARED and production gates remain closed. Full command in `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`. Count 8/72 unchanged.

> **20/12/2026 — Νεότερο checkpoint: Applied Archive native GREEN, συνέχεια detached evidence transport.** `DIOMIL_SYNTHETIC_ARCHIVE_8a46227f65f6` exit 0: exact no-op, ολόκληρο workbook byte-exact, native independent Applied Archive, σήμερα ήδη ενημερωμένο, αύριο/drafts, replacement 08:30, MASTER/THERAPIST, finalized/PREPARED journal όλα GREEN. Zero Save/positive phase/production Apply. ΜΗΝ επαναλάβεις προηγούμενες εγγραφές. Νέο source-only Ed25519 detached audit και ασφαλής file bridge (7 local unittest groups GREEN), actual native report transport test στο `rehearse_fictional_archive_detached_audit_native.py`, εκτελέσιμο `ed3d7feccdf07e35dcc629e85996a0a3077c3425`, CI υπό επαλήθευση. Test-only ephemeral key, χωρίς enrollment, actual PREPARED prefix δεν επιτρέπει skip, πραγματική production gate παραμένει κλειστή. Πλήρης εντολή στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`, όρια στο `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Μετά native transport GREEN, πραγματική external trust/owner lifecycle και rollback/UI. 8/72 unchanged· όλα τα evidence διατηρούνται.

> **20/12/2026 — Νεότερο checkpoint: Applied Archive ήδη ενημερωμένο, native no-op εκκρεμεί.** `DIOMIL_SYNTHETIC_ARCHIVE_99ac285e2284`, exit 2, σταμάτησε στο υποχρεωτικό nonempty archive delta πριν εγγραφή. Canonical planner πέρασε· δεν απαιτείται τεχνητή αλλαγή. Νέο εκτελέσιμο commit `0478af17c9fe97819954d0ac66da83b3b3a12923`: exact date/chunk identity και native protected writer no-op σε byte-exact αντίγραφο, χωρίς Save, ακολούθως independent native readback και πλήρης SHA256 ισότητα. 7 focused local groups + compile GREEN, CI υπό επαλήθευση. **ΜΗΝ επαναλάβεις την αναπλήρωση των 08:30 ούτε το replan/restore.** Επόμενο ίδιο archive command χωρίς --resume-output (δεν δημιουργήθηκε saved witness), στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` νεότερη ενότητα. Ακόμη PREPARED, 8/72 unchanged, production Apply/Grouped Save locked. Μετά native GREEN, authenticated transaction lifecycle/final/rollback/UI. Διατήρησε όλα τα evidence.

> **20/12/2026 — Νεότερο checkpoint: νέα αναπλήρωση native GREEN.** `DIOMIL_SYNTHETIC_REPLACEMENT_010b7d6439e2` exit 0: saved witness, exact original VBA/drawing, actual 08:30 replacement readback, refreshed MASTER/THERAPIST_DAILY, tomorrow active cover all GREEN. Drawing3: 8 μόνο row/rowOff γεωμετρικές διαφορές, 0 άλλες· δεν έγινε νέα Save/εγγραφή. CI του ακριβούς προηγούμενου κώδικα 50603177236 SUCCESS. ΜΗΝ επαναλάβεις αποκατάσταση, solver, εγγραφή αναπλήρωσης ή Save. **Επόμενο:** `Python/tools/rehearse_fictional_replacement_applied_archive_native.py` με accepted replacement output και τα προηγούμενα replan/PREPARED folders. Εκτελέσιμο commit `b149592364f352245742035685e901d950709a8c`, CI υπό επαλήθευση. Δες πλήρη εντολή στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` (νεότερη ενότητα) και όρια στο `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Ακόμη PREPARED, χωρίς ψεύτικη επιτυχία ή production Apply. Διατήρηση σημερινής/αυριανής applied/draft διάκρισης και all-specialty MASTER. 8/72 unchanged· μετά archive, authenticated journal/final/rollback και UI demo.

> **20/12/2026 — Νεότερο native checkpoint (υπερισχύει της προηγούμενης οδηγίας εφαρμογής):** `DIOMIL_SYNTHETIC_REPLACEMENT_344edb161a0e` έδωσε `PRESERVED_PROPOSAL_AND_PATCH_PAYLOAD=GREEN` και `NATIVE_REPLACEMENT_SINGLE_SAVE=GREEN`, αλλά σταμάτησε μετά την αποθήκευση σε drawing/control delta, exit 2. Όλα τα αρχικά τεκμήρια αμετάβλητα. **ΜΗΝ επαναλάβεις την εφαρμογή, τον solver, την αποκατάσταση ή το Save.** Συνέχισε τη read-only επαλήθευση του ήδη αποθηκευμένου witness με `rehearse_fictional_replanned_replacement_native.py --resume-output Excel/previews/DIOMIL_SYNTHETIC_REPLACEMENT_344edb161a0e` μαζί με τα ίδια δύο prior/replan arguments και `--confirm-fictional-only`. Εκτελέσιμο commit `e2d7dd598c0167feba93070115628c33f5d272ec`, έλεγχος CI εκκρεμεί κατά την καταγραφή. Ακριβής εντολή και όρια στο `DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` (νεότερη ενότητα) και `DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Ολοκληρωμένη native readback, Applied Archive και authenticated lifecycle εκκρεμούν. Production Apply/Grouped Save LOCKED, 8/72 unchanged.

> **20/12/2026 — ΝΕΟΤΕΡΟ ΣΗΜΕΙΟ ΣΥΝΕΧΕΙΑΣ (προτεραιότητα έναντι των παλιών checkpoints):** Βλ. `Documentation/DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md` (νέα ενότητα 20/12) και `Documentation/DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md`. Στο πραγματικό Excel η συνθετική επιλεκτική αποκατάσταση, διατήρηση αυριανής ενεργής αναπλήρωσης, ενημερωμένο MASTER/THERAPIST_DAILY και κανονική νέα global πρόταση **08:30** πέρασαν GREEN, exit 0 (`DIOMIL_SYNTHETIC_REPLAN_d3659cec0c66`). ΜΗΝ επαναλάβεις αυτά τα τεστ, seed, εγκατάσταση ή αποθήκευση. **Ακριβές επόμενο βήμα:** native εφαρμογή της ήδη παραχθείσας πρότασης σε νέο συνθετικό αντίγραφο με `Python/tools/rehearse_fictional_replanned_replacement_native.py` (εκτελέσιμο commit `649864752673c16833ef6fa0ba605529be760121`, CI run `50602489743` SUCCESS). Χρήση των ίδιων αποθηκευμένων αποδεικτικών και όχι νέου solver. Μετά: Applied Archive, πιστοποιημένα journal phases/οριστική επαλήθευση και λειτουργικό UI demo. Apply/Grouped Save παραγωγής παραμένουν κλειδωμένα, επιχειρησιακή αποδοχή **8/72**, χωρίς τεχνητή αύξηση. Αποφάσεις αναπληρώσεων λαμβάνονται κάθε φορά από το νέο date-effective MASTER και όλα τα ωράρια ειδικοτήτων· η προετοιμασία αύριο από σήμερα και οι πρωινές/ενδοημερήσιες αλλαγές παραμένουν υποχρεωτικές απαιτήσεις. Διατήρησε όλα τα untracked/forensic αρχεία.

> **CODEC CI CORRECTION — DO NOT TREAT AS GREEN:** Initial event-history codec CI run `46970835948` FAILED on Ubuntu full regression: **2 failed, 3,323 passed**, both due to missing `RehabWeekday` import in decoder; Windows was still running when inspected. Synthetic safety jobs passed. Narrow import fix committed as `a11a94d9d31db1e8a730546be6747d00adc51ac1`. Codec remains unverified until a fresh exact-HEAD full CI run completes 4/4 SUCCESS and operator PC focused tests pass. Do not remove/relax tests. Full failure detail in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **NEW SOURCE-ONLY DELTA — 2026-12-02, VERIFY BEFORE USE:** Added a versioned canonical JSON codec for the append-only shared-slot approval event history, with strict schema/field/duplicate-key validation and a SHA-256 previous-event chain plus head hash. Tests cover round-trip, empty history, tampering, truncation/head mismatch, unknown fields, duplicate JSON keys, modified chain links and duplicate event IDs. Implementation `08ad7bc2c948910da556817ad5ed628c7e8bb4bd`; tests `0a0cead1662837a035f3923b4f7b67f7383ab25c`. GitHub Actions run `46970835948` was in progress; await 4/4 jobs and inspect Windows/Linux full-regression counts. Operator PC focused tests for this codec are pending. SHA-256 chaining is not authentication/signature or secure persistence unless the trusted head is protected independently. No Excel/VBA/workbook/bridge/UserForm/Grouped Save integration; Grouped Save remains disabled. Full boundaries in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **OPERATOR PC VERIFICATION — 2026-12-02:** The operator ran `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`: **86 passed in 1.73s**, actual pytest exit code **0**, marker `SHARED_SLOT_FINAL_FOCUSED_TESTS=GREEN`. This covers the current pure-Python approval ledger, effective-schedule fingerprint, recurring shared-slot validator and conflict tests. Exact CI run `46969752161`: 4/4 SUCCESS, full regression **3,316 passed** Windows and **3,316 passed** Ubuntu, synthetic safety both OS GREEN. Exact branch tip before this documentation update: `5e953f9f6b7b22750fb96dc5ce4c225a2bfd4c68`; documentation update commit follows. Next safe source-only work: versioned canonical event-history encoding/decoder and tamper-evident chain tests, explicitly not approver authentication or secure persistence. Trusted identity source, storage ownership, atomic append/recovery policy remain unresolved. No Excel worksheet/persistence adapter, VBA, workbook, bridge, UserForm or Grouped Save integration. Grouped Save remains disabled. See `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **CI COMPLETION — 2026-12-02:** Fingerprint helper/tests CI run `46969752161` completed **4/4 SUCCESS**. Full Python regression: **3,316 passed** on Windows and **3,316 passed** on Ubuntu; both synthetic safety jobs SUCCESS. This verifies the new deterministic effective-schedule fingerprint helper and tests at CI level. Latest executable commits: implementation `9e9c7e0e109cfd3fc87b02df6079ddd54c64040f`, tests `1b702abdc946b157964d8de3ac7fb3872c94bc68`; documentation updates follow. **Next PC action:** sync to the exact latest branch tip safely (preserve untracked files and check path collisions), then run only `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`; capture full output and actual exit code. This is still pure Python logic: no persistent approval store, no trusted identity adapter, no Excel/VBA/workbook/bridge/UserForm/Grouped Save integration. Grouped Save remains disabled. Full details in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **LATEST CONTINUATION — 2026-12-02:** The ledger identity/revocation hardening CI run `46969452137` completed 4/4 SUCCESS: full regression **3,313 passed** on Windows and **3,313 passed** on Ubuntu; both synthetic safety jobs green. Then added deterministic `fingerprint_effective_shared_slot(entries, approval)` in `Python/rehab_core/shared_slot_approval_ledger.py`, which requires the fully resolved all-patient schedule (weekly-over-legacy overlay), verifies exact approved members/classes at provider/day/start/duration and hashes the overlapping resource-owning provider/day scope. Added tests for deterministic ordering, membership mismatch and invalidation on a new overlapping resource booking. Implementation `9e9c7e0e109cfd3fc87b02df6079ddd54c64040f`; tests `1b702abdc946b157964d8de3ac7fb3872c94bc68`. **This latest fingerprint delta is not yet locally operator-tested or CI-confirmed**; GitHub Actions run `46969752161` was queued. Next PC gate: safe fast-forward to current branch tip, then run only `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, `Tests/test_recurring_conflicts.py`; preserve full output and actual exit code. Fingerprint is an invalidation token only, not a conflict-free proof; caller must supply trusted effective schedule and still run recurring validator. No durable storage or trusted identity adapter exists yet. No Excel/VBA/workbook/bridge/UserForm/Grouped Save integration. Grouped Save remains disabled. Details in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **LATEST CONTINUATION — 2026-12-02:** First approval-ledger CI run `46968204065` completed 4/4 SUCCESS (Windows/Linux full regression and synthetic safety). Continued source hardening without waiting: event IDs now reject case-insensitive duplicates; revocation targets are case-insensitive but reports preserve original spelling; only the original approver may revoke their approval (conservative default until a separate authenticated admin override is designed); malformed non-string event_type values are domain-rejected. Added tests for those cases. Implementation commits `1e6c681b870265f4abc000e961fdf8738acf21e1`, `aa98301b75b32104a4de417fc433b49b1d96be37`, `cadd96b7600eb47c83236eda8dd1c9ec36a8bf17`; test commit `c935db445d94f226dcc7b2572a04734fe85f3d63`. New CI run `46969452137` was in progress at checkpoint; the previous 4/4 GREEN does NOT cover these changes. Next PC gate: safely sync to current branch tip, run only `Tests/test_shared_slot_approval_ledger.py` and `Tests/test_recurring_shared_slots.py`, capture full output and actual exit code. The ledger still relies on caller-supplied trusted approver allowlist and schedule fingerprint; no trusted identity adapter, canonical effective-schedule fingerprint generator, durable storage or Excel/VBA/UserForm/bridge/Grouped Save integration yet. Grouped Save remains disabled. Full details in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **CI RESULT — APPROVAL EVENT LEDGER — 2026-12-02:** GitHub Actions run `46968204065` for ledger test commit `8c761844ed28c06a5fe8e3d0d18d77f150d67f70` completed **4/4 jobs SUCCESS**: full Python regression on Windows and Ubuntu, plus synthetic safety on both platforms. This confirms repository CI for the new pure event-ledger code and tests. It does NOT replace the operator's local focused test on the current synchronized checkout, nor prove Excel persistence or operational approval workflow. Follow-up source audit identified two contracts that must be made explicit before integration: (1) the caller-supplied schedule fingerprint must be generated from a canonical, authoritative representation of the current effective schedule and verified at the boundary; (2) the approver allowlist must come from a protected identity/authorization source, not a workbook text field or free-text Provenance. Also define whether a revocation may be issued by any authorized approver or only the original approver/administrator. Next PC gate: safely sync to latest branch tip, then run only `Tests/test_shared_slot_approval_ledger.py` and `Tests/test_recurring_shared_slots.py`; capture full output and actual exit code. Keep all Excel, worksheet, VBA, bridge, UserForm and Grouped Save integration disabled until these contracts are closed and separately tested.

> **LATEST MOBILE-SAFE IMPLEMENTATION — 2026-12-02:** Added storage-independent append-only shared-slot approval event model in `Python/rehab_core/shared_slot_approval_ledger.py` (commit `29c828e6d042cf73184839e41d06dcf1a18ab401`) and synthetic tests in `Tests/test_shared_slot_approval_ledger.py` (commit `8c761844ed28c06a5fe8e3d0d18d77f150d67f70`). It models APPROVE and REVOKE events, unique event IDs, timezone-aware chronological timestamps, caller-supplied trusted approver allowlist, current schedule fingerprint, append-only revocation and duplicate active-approval rejection. The free-text Provenance field is explicitly not treated as authentication. This is pure code only: no persistence adapter, no Excel/VBA/workbook I/O, no UserForm/bridge/Grouped Save integration. **Not yet locally tested or CI-confirmed.** Next PC gate after safe sync: run `Tests/test_shared_slot_approval_ledger.py` and `Tests/test_recurring_shared_slots.py`; preserve full pytest output and actual exit code. Review any failure before proceeding. Grouped Save remains disabled.

> **LATEST MOBILE-SAFE DESIGN AUDIT — 2026-12-02:** Reviewed the real trial-admission approval worksheet/gate and afternoon shared-slot gate plus their synthetic tests. Trial admission already has a local-only five-column `ΕΓΚΡΙΣΕΙΣ_ΚΟΙΝΩΝ_SLOTS` precedent (`Therapist | Weekday | StartTime | PatientIDs | Decision`), but it lacks the morning contract's resource role, duration, treatment class and provenance. Afternoon gate is in-memory/afternoon-only. Neither may be wired unchanged into morning Patient Program. Documented a storage-independent append-only approval-event model as the next safe step: immutable approval record, unique event/revision ID, trusted approver identity/authorization, recorded/effective timestamp, revocation/supersession events, schedule fingerprint, duplicate detection and fail-closed active-approval resolver. A nonblank Provenance string is not authentication. Documentation checkpoint commit `b9d57ba8c0ce6f5bd4864be060b1e40f6cc030b1` in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`. No code, workbook, VBA, bridge, UserForm or Grouped Save changed. Next mobile-safe task: implement and test the pure approval event model/reducer before selecting Excel persistence. Grouped Save remains disabled.

> **LATEST STATUS — 2026-12-02:** Operator confirms `SHARED_SLOT_REVIEW_TESTS=GREEN` for the composed approval-record parser → recurring shared-slot review seam. GitHub Actions run `46965601413` completed 4/4 SUCCESS, with **3,286 passed on Windows and 3,286 passed on Ubuntu**, plus both synthetic safety jobs green. After that verified point, a further source review hardened canonicalization: parser now rejects whitespace-padded semicolon tokens, case-fold-equivalent duplicates, and time/datetime values with seconds or microseconds; targeted tests were added. Latest strictness commits: `771153a464f02e741a21119733fd22d7110307e8`, `f649cba2b06cf474b6b37b55d2e45be24e586913`, `519d562395eaa9dd5258617295d1c5bb2c327320`. **These newest strictness changes are not yet operator-tested or CI-confirmed.** Next PC action after safe fast-forward to the latest branch tip: run only `Tests/test_recurring_shared_slots.py` and `Tests/test_recurring_conflicts.py`, capture full output and actual exit code. See latest section of `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`. This remains pure code only: no approval worksheet persistence, approver authentication, Excel reader integration, bridge/UserForm/Grouped Save integration. Grouped Save remains disabled.

> **FOLLOW-UP AFTER OPERATOR APPROVAL-PARSER GREEN — 2026-12-02:** Operator confirms `APPROVAL_PARSER_TESTS=GREEN` on the parser addition. GitHub Actions run `46964922607` completed **4/4 SUCCESS**, with **3,283 passed** on Windows and Linux. Continued mobile-safe work by adding `review_recurring_shared_slot_records(entries, records)`, a composed pure entry point (canonical parser → exact shared-slot validator), and stricter rejection of whitespace-padded/case-fold duplicate patient identifiers. Code commit `639faab66f875e4dc7dd79dfdea67f8a6c6e2203`; test commit `62fb6b52610cbde4adafb70d6e0a20fbd07e6591`. Operator GREEN on the prior parser does not cover this newer delta. GitHub Actions run `46965601413` was queued when last checked; await all four jobs and record Windows/Linux full-suite counts. Next PC action after latest safe sync: run only the two recurring focused files, preserving output and actual exit code. This remains pure code only, with no worksheet persistence, approver authentication, bridge/UserForm/Grouped Save integration. Grouped Save remains disabled. Full status in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **LATEST MOBILE-SAFE WORK — 2026-12-02:** Added pure canonical approval-record parser `parse_recurring_shared_slot_approvals()` and strict exact field schema in `Python/rehab_core/recurring_shared_slots.py`; tests added in `Tests/test_recurring_shared_slots.py`. Parser rejects missing/extra fields, multi-day values, non-minute times, Boolean/non-integer duration, duplicate/empty member tokens, invalid resource role/treatment classes/decision/provenance; blank rows are ignored. It performs no workbook I/O and is not integrated. Code commits: `4a4e1e71923fce148a9d2017288d15df33dbb0b4`, `298b6cfc4d6c288a07de169d09dc597b4a110eee`; test commit `a4caa92bb97e4b132531aec7161bf0eb0c7cf414`. **This parser addition is NOT YET PC-TESTED or CI-VERIFIED.** The previous `HARDENED_SHARED_SLOT_TESTS=GREEN` and 3,263 full-suite CI apply only to earlier executable commit `c71956a2cd63cdff98c2c641606e7d79fe337315`. Next PC gate: safely fast-forward to the latest branch HEAD (read exact expected SHA from GitHub), then run only `Tests/test_recurring_shared_slots.py` and `Tests/test_recurring_conflicts.py`, preserving full output and actual exit code. See latest section of `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`. No worksheet, workbook, bridge, UserForm or Grouped Save integration. Grouped Save remains disabled.

> **LATEST OPERATOR + CI RESULT — 2026-12-02:** Operator confirms `HARDENED_SHARED_SLOT_TESTS=GREEN` after syncing and running `Tests/test_recurring_conflicts.py` + `Tests/test_recurring_shared_slots.py`. Exact executable commit `c71956a2cd63cdff98c2c641606e7d79fe337315`; exact GitHub Actions run `46963948849`, **4/4 SUCCESS**. Full Python regression: **3,263 passed** on Windows and **3,263 passed** on Ubuntu; both synthetic safety jobs SUCCESS. This verifies the hardened pure approval primitive and source tests, not Excel COM, approval-record persistence, cross-patient integration into bridge/UserForm or operational acceptance. Two subsequent commits are documentation-only. Latest checkpoint details in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`. Next mobile/cloud-safe work: define and test a canonical, role-aware approval-record parser/source contract (exact patient membership, provider, weekday, time, duration, treatment classes, `APPROVED_SHARED`, provenance; reject stale/duplicate/malformed records), while keeping it disconnected from production workbook/Grouped Save. Do not assume an approval sheet exists or create one in a patient-care workbook. Grouped Save remains disabled.

> **LATEST SHARED-SLOT CHECKPOINT — 2026-12-02:** Operator ran the two focused files on local HEAD `456eba22aa86edc2adb104cd92a007b48543a95d`: **29 passed in 1.59s**, actual pytest exit code 0. This verifies the pre-hardening implementation only. Subsequent source review found approval record omitted exact treatment-class set, explicit `APPROVED_SHARED` decision and provenance. Hardened the isolated pure validator and tests in commits `720447bec682c38debadfceb237942334d69862e`, `00c20a1fea46006e794ed6bdb53e8f366415d5f5`, `c71956a2cd63cdff98c2c641606e7d79fe337315`; documentation update follows. It now requires exact treatment-class membership, approved decision, nonblank provenance and strict integer duration. Robot+ΦΘ mixed group test carries both classes. **These newer commits have NOT yet been operator-run or CI-verified.** Next PC action: safe fast-forward to current branch HEAD using tracked-cleanliness + untracked path-collision checks, then rerun only `Tests/test_recurring_conflicts.py` and `Tests/test_recurring_shared_slots.py`; preserve actual pytest output/exit. No approval persistence or integration into bridge/UserForm/Grouped Save. Grouped Save remains disabled.

> **LATEST BLOCKER FIX — 2026-12-02:** The operator synced commit `2c6a5a5f248c1ad92530755c19c54b2b407153ae`, which contained the shared-slot test but did NOT contain the implementation module. This caused `ModuleNotFoundError: rehab_core.recurring_shared_slots` during pytest collection. Added the missing module directly to the working branch in commit `2fa6987e4baf45ce362d3ed66c5ad29f4fdb1e02`. The branch's test file already contains the corrected stale-duration test. No production workbook, VBA, UserForm or transaction changes. **Next PC action:** fetch and fast-forward to the new commit after collision check, verify both files exist, then rerun the two focused test files. The suite remains unverified until pytest exits 0.

> **FOLLOW-UP AFTER FAILED FOCUSED TEST RUN — 2026-12-02:** Operator reported focused pytest exit nonzero; actual failure details were not supplied. Independent source review found and corrected one invalid test assumption: a duration-mismatch test used `Ανακλινόμενο`, which is not a physiotherapist-resource treatment and is correctly filtered from this validator. Replaced it with a test that checks rejection of an approval carrying the wrong duration. Correction commit `ba8f565f7f5231ff7b460fa5352668871d06829e`; documentation commit `68de991db9536fdf1d4b1f3232e1eb82d86e90e3`. **Suite remains UNVERIFIED.** There may be other failures. Next PC action: sync latest branch HEAD safely, rerun only `Tests/test_recurring_conflicts.py` and `Tests/test_recurring_shared_slots.py`, capture full output and exit code; do not emit unconditional GREEN after failure. No Excel/VBA/UserForm/transaction changes. Do not start native Excel testing until focused tests pass.

> **LATEST MOBILE-SAFE WORK — 2026-12-02:** Added isolated morning recurring shared-slot review primitive `Python/rehab_core/recurring_shared_slots.py` (commit `ce7a22193228a7ad89e8adcfcc4d9025170c21d9`) plus focused tests `Tests/test_recurring_shared_slots.py` (commit `7279d84e842dc2526bae9870dcc60d142e48c107`). It is pure/no Excel I/O/no Grouped Save integration. It requires exact member set + provider + weekday + exact start + physiotherapist resource role + duration, rejects stale/duplicate/missing approvals and staggered/duration-mismatched overlaps. Includes ΦΘ and Ρομποτικό, excludes optional OT/ST/psychology labels. New tests are **NOT YET RUN** locally or CI-verified. Also added two Robot resource ownership tests to `Tests/test_recurring_conflicts.py` (commit `c40c88d5b66c3a114ce8214e240a2dc3ada81b4d`), likewise not yet operator-run/CI-verified. **Next PC action:** sync latest branch HEAD safely and run only `Tests/test_recurring_conflicts.py Tests/test_recurring_shared_slots.py`. Do not run Excel/native tests yet. If failures, stop and report full output. Do not wire this primitive into Grouped Save until code review and tests pass. Production workbook, VBA, UserForm and grouped transaction unchanged. Full semantics/limitations in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **OPERATOR CONFIRMATION — 2026-12-02:** The shared-slot exception is confirmed: default is reject same-provider overlapping recurring intervals across patients. An exception is permitted only for the exact explicitly approved patient-ID member set, same provider/resource identity and role, exact same start time, and exact approved weekdays. Any membership/provider/role/time/day change invalidates approval. This is not a blanket waiver; staggered/partial interval overlaps remain rejected. Approved same-time shared slot counts once for clock-timeslot capacity. Robot named provider reserves physiotherapist capacity and participates in the same model. See `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`. Existing trial/afternoon gates are precedents only, not already wired to morning Patient Program. Grouped Save stays disabled until role-aware implementation and disposable integration acceptance.

> **OPERATOR DECISION — 2026-12-02:** Robot provider ownership is resolved: the operator chose **A**. A named provider on a persisted Ρομποτικό weekly entry reserves physiotherapist capacity for cross-patient recurring conflicts. Include Ρομποτικό as a physiotherapy resource-owning treatment in the future role-aware validator, using the authoritative Robot interval; do not infer duration from this decision. Optional Εργο/Λογο/Ψυχ labels remain display metadata. This does not authorize shared overlaps. Exact-member shared-slot approval, all-program-empty semantics, Save/crash recovery and native UserForm round-trip remain open. See `PROVIDER_ROLE_CONTRACT_RECONCILIATION_20261201.md` latest decision section. Keep Grouped Save disabled.

> **LATEST CONTINUATION AUDIT — 2026-12-02:** Re-read the exact current branch sources after Stage 8. The UserForm remains deliberately fail-closed and **Grouped Save is not wired**: `UpdateDraftStatus` enables Save only when `DraftIsComplete() And Not HasMultipleCurrentGroups()`; `cmdSaveProgram_Click` still calls `SavePatientProgramAtomic`; `cmdValidateGroups_Click` calls `ExpandPatientProgramGroups` and explicitly reports no Excel save; the native `PersistGroupedPatientProgram` exists but has no UserForm caller. Focused test `test_new_transaction_is_not_wired_and_grouped_save_remains_fail_closed` protects this state. Stage 7 rollback-only and Stage 8 seven non-rollback cases are operator-reported native GREEN in separate runs; they do not prove UserForm interaction or production acceptance. The audit also confirms open business blockers: Robot persisted-provider resource meaning; exact-member recurring shared-slot approval with role/resource identity; all-program-empty/deactivation/delete policy; cross-patient provider validation; failed-ThisWorkbook.Save/process-crash durability. Do not remove the UI guard or connect the production Save button until these contracts and a disposable UserForm-to-disk round trip are proven. Next: resolve the resource/approval policy without guessing, then implement role-aware cross-patient validation and a disposable integration diagnostic. See `PATIENT_PROGRAM_GROUPED_SAVE_WIRING_AUDIT_20261201.md` and `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`.

> **LATEST OPERATOR RESULT — 2026-12-02 Stage 8:** The operator reports `32 passed in 3.72s` for `Tests/test_diagnose_patient_program_transaction_synthetic_native.py`, followed by native `--non-rollback-only` execution GREEN at `Excel/previews/DIOMIL_GROUPED_NONROLLBACK_STAGE8_20261202_214847_033`. Exit code 0; seven non-rollback cases GREEN; rollback case explicitly NOT invoked. Seven synthetic XLSM outputs and `DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json` preserved. See Stage 8 addendum in `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. This plus separate Stage 7 rollback-only GREEN covers the eight intended scenarios in separate runs, not one combined default-harness run. **Do not call this production acceptance.** Next: inspect exact UserForm Save path and transaction call boundary, determine integration status, add focused source-contract/native disposable integration proof as required. Keep production Save button disabled until integration gates pass. Do not repeat unchanged Stage 7/8 or 32 selector tests.

> **LATEST LIVE CONTINUATION — 2026-12-02:** Stage 7 rollback-only synthetic native diagnostic was operator-confirmed GREEN. A separate `--non-rollback-only` selector is now implemented in `Python/tools/diagnose_patient_program_transaction_synthetic_native.py` to run the seven success/rejection cases without invoking rollback; default eight-case behavior is preserved. Seven-case SHA/ZIP/VBA manifest and three focused tests were added. Harness commit `2b5a762b097c537df41e7630feeb59d461005940`; test commit `b1853b834a0383f8426f508597e619c247f17001`; latest documentation checkpoint commit follows. **Not yet operator-synced, locally tested, CI-verified, or native-executed.** Next PC action: safe fast-forward, run only `Tests/test_diagnose_patient_program_transaction_synthetic_native.py`, then one fresh native run with `--non-rollback-only`. Preserve all artifacts. Do not invoke default eight-case suite or enable Grouped Save. See latest addendum in `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`.

> **LATEST OPERATOR EVIDENCE — 2026-12-02:** The isolated Stage 7 rollback-only native synthetic diagnostic completed GREEN at `Excel/previews/DIOMIL_ROLLBACK_TRACE_STAGE7_20261202_212703_559`. It captured the injected post-partial-MASTER renderer error, entered `TransactionError`, reached restore and verify calls for PATIENT_PLANNER / PROGRAM_WEEKLY_SLOTS / MASTER_SCHEDULE, completed the handler with no recorded rollback/cleanup failure, and read baseline values for PATIENT_PLANNER!D2, PROGRAM_WEEKLY_SLOTS!E2 and MASTER_SCHEDULE!D2. This does **not** make the historical eight-case native suite GREEN and does not authorize UserForm Save. Read the Stage 7 addendum at the end of `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. Next: inspect the current grouped harness and add a narrowly scoped seven-case non-rollback selector/diagnostic with focused source-contract tests, preserving the existing default eight-case behavior. Run the seven non-rollback native cases only after local PC sync, focused tests and Excel-closed checks. Keep Grouped Save disabled.

> **STAGE-LEVEL ROLLBACK COM DIAGNOSTICS — 2026-12-01:** The first rollback-only forensic attempt created a 50,547-byte synthetic XLSM but failed with a generic COM exception before JSON output. Preserved directory: `Excel/previews/DIOMIL_ROLLBACK_FORENSIC_20261201_230101_822`; no Excel process remained. The forensic script now records stage history and persists partial JSON with COM exception details/traceback. Five focused tests are now defined. Latest code/test commit: `a229366ba3a0823638e6ff3a902ec2c457449246`; documentation update follows in the checkpoint. Read `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. Next: safe fast-forward, run only the five forensic tests, then at most one new rollback-only diagnostic in a fresh directory. Do not rerun the eight-case suite. Grouped Save remains disabled.

> **ROLLBACK FORENSIC TOOL — 2026-12-01:** Following the failed eight-output native rollback gate, a rollback-only synthetic forensic tool was added at `Python/tools/diagnose_patient_program_rollback_forensic_native.py`, with four focused source-contract tests at `Tests/test_diagnose_patient_program_rollback_forensic_native.py`. Read the addendum in `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md` before using it. Exact executable commit at creation: `f060e915bedceefc6efaffc31300cdf95cc9ac4b`; CI status was not yet observed for that SHA. Next: safe fast-forward, run only the four focused tests, then the single rollback-only synthetic diagnostic. Do not rerun the eight-case suite or alter production VBA before reviewing its JSON/raw-COM report. Grouped Save remains disabled.

> **LATEST LIVE RECONCILIATION — 2026-12-01:** The diagnostic error-capture wrapper is now present in the live grouped native harness and its matching test. Latest executable code/test HEAD: `d48f77e4e7ef29c83bd86fd8cce0d2bd166fa857`; exact GitHub Actions run `46738462123`, **4/4 SUCCESS**. Operator reports 59 focused wrapper tests passed in 3.46s. Current documentation branch tip before this note: `ec36afb9e3b2e58e1087ad7cad1cd40b111b7fb7`; later documentation-only commits do not change the executable baseline. Read the latest addendum in `DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md` for the safe PC fast-forward and next eight-output native synthetic harness gate. The eight-case harness is still pending; Grouped Save remains disabled.

> **LIVE OPERATOR CHECKPOINT — 2026-12-01:** Read `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md` before continuing. It records the operator-confirmed native source-readback, grouped transaction attempts, isolated mixed SLOT+CLEAR GREEN, CLEAR+SLOT rejection/data-integrity forensic proof, exact preserved evidence names, and the crucial local-vs-live GitHub synchronization boundary. The live documentation/code state subsequently advanced beyond the operator's last confirmed local HEAD `b64777b34a67e12481a7eb1789bb4e0b32df4006`; do not use historical commit `d48f77e4e7ef29c83bd86fd8cce0d2bd166fa857` as the current sync target. Reconfirm live branch/code/test HEAD and exact CI. Current live SESSION START HERE records executable HEAD `6b6f6953c29fbb0fb3d764633f145f128a62cc27`, exact CI run `46692391925` (4/4 SUCCESS), documentation HEAD `5776c3b75a26602379e8f23840135dafc33a4e64`, exact CI run `46692575785` (4/4 SUCCESS), and the Robot provider-contract reconciliation as the current blocker. The operator's eight-case native transaction suite is NOT complete; grouped Save remains disabled.

> **LIVE CONTINUATION 2026-12-01:** Branch `work/afternoon-medical-scope-20261115`, live documentation HEAD `5776c3b75a26602379e8f23840135dafc33a4e64`. Executable code/test HEAD `6b6f6953c29fbb0fb3d764633f145f128a62cc27`; exact CI run `46692391925`, 4/4 SUCCESS. Latest documentation-only HEAD `5776c3b75a26602379e8f23840135dafc33a4e64`; exact CI run `46692575785`, 4/4 SUCCESS. The pre-correction 3,216 count is not reusable; exact latest test count was not extracted. Current new source finding: Robot provider semantics differ between automatic solver and persisted grouped storage; see Master Guide §4.294 and `PROVIDER_ROLE_CONTRACT_RECONCILIATION_20261201.md`. Grouped Save remains disabled. Next PC-only gate: safe fast-forward then eight-output synthetic native harness. Local PC state is not reconfirmed after these remote commits.

# DIOMIL — SESSION START HERE
## Κεντρικός οδηγός εκκίνησης, συνέχειας και τεχνικής παράδοσης

**Repository:** `diomil73/EKA-REHAB-TIMETABLE`  
**Κύριο branch:** `work/afternoon-medical-scope-20261115`  
**Ημερομηνία σύνταξης:** 2026-11-30 (checkpoint refreshed after both native module install/readback gates)  
**Σκοπός:** Αυτό είναι το πρώτο αρχείο που δίνεται σε κάθε νέα συνομιλία DIOMIL. Είναι οδηγός πλοήγησης και ακριβούς επανεκκίνησης, όχι υποκατάστατο των πρωτογενών τεχνικών αναφορών, των tests ή των native logs.

---

# 1. Πώς χρησιμοποιείται αυτό το αρχείο σε κάθε νέα συνομιλία

Ο χρήστης μπορεί να επισυνάπτει αυτό το αρχείο και να γράφει:

> Συνέχισε το DIOMIL από το SESSION START HERE. Διάβασέ το ολόκληρο και ακολούθησε τις παραπομπές του. Επιβεβαίωσε το πραγματικό GitHub branch HEAD και την κατάσταση CI. Μην επαναλάβεις πράσινα tests χωρίς τεχνικό λόγο. Έλεγξε τι έχει αλλάξει από το checkpoint, ενημέρωσε την εικόνα προόδου και συνέχισε από την επόμενη ασφαλή εργασία. Είμαι [στο κινητό / στον υπολογιστή].

Ο βοηθός οφείλει να:

1. Διαβάσει πρώτα ολόκληρο το παρόν αρχείο.
2. Ανοίξει από το ενεργό branch τις παρακάτω πηγές με τη σειρά της §2. Δεν αρκεί να βασιστεί σε παλιό απόσπασμα συνομιλίας ή σε προηγούμενη περίληψη.
3. Επιβεβαιώσει το πραγματικό GitHub branch HEAD και να ξεχωρίσει:
   - branch HEAD,
   - τελευταίο code/test HEAD,
   - τελευταίο ακριβές CI GREEN,
   - τελευταίο operator-confirmed local PC HEAD.
4. Ελέγξει αν υπάρχουν commits μετά το καταγεγραμμένο checkpoint και αν αυτά αλλάζουν κώδικα, tests ή μόνο τεκμηρίωση.
5. Αναζητήσει το ακριβές επόμενο βήμα στα πιο πρόσφατα handover και master guide sections.
6. Συνεχίσει χωρίς να ζητά επαναλαμβανόμενη άδεια για κάθε μικρή, ασφαλή, αναστρέψιμη ενέργεια στο GitHub. Να σταματά όμως σε πραγματικό safety gate, σε ενέργεια που απαιτεί τοπικό Excel/Windows ή σε επιχειρησιακή απόφαση που ανήκει στον χρήστη.
7. Μετά από κάθε ουσιαστικό checkpoint να ενημερώνει τα κατάλληλα αρχεία συνέχειας, όχι μόνο τη συνομιλία.

**Κρίσιμο:** Ποτέ να μη θεωρεί ότι η ημερομηνία ή το SHA αυτού του αρχείου είναι αυτομάτως η σημερινή κατάσταση. Πρώτα επιβεβαίωση του live repository.

---

# 2. Υποχρεωτική σειρά ανάγνωσης

Όλα τα αρχεία παρακάτω βρίσκονται στον φάκελο `Documentation/`, εκτός αν αναφέρεται διαφορετικά.

| Σειρά | Αρχείο | Γιατί διαβάζεται |
|---|---|---|
| 1 | `DIOMIL_SESSION_START_HERE.md` | Αυτό το αρχείο. Γρήγορη, πλήρης εκκίνηση και τρέχουσα κατεύθυνση. |
| 2 | `DIOMIL_MASTER_CONTINUITY_GUIDE.md` | Κύρια αναλυτική ιστορία, αποφάσεις, απαιτήσεις, checkpoints και παραπομπές. Συνέχιση από την τελευταία ενότητα, κατά το checkpoint §4.288 της 30/11/2026. |
| 3 | `DIOMIL_NEXT_SESSION_HANDOVER.md` | Το πιο πρόσφατο συγκεκριμένο handover: τι έγινε, τι απομένει και ακριβής επόμενη ενέργεια. |
| 4 | `CURRENT_HANDOFF.md` | Αναλυτική τρέχουσα τεχνική κατάσταση και επιμέρους workstreams. |
| 5 | `PROJECT_STATUS.md` | Συνοπτική κατάσταση έργου και πρόσφατα status checkpoints. |
| 6 | `PROJECT_DELIVERY_MASTER_REPORT_20261115.md` | Συγκεντρωτικό μητρώο παραδόσεων, αποδοχών και εκκρεμοτήτων. |
| 7 | `INTEGRATED_TEST_BASELINE_MATRIX_20261115.md` | Ακριβής αντιστοίχιση απαιτήσεων, tests, native evidence και ορίων αποδοχής. |
| 8 | `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md` | Υποχρεωτικό πρότυπο πριν δοθεί οποιαδήποτε εντολή PowerShell. |
| 9 | Εξειδικευμένα runbooks / design docs που παραπέμπουν τα παραπάνω | Διαβάζονται πριν από την αντίστοιχη ενέργεια. |
| 10 | `DAILY_INPUT_RECEIPT_JOURNAL_LINKAGE_AND_RECOVERY_PROPOSAL_20261130.md` | Υποχρεωτικό πριν από κάθε αλλαγή receipt/journal schema, persistence ή recovery. Είναι πρόταση, όχι εξουσιοδότηση. |

Μην επιχειρείς να ανασυνθέσεις όλο το έργο μόνο από τα τελευταία μηνύματα. Τα επιμέρους αρχεία περιέχουν ιστορικό και αποδεικτικά στοιχεία που δεν χωρούν σε μία συνομιλία.

## 2.1 Ποια πηγή υπερισχύει όταν υπάρχει διαφορά

- Για το τι απαιτείται και ποιες αποφάσεις έχουν ληφθεί: master guide και καταγεγραμμένες αποφάσεις.
- Για το ακριβές επόμενο βήμα: νεότερο handover, αφού διασταυρωθεί με το live branch.
- Για το αν ένα test ή native workflow πέρασε: πρωτογενές CI run / log / report στο ακριβές SHA.
- Για το αν μια λειτουργία έγινε αποδεκτή από τον χρήστη: ρητή operator επιβεβαίωση στο αντίστοιχο checkpoint.
- Για το τι υπάρχει σήμερα στον κώδικα: live αρχεία του branch, όχι παλιά περιγραφή.
- Όταν οι πηγές διαφωνούν, μην επιλέγεις σιωπηρά μία. Κατέγραψε τη διαφορά, βρες το νεότερο πρωτογενές στοιχείο και κράτησε safety stop αν δεν λύνεται.

---

# 3. Ταυτότητα έργου και τελικός προορισμός

Το DIOMIL είναι εφαρμογή διαχείρισης προγράμματος και ημερήσιας λειτουργίας κέντρου αποκατάστασης, βασισμένη σε Excel/VBA με Python tooling, ελεγχόμενες συναλλαγές, ιστορικό, προβολές και στατιστικά.

Δεν είναι απλώς ένα αρχείο Excel με κουμπιά. Είναι σύστημα με πολλαπλές πηγές δεδομένων και διαφορετικές απαιτήσεις για:
- recurring πρόγραμμα ασθενών,
- ημερήσια πραγματική λειτουργία,
- θεραπείες και θεραπευτές,
- απουσίες, ακυρώσεις, αντικαταστάσεις και επαναφορές,
- οριστικοποίηση ημερών και ιστορικό,
- στατιστικά θεραπευτών και ασθενών,
- εγγραφή/μεταβολή ασθενών και προγραμμάτων,
- διοικητικές προβολές και αναφορές.

Ο τελικός στόχος είναι ένα πραγματικά λειτουργικό, ασφαλές, συνεκτικό και ελέγξιμο σύστημα. Η ύπαρξη κώδικα, κουμπιών, επιτυχημένων Python tests ή συνθετικών Excel δοκιμών δεν ισοδυναμεί από μόνη της με ολοκληρωμένο λειτουργικό προϊόν.

Οι βασικές αρχές:
1. Να διατηρούνται τα ήδη αποδεκτά λειτουργικά μέρη.
2. Να μην καταστρέφεται η ιστορική/recurring πληροφορία από ημερήσια overlays.
3. Να υπάρχει σαφής πηγή αλήθειας για κάθε δεδομένο.
4. Να γίνεται validation πριν από mutation.
5. Οι πολλαπλές εγγραφές να αποθηκεύονται ατομικά και να επαληθεύονται μετά την εγγραφή.
6. Να υπάρχει rollback όπου έχει σχεδιαστεί, με ειλικρινή αναφορά των ορίων του.
7. Να ξεχωρίζουν αυστηρά source tests, native Excel proof και πραγματική επιχειρησιακή αποδοχή.

---

# 4. Τρέχον σημείο συνέχειας — Patient Program / grouped save

**Αυτό είναι το ενεργό επόμενο engineering workstream που πρέπει να συνεχιστεί πρώτο**, εκτός αν νεότερο live handover αποδεικνύει ότι έχει αλλάξει η προτεραιότητα.

## 4.1 Τι προσπαθούμε να ολοκληρώσουμε

Η φόρμα προγραμματισμού ασθενή υποστηρίζει πλέον πολλαπλές εβδομαδιαίες ομάδες/εγγραφές ανά θεραπεία. Η τελική αποθήκευση όμως δεν έχει ακόμη συνδεθεί με τον νέο native grouped transaction μηχανισμό.

Υπάρχει ξεχωριστό VBA module `PatientProgramTransaction` και μηχανισμός συναλλαγής που επηρεάζει τρεις προβολές/επιφάνειες:
- `PATIENT_PLANNER`
- `PROGRAM_WEEKLY_SLOTS`
- `MASTER_SCHEDULE`

Ο στόχος είναι να αποθηκεύεται ολόκληρο το πρόγραμμα ασθενή με ασφάλεια, χωρίς να απορρίπτονται οι πολλαπλές ομάδες και χωρίς να αλλοιώνονται άσχετες θεραπείες ή άλλοι ασθενείς.

## 4.2 Τι έχει υλοποιηθεί στον κώδικα

Με βάση το checkpoint της 30/11/2026 και το live handover:

- Η φόρμα διατηρεί ordered draft collections για επαναλαμβανόμενες εβδομαδιαίες ομάδες ανά θεραπεία.
- Υπάρχει grouped bridge που μετατρέπει τις ομάδες σε SLOT εγγραφές ανά ημέρα και ακριβή source cell.
- Υπάρχει ρητό πρωτόκολλο CLEAR για διαγραφή συγκεκριμένης θεραπευτικής partition, με PatientID, treatment και SourceCell.
- Το CLEAR επιτρέπεται μόνο ως μέρος μικτής συναλλαγής με τουλάχιστον ένα SLOT. Το CLEAR-only / άδειο συνολικό πρόγραμμα παραμένει αποκλεισμένο μέχρι να εγκριθεί ρητή πολιτική.
- Η φόρμα ξεχωρίζει υπάρχουσες CURRENT ομάδες από νέο κενό draft και δεν πρέπει να ξαναδημιουργεί σιωπηρά ομάδα που αφαιρέθηκε.
- Το UI προστατεύει μη αποθηκευμένες αλλαγές όταν αλλάζει θεραπεία, επιλεγμένη ομάδα, New ή Remove.
- Ο transaction parser ελέγχει PatientID, θεραπεία, ημέρα, ώρα, provider όπου απαιτείται και source cell.
- Ο transaction μηχανισμός ελέγχει επικαλύψεις του ίδιου ασθενή με διάρκεια 45 λεπτών για τις συνήθεις θεραπείες και 30 λεπτών για Ανακλινόμενο. Επιτρέπονται ακριβώς γειτονικά διαστήματα.
- Ο candidate schedule περιλαμβάνει εισερχόμενα SLOT, αμετάβλητες εβδομαδιαίες εγγραφές άλλων θεραπειών και legacy-only εγγραφές του `PATIENT_PLANNER`.
- Η legacy ημερήσια ένδειξη (κενό pattern, `Καθ/να`, `Καθημερινά`, `Καθημερινό`) επεκτείνεται Δευτέρα–Παρασκευή. Γίνονται δεκτές legacy συντομογραφίες ημερών, μεταξύ των οποίων μονόγραμμα Δ και Π.
- Υπάρχουν snapshots και readback για τις τρεις επιφάνειες, καθώς και pre-commit rollback για αποτυχία πριν από το Save.
- Ο μηχανισμός διακρίνει την αποτυχία πριν από το commit από σφάλμα cleanup μετά από επιτυχημένο Save. Μετά από επιτυχημένο Save δεν πρέπει να ισχυριστεί rollback και δεν πρέπει να γίνει τυφλό retry.

## 4.3 Τι έχει αποδειχθεί και τι όχι

### Τελευταία ακριβής source/CI βάση

- Exact executable code/test HEAD: `d4ef34ee7ae889c547e7f41eedc12c39631ca244`.
- GitHub Actions run `46522096891`, 4/4 SUCCESS.
- Windows regression: **3,208 passed / 30 warnings**.
- Ubuntu regression: **3,208 passed / 28 warnings**.
- Synthetic safety: **233 passed σε Windows και 233 σε Ubuntu**.
- Branch HEAD πριν από το τρέχον documentation refresh: `a60b6540522f07eedd8ecf0a0e868061e54b49cd`, documentation-only μετά το executable code/test HEAD.

### Native Excel / UserForm

**GREEN, σε ξεχωριστά disposable workbooks:**
- MASTER renderer native install/save/close/read-only-reopen: 66 unrelated components preserved, 67 μετά το reopen. Output: `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm`.
- PatientProgramTransaction native install/save/close/read-only-reopen: 67 unrelated components preserved, 68 μετά το reopen. Output: `H10_TRANSACTION_NATIVE_RETRY_20261130_231752.xlsm`.
- Και στις δύο δοκιμές το source workbook έμεινε αμετάβλητο, macros disabled κατά το provisioning και δεν γράφτηκαν patient data. Η transaction δεν εκτελέστηκε στο δεύτερο gate.

**PENDING:**
- Οκταπλό native synthetic transaction harness.
- Native UserForm interaction.
- Πλήρης λειτουργική αποδοχή από τον χρήστη.

Το οκταπλό harness εκτελεί συναλλαγές μόνο σε φρέσκα synthetic XLSM με fictional IDs. Δεν δέχεται source workbook και δεν πρέπει να εκτελεστεί σε H10 ή άλλο patient-care workbook.

**Το κουμπί Save παραμένει μη συνδεδεμένο με το νέο transaction. Το grouped Save παραμένει απενεργοποιημένο.** Μην το ενεργοποιήσεις επειδή πέρασαν source tests ή επειδή υπάρχει ο κώδικας.

## 4.4 Επόμενη σειρά ενεργειών

### Από κινητό / cloud / GitHub

1. Επιβεβαίωσε το live branch HEAD.
2. Έλεγξε CI ακριβώς για το `ba722d...` ή για το νεότερο code/test SHA αν έχει προχωρήσει.
3. Αν το CI αποτύχει, διόρθωσε μόνο το πραγματικά επηρεασμένο scope και ξαναέλεγξε το νέο exact HEAD.
4. Κάνε review στον transaction source και στα tests για gaps που μπορούν να κλείσουν χωρίς Excel.
5. Μην επαναλάβεις την προηγούμενη πλήρη regression suite όταν δεν έχει αλλάξει ο σχετικός κώδικας.
6. Ενημέρωσε master guide, handover, status, delivery report και acceptance matrix μετά από ουσιαστικό checkpoint.

### Από τον υπολογιστή του χρήστη

Τα δύο module install/readback gates είναι ήδη GREEN και **δεν πρέπει να επαναληφθούν**. Με κλειστά όλα τα Excel instances:

1. Επιβεβαίωσε branch `work/afternoon-medical-scope-20261115`, clean tracked worktree και fast-forward στο live documentation HEAD.
2. Εκτέλεσε μόνο `Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`.
3. Το harness δημιουργεί από το μηδέν οκτώ synthetic XLSM outputs με fictional IDs, εκτελεί grouped transactions μόνο σε αυτά, κάνει Save/Close/ReadOnly-Reopen και ελέγχει τις τρεις προβολές και το rollback.
4. Διατήρησε όλα τα οκτώ outputs και το πλήρες log. STOP σε οποιοδήποτε SAFETY_STOP ή missing readback.
5. Μόνο μετά από GREEN και review όλων των οκτώ αποτελεσμάτων μπορεί να εξεταστεί η σύνδεση του Save button. Το grouped Save παραμένει disabled μέχρι τότε.

Το synthetic harness δεν δέχεται source workbook και δεν πρέπει ποτέ να εκτελεστεί πάνω σε H10 ή σε workbook με πραγματικά στοιχεία ασθενών.

## 4.5 Ανοιχτά τεχνικά/πολιτικά θέματα του grouped save

- Cross-patient therapist capacity / overlap. Δεν πρέπει να θεωρηθεί λυμένο από τον έλεγχο overlap του ίδιου ασθενή.
- Πολιτική για πρόγραμμα χωρίς καμία θεραπεία (all-program-empty). Παραμένει blocked.
- Failed-Save crash durability. Το in-memory rollback σε pre-commit failure δεν αποδεικνύει ανθεκτικότητα σε crash κατά τη διάρκεια του Save.
- Native UserForm interaction / πραγματική συμπεριφορά των controls.
- Επιβεβαίωση ακριβούς συμβατότητας μεταξύ grouped bridge, legacy reader, weekly slot schema και MASTER renderer.

---

# 5. Άλλα workstreams που δεν πρέπει να χαθούν

Το DIOMIL έχει και άλλες μεγάλες ενότητες. Το grouped Patient Program είναι η άμεση προτεραιότητα, όχι το σύνολο του έργου.

## 5.1 DAILY_INPUT / απουσίες / αντικαταστάσεις / OPERATOR_RESOLUTION

Το daily-input lifecycle είναι χωριστό workstream από το patient-program grouped save.

Στα τελευταία checkpoints υπάρχουν:
- pending decision inventory,
- PENDING_DECISION_INVENTORY phase-report adapter,
- REPLACEMENTS_REOPEN report adapter,
- ξεχωριστή υποχρέωση OPERATOR_RESOLUTION evidence.

Τα report adapters είναι `REPORT_ADAPTER_ONLY`: δεν είναι trusted attestation, δεν εγκρίνουν την επόμενη φάση, δεν ενεργοποιούν Apply και δεν αποδεικνύουν native Excel COM απλώς επειδή το CI χρησιμοποίησε fake/injected native capture.

Στο handover της 30/11 η επόμενη mobile-safe εργασία είχε οριστεί ως OPERATOR_RESOLUTION evidence artifact/reader, δεμένο με exact operation ID, pending inventory digest, resolution mode και target set, και στη συνέχεια ενσωμάτωση με REPLACEMENTS_REOPEN. Πριν συνεχιστεί αυτό το workstream, επιβεβαίωσε αν έχει προχωρήσει νεότερα στο live guide.

Το PC-only H10 schema comparison έχει κλείσει. Μην το επαναλάβεις.

## 5.2 H10 / psychology schema / disposable preview

- Η read-only σύγκριση των τριών frozen H10 candidates ολοκληρώθηκε: 3/3 candidates εξετάστηκαν, schema matches 0.
- Το MASTER είχε τα αναμενόμενα K/L/M headers, αλλά και τα τρία frozen candidates έλειπαν τα ακριβή PATIENT_PLANNER psychology headers.
- Δεν χαρακτηρίστηκε κανένα candidate ως αλλοιωμένο ή κατεστραμμένο. Το αποτέλεσμα ήταν schema-only.
- Υπάρχει disposable psychology schema preview με νέα πεδία και native dropdowns. Η επιτυχία του preview δεν ισοδυναμεί με operational acceptance ή replacement του frozen source.
- Δεν τροποποιούμε frozen workbooks. Διαγνωστικά/preview μόνο σε νέο, μοναδικό disposable output.

Αναλυτικές λεπτομέρειες, hashes, reports και επόμενα βήματα βρίσκονται στο master guide και στο next-session handover.

## 5.3 Ημερήσια λειτουργία, ιστορικό και στατιστικά

Υπάρχουν προηγούμενες native αποδοχές για συγκεκριμένα scopes του daily workflow, history, therapist/patient statistics και H8 dashboard. Αυτές οι επιμέρους αποδοχές δεν σημαίνουν ότι κάθε νέο workstream ή όλη η εφαρμογή είναι ολοκληρωμένα.

Μην επαναλαμβάνεις ήδη πράσινες δοκιμές χωρίς αιτία. Πριν ισχυριστείς ότι κάτι είναι αποδεκτό, βρες την ακριβή αναφορά, artifact, scope και operator acceptance.

## 5.4 Νέες εγγραφές ασθενών / therapists / importer

Υπάρχουν επιμέρους registration και preview backends, αλλά ο πραγματικός importer/admission του ανανεωμένου προγράμματος και η συνολική αποδοχή της διαδικασίας πρέπει να ελέγχονται από τις αντίστοιχες αναφορές. Μην συμπεραίνεις ότι μια φόρμα που εμφανίζεται ή ένα preview που δημιουργείται είναι ολοκληρωμένο production workflow.

---

# 6. Κινητό και υπολογιστής — σαφής κατανομή εργασιών

Ο χρήστης δηλώνει αν βρίσκεται στο κινητό ή στον υπολογιστή. Η δήλωση αυτή αλλάζει το είδος της εργασίας, όχι τον τελικό στόχο.

## 6.1 Όταν ο χρήστης είναι στο κινητό

Να προχωρούν εργασίες που μπορούν να γίνουν με ασφάλεια μέσω GitHub/cloud:
- ανάγνωση και σύγκριση κώδικα,
- έλεγχος commits, branch και CI,
- source-level διορθώσεις,
- Python tests που εκτελούνται στο CI,
- unit/source-contract tests,
- σχεδιασμός και έλεγχος schemas/contracts,
- review συναλλαγών, rollback και validation,
- τεκμηρίωση και ενημέρωση των αρχείων προόδου,
- εντοπισμός κενών και προετοιμασία σαφών PC runbooks.

Να μην ζητείται από τον χρήστη να εκτελεί PowerShell ή να ανοίγει Excel ενώ έχει δηλώσει ότι είναι στο κινητό.

## 6.2 Όταν ο χρήστης είναι στον υπολογιστή

Να αξιοποιείται το τοπικό περιβάλλον Windows/Excel για τις εργασίες που δεν αποδεικνύονται αλλού:
- PowerShell fast-forward και local test execution,
- native Excel COM diagnostics,
- VBA module installation / compile / readback,
- πραγματική εκτέλεση macros σε disposable synthetic workbooks,
- Save/Close/ReadOnly-Reopen,
- native UserForm interaction και οπτικός έλεγχος,
- αποθήκευση και διατήρηση των diagnostic outputs/logs.

Οι εντολές πρέπει να δίνονται σύμφωνα με το `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`. Προτίμησε ένα πλήρες saved `.ps1` ή ένα ολόκληρο block που εκτελείται μονομιάς. Όχι αποσπασματικά try/finally. Κατέγραψε αμέσως κάθε exit code. Αν σπάσει το wrapper, είναι SAFETY STOP, όχι αποτυχία του artifact.

## 6.3 Τι δεν πρέπει να ζητείται άσκοπα

- Να μην επαναλαμβάνονται tests που είναι ήδη GREEN και δεν επηρεάζονται από αλλαγές.
- Να μη ζητείται άνοιγμα Excel για source review που μπορεί να γίνει από GitHub.
- Να μη ζητείται από τον χρήστη να αντιγράψει/δημιουργήσει αρχεία που μπορεί να δημιουργήσει απευθείας ο βοηθός στο GitHub.
- Να μη ζητείται έγκριση για κάθε μικρό ασφαλές βήμα. Να γίνεται αυτόνομη πρόοδος εντός των συμφωνημένων ορίων.
- Να μην παρουσιάζεται μια εργασία ως ολοκληρωμένη αν χρειάζεται ακόμη PC/native proof.

---

# 7. Ασφάλεια και απαγορεύσεις

Αυτά ισχύουν σε κάθε συνομιλία και σε κάθε workstream.

1. **Καμία απευθείας ανάπτυξη πάνω σε frozen ή production workbook.**
2. Κάθε preview/diagnostic workbook δημιουργείται σε νέο, μοναδικό path. Ποτέ overwrite.
3. Πριν και μετά από read-only έλεγχο επαληθεύονται τα source hashes όπου το απαιτεί το runbook.
4. Διατηρείται το `xl/vbaProject.bin` και ελέγχεται η σημασιολογική διατήρηση VBA όπου προβλέπεται.
5. Τα macros απενεργοποιούνται στα source-only/read-only diagnostics. Εξαίρεση υπάρχει μόνο για το ρητά απομονωμένο synthetic native harness, σε φρέσκα synthetic-only workbooks.
6. Δεν ανοίγεται πραγματικό workbook ασθενών σε synthetic execution harness.
7. Δεν ενεργοποιείται Gate 2, Apply/Restore ή production save path χωρίς την ακριβή έγκριση και τα αποδεικτικά gates που ορίζει το αντίστοιχο contract.
8. Δεν αλλάζει η πολιτική all-program-empty ή άλλος κλινικός/λειτουργικός κανόνας με τεχνική υπόθεση.
9. Δεν συγχέονται τα statuses:
   - **SOURCE/PYTHON GREEN:** πέρασαν τα συγκεκριμένα source tests.
   - **CI GREEN:** πέρασε το ακριβές workflow στο ακριβές SHA.
   - **NATIVE EXCEL GREEN:** πέρασε η πραγματική δοκιμή native Excel στο δηλωμένο scope.
   - **OPERATIONAL ACCEPTANCE:** ο χρήστης επιβεβαίωσε την πραγματική λειτουργία στο συγκεκριμένο artifact/scope.
10. Ένα SAFETY_STOP σημαίνει ότι σταματά η συγκεκριμένη αλυσίδα ενεργειών. Δεν παρακάμπτεται με retry ή με αλλαγή του αναμενόμενου αποτελέσματος.
11. Αποτυχημένο diagnostic output διατηρείται για επιθεώρηση. Δεν διαγράφεται επειδή απέτυχε.
12. Μετά από επιτυχημένο Save δεν δηλώνεται rollback χωρίς πραγματική απόδειξη. Αν το αποτέλεσμα του Save είναι αμφίβολο, δεν γίνεται τυφλή επανάληψη.

---

# 8. Κανόνες για tests και αποδεικτικά στοιχεία

Για κάθε test/diagnostic καταγράφονται:
- ακριβές command ή workflow,
- exact code/test SHA,
- λειτουργικό σύστημα και περιβάλλον,
- αριθμός passed/failed/skipped/warnings,
- exit code / workflow conclusion,
- τι ακριβώς αποδεικνύει,
- τι ρητά δεν αποδεικνύει,
- path και hash output όπου υπάρχει.

Δεν αρκεί να γραφτεί «τα tests πέρασαν». Πρέπει να ξέρουμε ποια tests, σε ποιο SHA και για ποιο scope.

### Πολιτική επανάληψης

- Αν δεν άλλαξε ο σχετικός κώδικας και υπάρχει ακριβές GREEN, μην επαναλαμβάνεις την ίδια suite.
- Αν άλλαξε κώδικας που επηρεάζει συγκεκριμένο test group, εκτέλεσε πρώτα το μικρότερο κατάλληλο group.
- Αν άλλαξε κοινό contract ή ευρύς μηχανισμός, εκτέλεσε την απαιτούμενη ευρύτερη regression suite.
- Για κάθε νέο SHA, μην επαναχρησιμοποιείς το CI ενός προηγούμενου SHA.
- Ένα CI synthetic safety job δεν είναι native Excel execution εκτός αν το workflow εκτέλεσε πράγματι native Excel και το αποδεικνύει.

---

# 9. Πώς πρέπει να ενημερώνεται η τεκμηρίωση

Μετά από κάθε ουσιαστικό checkpoint, ενημέρωσε ανάλογα:

1. `DIOMIL_MASTER_CONTINUITY_GUIDE.md`: αναλυτικό, χρονολογημένο checkpoint με αιτιολόγηση, κώδικα, tests, αποδεικτικά και όρια.
2. `DIOMIL_NEXT_SESSION_HANDOVER.md`: σύντομη αλλά πλήρης οδηγία για την αμέσως επόμενη συνεδρία.
3. `CURRENT_HANDOFF.md`: ακριβής τρέχουσα τεχνική κατάσταση.
4. `PROJECT_STATUS.md`: status ανά workstream.
5. `PROJECT_DELIVERY_MASTER_REPORT_20261115.md`: τι παραδόθηκε και τι όχι.
6. `INTEGRATED_TEST_BASELINE_MATRIX_20261115.md`: ακριβής συσχέτιση requirement / implementation / evidence / acceptance.

Το παρόν `DIOMIL_SESSION_START_HERE.md` ενημερώνεται όταν αλλάζει:
- η βασική προτεραιότητα,
- το επόμενο ακριβές βήμα,
- τα κύρια safety gates,
- η σειρά ανάγνωσης,
- η κατανομή mobile/PC,
- ή τα κρίσιμα στοιχεία branch / code-test / CI baseline.

Μην αντιγράφεις ολόκληρο το ιστορικό σε όλα τα αρχεία. Κάθε αρχείο έχει ρόλο. Οι παραπομπές πρέπει να είναι ακριβείς.

---

# 10. Πρότυπο αναφοράς προόδου σε κάθε συνεδρία

Στην αρχή της εργασίας ο βοηθός πρέπει να μπορεί να συμπληρώσει:

- **Live branch HEAD:**
- **Code/test HEAD:**
- **Τελευταίο exact-HEAD CI GREEN:**
- **CI status νεότερου SHA:**
- **Local PC HEAD:** operator-confirmed / not confirmed
- **Τρέχον workstream:**
- **Τελευταίο επιβεβαιωμένο checkpoint:**
- **Τι έχει γίνει από τότε:**
- **Τι δεν έχει αποδειχθεί:**
- **Επόμενη ενέργεια κινητού/cloud:**
- **Επόμενη ενέργεια PC/native:**
- **Tests που δεν πρέπει να επαναληφθούν:**
- **Safety gates / αποφάσεις που εκκρεμούν:**

Αν κάποιο πεδίο δεν είναι γνωστό, γράψε «ΜΗ ΕΠΙΒΕΒΑΙΩΜΕΝΟ». Μην το συμπληρώνεις με εικασία.

---

# 11. Ακριβής εκκίνηση από το checkpoint 30/11/2026

Στο checkpoint που οδήγησε στη δημιουργία αυτού του αρχείου:

1. Το ενεργό engineering θέμα είναι η ασφαλής ολοκλήρωση της αποθήκευσης grouped Patient Program.
2. Το source/code snapshot `ba722d602b245523951e710c98ddd5e87b174ef1` περιλαμβάνει το legacy-only PATIENT_PLANNER overlap guard και το οκταπλό synthetic native harness.
3. Ο stale source-contract test διορθώθηκε στο code/test HEAD `a3912e1c5f0acbf60fd1c6b547fa28050b65b3f3` χωρίς αλλαγή VBA implementation. Exact-HEAD CI run `46450118539`: 4/4 SUCCESS; Windows 3,176 passed / 30 warnings; Ubuntu 3,176 passed / 28 warnings; synthetic safety 233 ανά OS.
4. Δημιουργήθηκε το OPERATOR_RESOLUTION artifact/reader στο code/test HEAD `88ccdc819bf37a404691e8547bc6b7d9b5f26825`. Exact-HEAD CI run `46452119076`: 4/4 SUCCESS; Windows 3,193 passed / 31 warnings; Ubuntu 3,193 passed / 28 warnings; synthetic safety 233 ανά OS.
5. Το τρέχον branch έχει επιπλέον documentation-only commits μετά το code/test HEAD. Επιβεβαίωσε live branch HEAD στην αρχή της επόμενης συνεδρίας.
6. Το grouped transaction παραμένει εκτός του κουμπιού Save.
7. Δεν έχει ολοκληρωθεί η native Excel εκτέλεση των τριών PC gates.
8. Τοπικό PC HEAD δεν έχει επιβεβαιωθεί μετά τα νεότερα cloud commits.
9. Δεν έχει γίνει παραγωγική εγγραφή ή αλλαγή σε πραγματικά δεδομένα ασθενών από το grouped transaction workstream.
10. OPERATOR_RESOLUTION artifact/reader έχει ενσωματωθεί στο REPLACEMENTS_REOPEN adapter. Το adapter ελέγχει exact operation/inventory binding και rechecks SHA-256 μετά το native capture, και αποθηκεύει ξεχωριστό OPERATOR_RESOLUTION report με `INDETERMINATE` δίπλα στο REPLACEMENTS_REOPEN report.
11. Code/test HEAD `740875cd34d1ea8cebf9a0cf7dee426a9d4079a8`; CI run `46455405424`, 4/4 SUCCESS: Windows 3,197 passed / 29 warnings, Ubuntu 3,197 passed / 31 warnings, synthetic safety 233 ανά OS.
12. Τα δύο reports παραμένουν μη εξουσιοδοτικά: OPERATOR_RESOLUTION `NOT_IMPLEMENTED`, REPLACEMENTS_REOPEN `REPORT_ADAPTER_ONLY`. Οι synthetic tests κάνουν mock το native capture. Δεν έχει γίνει native Excel acceptance, phase receipt/journal integration, Apply/Restore ή Gate 2.
13. Το receipt codec δέχεται μόνο `VERIFIED` success receipts. Προστέθηκε test ότι OPERATOR_RESOLUTION `INDETERMINATE` δεν μπορεί να προαχθεί σε success receipt. Code/test HEAD `f890a0d312c1686beb24e36da5edc0b76fba3982`; run `46456086835`, 4/4 SUCCESS: Windows 3,198 passed / 29 warnings, Ubuntu 3,198 passed / 31 warnings, synthetic safety 233 ανά OS.
14. Επόμενο mobile-safe βήμα: read-only audit της αλυσίδας πολλαπλών receipts για μία μετάβαση και της προέλευσης του trusted verifier registry/attestation. Μην αλλάξεις το success-only receipt invariant και μην μετατρέψεις το INDETERMINATE σε VERIFIED.
15. Η επόμενη αλυσίδα από PC παραμένει MASTER renderer disposable readback, isolated PatientProgramTransaction install/save/close/read-only-reopen και μετά το οκταπλό synthetic native harness.
16. Δημιουργήθηκε το read-only proposal `DAILY_INPUT_RECEIPT_JOURNAL_LINKAGE_AND_RECOVERY_PROPOSAL_20261130.md`. Το multi-evidence receipt bundle είναι structural GREEN, αλλά το journal δεν αποθηκεύει locator/digest του bundle. Η πρόταση συγκρίνει journal payload v2 με ξεχωριστό index, ορίζει manifest, PREPARED/legacy migration boundary και crash-state table. Option A είναι recommendation only, όχι απόφαση ή υλοποίηση. Δεν άλλαξε schema/VBA/writer/Apply.
17. Τελευταίο code/test baseline πριν την πρόταση: `b57d36f04e30579cc7464d3490eea7a56f10e7af`, run `46461929505`, 4/4 SUCCESS, Windows/Ubuntu 3,203 passed, synthetic safety 233 ανά OS. Branch HEAD πριν την πρόταση: `b15c5cc037005f365e791756eacaa688dac81e10`, run `46462910961`, 4/4 SUCCESS, Windows/Ubuntu 3,203 passed.
18. Η πρόταση/τεκμηρίωση ελέγχθηκε στο exact HEAD `6443c4d9e0c1f67cade14c1f567e8f006152bd8e`, run `46463880279`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings, Ubuntu 3,203 passed / 28 warnings, synthetic safety και στα δύο OS. Οι αλλαγές ήταν documentation-only.
19. Επόμενο mobile βήμα: review του bundle manifest, pointer fields, PREPARED revision 0 και legacy history. Καμία υλοποίηση schema πριν από ξεχωριστή έγκριση σχεδιασμού. Η trust-root/key custody απόφαση παραμένει στον διαχειριστή.
20. Η δεύτερη ανασκόπηση της πρότασης βρήκε δύο επιπλέον κενά που καταγράφηκαν στο proposal commit `2177337cd3874ff93039a8e7d3a311d2b5eae2a5`: (α) PREPARED revision 0 χρειάζεται ξεχωριστό genesis bundle validator, (β) receipt v1 δεν δένει phase report και attestation. Μελλοντικό receipt v2 πρέπει να δένει report locator/hash και attestation locator/hash. Ο σημερινός validator παραμένει structural-only και δεν επιτρέπει θετική απόδειξη.
21. Η αναθεωρημένη πρόταση πέρασε documentation exact-HEAD CI στο `070ea2bc3206bed004aabb80618d9a3e8c68a052`, run `46464712652`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings, Ubuntu 3,203 passed / 28 warnings, synthetic safety και στα δύο OS. Δεν άλλαξε κώδικας.

Αυτά είναι ιστορικά στοιχεία του checkpoint, όχι αιώνια τρέχουσα κατάσταση. Πριν από κάθε συνέχιση πρέπει να επιβεβαιώνονται ξανά στο GitHub και στα νεότερα handover files.

---

# 12. Τι σημαίνει «συνεχίζουμε»

Ο στόχος κάθε νέας συνομιλίας δεν είναι να ξανασυζητάμε τι κάναμε. Είναι να προχωράμε από το τελευταίο αποδεδειγμένο σημείο.

Ο βοηθός πρέπει να:
- διαβάζει τις πηγές,
- ελέγχει το πραγματικό repository,
- ξεχωρίζει γεγονότα από υποθέσεις,
- εντοπίζει το επόμενο ασφαλές βήμα,
- εκτελεί αυτόνομα ό,τι μπορεί να γίνει στο cloud,
- προετοιμάζει ακριβείς PC εργασίες όταν απαιτούνται,
- αποφεύγει άσκοπες επαναλήψεις,
- ενημερώνει την τεκμηρίωση,
- και αναφέρει καθαρά τι προχώρησε και τι παραμένει ανοιχτό.

**Δεν δηλώνουμε πρόοδο επειδή γράψαμε κώδικα. Δηλώνουμε πρόοδο όταν υπάρχει συγκεκριμένο, επαληθεύσιμο αποτέλεσμα και ξέρουμε ακριβώς ποιο είναι το επόμενο βήμα.**

## 2026-11-30 — Multi-evidence receipt chain checkpoint

The transaction receipt codec now includes `validate_transition_receipt_bundle()`. It derives the complete evidence obligations from the legal transition and requires exact one-to-one coverage in canonical order. It rejects missing/extra/reordered/duplicate receipts, duplicate artifact locators, broken predecessor links and modified evidence bytes. For PENDING_OPERATOR_DECISION -> REPLACEMENTS_RESOLVED, the order is OPERATOR_RESOLUTION then REPLACEMENTS_REOPEN.

Exact code/test HEAD `b57d36f04e30579cc7464d3490eea7a56f10e7af`; run `46461929505`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety 233 per OS.

Non-authorizing boundary remains: verifier registry trust, cryptographic attestation, OPERATOR_RESOLUTION verifier implementation, receipt persistence and journal integration are not implemented. Do not infer Apply/Restore or Gate 2 permission from this result.

Next mobile-safe step: review the trusted-verifier attestation deployment design and identify the specific decisions that cannot be made without administrator input. PC-only native Excel tasks remain unchanged.

## 2026-11-30 — Trusted verifier boundary review

Read the current attestation design and tests. The attestation claim is untrusted metadata only; `require_trusted_verifier_attestation()` always denies. Current phase-verifier registry: 5 REPORT_ADAPTER_ONLY, 5 NOT_IMPLEMENTED, zero IMPLEMENTED. The multi-evidence receipt bundle validator is structural only and does not authenticate the verifier registry or receipt producer.

Administrator decisions still needed before production trust: key custody/trust root, approved verifier build/release provenance, separation of operator/verifier/signer duties, trusted time and revocation/replay/offline policy, and Windows deployment/retention controls. Do not select or generate keys independently.

Next mobile-safe audit: journal-to-receipt durable linkage and crash/recovery, read-only first. Current journal rows have no receipt-bundle digest field; do not modify the journal schema or add a writer before a separate design. PC-only native Excel tasks remain unchanged.

## 2026-11-30 — Journal-to-receipt linkage audit result

Read-only inspection confirmed that the journal has five columns and no receipt-bundle digest in its row payload. The native worksheet appender stages one row without saving and requires a larger rollback-aware transaction. VBA only persists PREPARED; Apply remains explicitly disabled. The transition tool emits a read-only proposal with required evidence kinds, not receipts. No receipt orchestrator, durable receipt store or crash-recovery executor exists in the inspected path.

The structural receipt-bundle validator is not yet journal-integrated. A future design must bind each journal revision to the exact complete receipt bundle, either by journal payload/schema extension or a separately protected append-only receipt index with an equally strong pointer. No choice or code/schema/VBA change has been made.

Next: draft a read-only linkage proposal and crash-state transition table. Keep all write paths and Apply disabled.


## 2026-11-30 — MASTER native drift diagnostic refinement (latest checkpoint)

- Live branch HEAD: `dee353ea2938f165492c9c943cafeb4e47265ce6`.
- Exact-HEAD GitHub Actions run `46509905695`: 4/4 SUCCESS. Windows 3,203 passed / 31 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety SUCCESS on both OS.
- The previous PC MASTER diagnostic stopped before Save on six unrelated VBA component source mismatches. No components were added/missing; source_unchanged=YES. The operator's read-only inventory showed 66 components and byte-identical source/output (SHA-256 `ab6071296d958fe408c6ab73659886903d2d78e75c34a3253c901325d7510676`). This does not explain the in-memory COM source mismatch.
- Improved the diagnostic to report privacy-safe per-component line/hash/Unicode mismatch signatures without exposing VBA code or weakening the integrity gate.
- The first CI attempt found one stale source-contract assertion; corrected it. Final exact-HEAD CI is GREEN. No production VBA change.
- **Next PC action:** clean-worktree check, fast-forward to the exact HEAD above, rerun only the MASTER native diagnostic against the approved disposable H10 source with a new output filename. Keep macros disabled and preserve both source and previous failed output.
- Do not proceed to the isolated PatientProgramTransaction install or eight-output native harness until the MASTER gate is resolved. No operational workbook, Gate 2, Apply/Restore or grouped Save authorization.
- Do not repeat the read-only 66-component inventory or the 3,203-test regression suite absent a new code change affecting their scope.


## 2026-11-30 — Latest MASTER drift classification checkpoint

- Verified exact branch HEAD `53f8969c60f4dea226fe23e5515556014f65bc3a`; CI run `46510737213` 4/4 success.
- Windows and Ubuntu full regression each 3,203 passed (31 and 28 warnings respectively); synthetic safety 233 passed on each OS.
- PC diagnostic found six unchanged-inventory VBA components with same line counts/line lengths; first mismatch in each was lowercase t (U+0074) versus uppercase T (U+0054). Source unchanged; preserved output byte-identical to source (SHA-256 `ab6071296d958fe408c6ab73659886903d2d78e75c34a3253c901325d7510676`).
- Added full-source `casefold_equivalent=True/False` classification to the diagnostic. This does not relax exact comparison or permit Save. CI is GREEN.
- **Next PC action:** pull exact HEAD and rerun only MASTER native diagnostic against the approved disposable H10 source with a new output name. Preserve prior outputs; macros disabled. Review casefold result. Do not repeat inventory/regression.
- No operational workbook, grouped Save, transaction module, eight-output harness, Gate 2 or Apply/Restore authorization.


## 2026-11-30 — Latest MASTER native diagnostic checkpoint

- PC diagnostic confirmed all six unrelated VBA source differences were casefold-equivalent; no component additions/removals, source unchanged, and failed output byte-identical to source (SHA-256 `ab6071296d958fe408c6ab73659886903d2d78e75c34a3253c901325d7510676`).
- Implemented a lexical VBA source comparator: normalize code-token casing only; preserve string literals and apostrophe/Rem comments exactly. Applied before Save and after read-only reopen. Inventory and non-case differences remain fail-closed. MASTER renderer's own source readback remains exact.
- Tests cover code casing, strings and both comment forms.
- Exact HEAD `676f849697d3cbc29cb282ada30b539bb6b47f99`, Actions run `46511486004`: 4/4 success. Regression 3,205 passed on Windows (30 warnings) and Ubuntu (28 warnings); synthetic safety passed both.
- **Next PC action:** clean-worktree check, fast-forward to exact HEAD, rerun only MASTER native diagnostic against approved disposable H10 source with new output name. Preserve previous outputs; macros disabled. If GREEN, proceed to isolated PatientProgramTransaction native install/readback gate.
- No patient-care workbook, grouped Save, eight-output harness, Gate 2, Apply/Restore or operational transaction authorization.
- Do not repeat inventory or regression absent a new change affecting their scope.


## 2026-11-30 — MASTER renderer readback diagnostic repair

- Latest exact code/test HEAD: `5bbc6f8c3b85ddd7ef02ad5d25cf020366d9ca06`; GitHub Actions run `46512529232` 4/4 SUCCESS.
- Regression: Windows 3,206 passed / 30 warnings; Ubuntu 3,206 passed / 31 warnings. Synthetic safety passed on both OS.
- PC native run at prior HEAD accepted all six unrelated VBA code-case normalizations while preserving strings/comments, then stopped at the MASTER renderer's own source readback. Source remained unchanged; no Save occurred.
- Code inspection found the expected source was trimmed with `rstrip("\\n")` (literal backslash+n) rather than `rstrip("\n")` (newline). Corrected both pre-save and post-reopen checks. Updated stale source-contract test. No production VBA or workbook change.
- **Next PC action:** clean tracked worktree, fast-forward to `5bbc6f8c3b85ddd7ef02ad5d25cf020366d9ca06`, rerun only MASTER native diagnostic against approved disposable H10 source with a new output filename. Macros disabled; preserve previous outputs. Do not repeat inventory or 3,206 regression.
- If MASTER gate passes, proceed to isolated PatientProgramTransaction native install/readback. No eight-output harness before prerequisites; no operational workbook, grouped Save, Gate 2 or Apply/Restore authorization.


## 2026-11-30 — MASTER renderer native install/readback GREEN

- PC native MASTER diagnostic passed: unrelated VBA code-case normalization accepted with strings/comments preserved; MASTER renderer source readback passed before save and after read-only reopen.
- Preserved unrelated VBA components: 66; components after reopen: 67.
- Original source unchanged; macros disabled during provisioning; no patient data written; renderer not invoked.
- Successful disposable source: `Excel/previews/H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm`.
- Exact code/test HEAD `5bbc6f8c3b85ddd7ef02ad5d25cf020366d9ca06`, Actions run `46512529232`: 4/4 success. Windows 3,206 passed / 30 warnings; Ubuntu 3,206 passed / 31 warnings; synthetic safety passed both OS.
- **Next PC action:** use the successful MASTER disposable output as source for the isolated `Python/tools/diagnose_patient_program_transaction_native.py`, writing to a distinct fresh timestamped output. This installs only `PatientProgramTransaction`, saves/closes/reopens read-only and does not invoke it or write patient data. Macros disabled. Preserve all prior outputs. Do not run the synthetic eight-output harness until this gate passes.
- Grouped Save remains disabled. No native transaction/rollback, visual render or operational acceptance; Gate 2 and Apply/Restore remain closed.


## 2026-11-30 — Transaction native install gate stopped; lexical comparison repair under CI

- PC attempt on source `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm` stopped before Save. No component additions/removals; source drift reported for five components. Source unchanged. Failed disposable output retained: `H10_TRANSACTION_NATIVE_20261130_230944.xlsm`, SHA-256 `38a70fe0025d8e3336a1f6d40e88de822a7313fe512134ecaa416e8fa6b961c3`. No patient data or transaction invocation.
- Root issue: transaction native diagnostic still used strict raw VBA source equality, unlike the already proven MASTER diagnostic. Reused the MASTER lexical comparator for unrelated component comparisons and transaction module readback before Save and after reopen. Executable code casing may normalize only; strings and both comment forms remain exact; structural and non-case changes remain fail-closed.
- Test-inclusive HEAD: `876a004b901bd6784ae97079bd2b042a35f985c9`, Actions run `46514051402`. Synthetic safety jobs passed; full Windows/Ubuntu regression jobs were still running when recorded. Wait for 4/4 success.
- **Next PC action after exact-HEAD CI GREEN:** rerun only `diagnose_patient_program_transaction_native.py` using successful MASTER disposable preview as source and a fresh output. Preserve prior outputs; macros disabled; no patient data; no transaction invocation.
- Do not repeat MASTER native gate, 66-component inventory or 3,206-test suite. Grouped Save remains disabled; eight-output synthetic harness remains downstream. Gate 2 and Apply/Restore remain closed.


## 2026-11-30 — Transaction lexical-comparison repair CI GREEN

- Exact code/test HEAD `bca66cd6bcf54b0154f6c7d6a638f10d8b481e49`, Actions run `46514246217`: **4/4 SUCCESS**.
- Windows regression: 3,207 passed / 29 warnings.
- Ubuntu regression: 3,207 passed / 31 warnings.
- Synthetic safety: 233 passed on Windows and 233 on Ubuntu.
- The lexical VBA comparator repair in the transaction native diagnostic and its source-contract tests passed exact-HEAD CI.
- **Next PC action:** after clean tracked worktree and branch check, pull latest branch HEAD and rerun only `Python/tools/diagnose_patient_program_transaction_native.py`. Use `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm` as source and a fresh distinct output. Macros disabled; preserve previous failed output. No patient data or transaction invocation.
- If GREEN, proceed to the separate eight-output synthetic native transaction harness. Do not repeat MASTER native gate or full regression.
- Grouped Save remains disabled. No native transaction/rollback acceptance, patient-care workbook, Gate 2, Apply/Restore or operational authorization.


## 2026-11-30 — Both native module install/readback gates GREEN

- Exact code/test HEAD `bca66cd6bcf54b0154f6c7d6a638f10d8b481e49`, Actions run `46514246217`: 4/4 SUCCESS. Windows 3,207 passed / 29 warnings; Ubuntu 3,207 passed / 31 warnings; synthetic safety 233 per OS.
- MASTER renderer native install/readback GREEN: 66 unrelated VBA components preserved, 67 after reopen; source unchanged; macros disabled; no patient data; renderer not invoked. Output `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm`.
- PatientProgramTransaction native install/readback GREEN: 67 unrelated components preserved, 68 after reopen; source unchanged; macros disabled; no patient data; grouped transaction not invoked. Output `H10_TRANSACTION_NATIVE_RETRY_20261130_231752.xlsm`.
- **Next PC action:** with all Excel windows closed, run only the eight-output from-scratch synthetic native harness `Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`. It does not accept a source workbook; it creates eight XLSM candidates with fictional patients and invokes the transaction only in those candidates. Preserve all outputs/logs; stop on any failure.
- Do not repeat either native module install/readback gate or the full regression. Grouped Save remains unwired/disabled. Native UserForm acceptance, cross-patient therapist capacity, all-program-empty policy and failed-Save crash durability remain unresolved.
## 2026-11-30 — Excel numeric time serial correction and exact-HEAD CI GREEN

- Exact current code/test HEAD: `d4ef34ee7ae889c547e7f41eedc12c39631ca244`; GitHub Actions run `46522096891`: **4/4 SUCCESS**.
- Full regression: Windows **3,208 passed / 30 warnings**; Ubuntu **3,208 passed / 28 warnings**. Synthetic safety jobs passed on Windows and Ubuntu.
- Corrected `PatientProgramTransaction` legacy `PATIENT_PLANNER` mirror readback to validate numeric Excel time serials with `TxIsValidTimeValue` and compare the normalized time with `TxCoerceTimeValue`. This addresses the observed Excel `.Value` type `Double` for 08:00 (`0.333333333333333`), which VBA `IsDate` rejected.
- Corrected source-contract tests to avoid substring false positives (`TimeValue(rawTime)` matching inside `TxIsValidTimeValue(rawTime)`) and to assert the actual continued `Or _` validation condition. The previous CI failure was an assertion-shape issue, not a native transaction runtime failure.
- Both native module install/readback gates remain GREEN and are not to be repeated. MASTER renderer output: `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm`; transaction module output: `H10_TRANSACTION_NATIVE_RETRY_20261130_231752.xlsm`.
- **Next PC action:** with every Excel window closed and the latest branch pulled, run only `python Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>` from PowerShell. Use a new timestamped output folder; capture the complete log and exit code. This creates eight XLSM candidates from scratch with fictional patient IDs and executes transactions only in those candidates. It accepts no source workbook. Preserve all outputs; stop on any `SAFETY STOP` or nonzero exit.
- Do not repeat the two native install/readback gates or the full 3,208-test regression. Grouped Save remains unwired/disabled pending successful native harness and subsequent UserForm/operational gates. No patient-care workbook transaction is authorized.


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


## 2026-12-01 — Interval-aware recurring therapist conflict primitive

Added and CI-verified the isolated helper `find_recurring_therapist_interval_conflicts()` plus five focused tests. It checks cross-patient overlap by normalized provider, intersecting weekdays and 45/30-minute intervals; touching endpoints are allowed. Exact-HEAD run `46688845213`: 4/4 SUCCESS, Windows 3,213 passed / 31 warnings, Ubuntu 3,213 passed / 31 warnings.

It is not integrated into the bridge/UserForm/native transaction and does not build the effective all-patient schedule or implement shared-slot/capacity policy. Keep Grouped Save disabled. See Master Guide §4.291. No workbook/VBA/patient-care change.


## 2026-12-01 — Midnight boundary and provider-role caveat

Exact code HEAD `afd975e1d4bb5deb8191d4ff2be274ea7a7c6726`, CI run `46689840693`: 4/4 SUCCESS; Windows 3,216 passed / 30 warnings, Ubuntu 3,216 passed / 28 warnings. The recurring-conflict test module contains 11 tests in total: four pre-existing exact-start-time tests and seven interval-aware tests covering partial overlap, endpoints, duration, same-patient exclusion, bad duration, weekday separation and provider-name normalization.

Important: the helper compares every nonblank provider label in the entries supplied. Source contract says optional Εργο/Λογο/Ψυχ names are display metadata and not solver-owned therapist reservations; do not integrate by passing every populated provider field. Provider-role-specific effective schedules and shared-slot authorization are still required. Ανακλινόμενο's 30-minute duration does not establish physiotherapist ownership. Grouped Save remains disabled. See Master Guide §4.292.


## 2026-12-01 — Latest live checkpoint after interval hardening

Live documentation HEAD: `8ab6fa7cb210f2bc830ef29974d0dee796d28c31`; documentation-only exact-HEAD CI run `46690253656`: **4/4 SUCCESS**. The latest executable code/test HEAD is `afd975e1d4bb5deb8191d4ff2be274ea7a7c6726`; exact-HEAD CI run `46689840693`: **4/4 SUCCESS**. Windows full regression: **3,216 passed / 30 warnings**; Ubuntu: **3,216 passed / 28 warnings**; both synthetic safety jobs SUCCESS.

The recurring-conflict test module contains 11 tests in total, including seven interval-aware tests. No midnight-crossing rule is included. It remains intentionally unintegrated. The provider-role caveat in Master Guide §4.292 is mandatory: optional Εργο/Λογο/Ψυχ provider names are display metadata and must not be passed as exclusive physiotherapist reservations. The caller must construct provider-specific effective schedules and apply an explicit shared-slot policy first.

The last PC snapshot remains local HEAD `fdba7c7190ec3638493b4a1031f7e9bfe28e1051`, with no tracked modifications and untracked forensic backups/previews/logs to preserve. Current GitHub comparison: **22 commits ahead, 0 behind**, 12 changed tracked paths. The safe fast-forward block in this file dynamically checks all incoming paths against ordinary and ignored untracked paths, and must be used instead of the earlier empty-worktree preflight. Do not clean, stash, reset or delete any local artifacts.

Next PC-only action after sync: eight-output synthetic native transaction harness. Do not repeat the two native module installation/readback gates or the 3,216-test regression. Grouped Save remains disabled; no patient-care transaction, Gate 2 or Apply/Restore is authorized.


## 2026-12-01 — Midnight rule withdrawn after requirements review

Removed the unsupported midnight-crossing guard from `recurring_conflicts.py` and removed its dedicated test. The centre's appointment schedule is bounded by actual operating hours; no approved DIOMIL requirement calls for cross-midnight appointments. Existing interval-overlap behaviour for valid daytime appointments is unchanged. Previous 3,216-test CI result predates this correction and must not be reported as validation of the corrected HEAD. Await exact-HEAD CI. See Master Guide §4.293. No workbook/VBA/patient-care data changed.


## 2026-12-01 — Provider ownership reconciliation and exact live CI

The midnight restriction removal is now verified: executable code/test HEAD `6b6f6953c29fbb0fb3d764633f145f128a62cc27`, exact CI `46692391925` 4/4 SUCCESS. The live documentation HEAD is `5776c3b75a26602379e8f23840135dafc33a4e64`, exact CI `46692575785` 4/4 SUCCESS. No passed-test count is asserted because it was not extracted; the previous 3,216 count predates the correction.

A read-only source audit found that automatic solver provider ownership is ΦΘ only, while persisted grouped weekly storage requires providers for both ΦΘ and Ρομποτικό. Robot's persisted provider reservation meaning is unresolved. Εργο/Λογο/Ψυχ optional labels remain display metadata; Ανακλινόμενο's duration does not establish provider ownership. Do not integrate the generic interval helper until the Robot resource rule and exact shared-slot authorization are explicit. See Master Guide §4.294 and `PROVIDER_ROLE_CONTRACT_RECONCILIATION_20261201.md`.

Mobile: no further safe operational code change on this provider-conflict path until the rule is resolved. PC: use the exact safe fast-forward block, then only the eight-output synthetic native harness in fresh output directory with Excel closed. Preserve all untracked evidence. Grouped Save remains disabled; no Gate 2 or Apply/Restore.


## 2026-12-01 — Fresh-directory hardening of pending eight-output native harness

**Mobile-safe code/test scope:** The synthetic native transaction harness previously called `output.mkdir(parents=True, exist_ok=True)`. That allowed starting a new eight-output attempt inside an existing diagnostic directory and interleaving its files with preserved forensic outputs. The implementation now uses `exist_ok=False`, requiring a genuinely new directory before any native Excel instance or candidate is created. Existing empty and populated directories both fail closed; no cleanup, overwrite or deletion is performed. Two narrow source/Python tests verify rejection and preservation of a prior XLSM evidence marker. No VBA, clinical data or workbook changed.

**Evidence boundary:** CI for this new executable/test commit must be verified on its exact SHA; older 3,215/OS is an earlier code baseline, not proof of this change. The two native module installation/readback gates remain GREEN and are not to be repeated. The eight-output native harness itself remains PC-only and PENDING. From PC, supply a **non-existing directory**, do not pre-create it. The script creates the directory once and retains every generated result. Grouped Save remains disabled; no patient-care transaction, Gate 2 or Apply/Restore authorized.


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


## 2026-12-01 — First native grouped transaction attempt stopped on VBA source readback mismatch

**Exact code/test HEAD:** `c0a43d2e6850d4ee90e6262893b1c7925a421430`. Exact GitHub Actions run `46715816116`: **4/4 SUCCESS**. Windows full regression: **3,224 passed / 30 warnings**; Ubuntu: **3,224 passed / 31 warnings**; both synthetic safety jobs SUCCESS. This CI validates the Python diagnostic/inspector and its tests only; it is not native Excel COM acceptance.

**PC native attempt:** safe fast-forward to documentation HEAD `b7fdfe7cb1b81154353fd9744afa1a68a2340e31` completed with 19 incoming tracked paths, 57 preserved untracked paths, zero path collisions. The first eight-output native harness invocation created its fresh output directory `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010` and transcript `DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010.log`. It stopped with exit code 2 at the first `single` candidate: `VBA source readback mismatch after reopen: PatientProgramMasterRender`. The macro returned and the candidate was saved, but the read-only post-reopen source comparison failed before the case's remaining persisted-data assertions. The other seven scenarios were not run; no eight-case manifest was created. Do not mark the native transaction GREEN.

**Evidence preservation:** keep the entire output directory, every XLSM candidate, and transcript exactly as they are. Do not open/save, rename, delete, overwrite, or rerun the eight-case harness in that directory. The failure occurred in the generated synthetic fixture only; no production workbook or patient data was targeted.

**Forensic follow-up added:** `Python/tools/inspect_patient_program_vba_readback.py` opens the existing synthetic XLSM with Excel COM in `ReadOnly=True`, `AutomationSecurity=3` (macros force-disabled), events off, and no Save call. It compares both `PatientProgramMasterRender` and `PatientProgramTransaction` against their exact Python source constants, reporting source hashes, line counts, first differing line/column and Unicode code points; optional exclusive text dumps preserve the extracted source. Three pure-Python tests cover newline normalization, Unicode character diagnostics and line-count differences.

Run only after syncing the inspector commit to PC. In PowerShell, identify exactly one candidate and run the read-only inspector (do not launch the transaction harness again):

```powershell
$dir = Join-Path $PWD 'Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010'
$candidates = @(Get-ChildItem -LiteralPath $dir -Filter 'DIOMIL_SYNTH_GROUPED_SINGLE_*.xlsm' -File)
if ($candidates.Count -ne 1) { throw "SAFETY STOP: Expected exactly one SINGLE candidate, found $($candidates.Count)" }
python Python/tools/inspect_patient_program_vba_readback.py --workbook $candidates[0].FullName --dump-dir $dir
$inspectExit = $LASTEXITCODE
"READBACK_INSPECTOR_EXIT_CODE=$inspectExit"
```

Send the complete output. The inspector may add only two new uniquely named text dumps to the existing evidence folder; it does not change the XLSM. If either dump name already exists, stop and preserve it. Do not relax exact source checks or normalize code casing until the actual diff proves what Excel changed. No retry of the native harness until the mismatch is understood and a narrowly tested correction is committed.

**Safety/status boundary:** the Grouped Save UserForm button remains deliberately unwired/disabled. The native harness still has not passed. Cross-patient provider ownership/Robot resource semantics, exact shared-slot approval scope, all-program-empty policy, failed-Save crash durability, native UserForm interaction and operational acceptance remain open. No Gate 2, Apply/Restore or patient-care transaction is authorized.


## 2026-12-01 — VBA identifier case collision isolated; targeted native source-readback smoke added

**Exact code/test HEAD:** `9eaddd43393b6770fd9de24162d7cf9fed26b56d`. Exact GitHub Actions run `46718780446`: **4/4 SUCCESS**. Windows full regression: **3,228 passed / 30 warnings**; Ubuntu: **3,228 passed / 31 warnings**. Synthetic safety jobs: **233 passed on Windows and 233 passed on Ubuntu**.

**Forensic evidence from the first PC native attempt:** read-only Excel reopen inspector reported `PatientProgramMasterRender` with 337 expected/actual lines and first difference at line 238, column 18: expected `F` U+0046, actual `f` U+0066, in `Private Function FirstLine(...)` versus `Private Function firstLine(...)`. The other module `PatientProgramTransaction` matched exactly at 982 lines and identical SHA-256.

**Root cause identified in source:** `PatientProgramMasterRender` defines the function `FirstLine`; the separately installed transaction module declared a local variable `firstLine` in `TxFindMasterRow`. VBA identifiers are case-insensitive, and the VBIDE normalizes identifier spelling across the project. Installing the transaction module therefore recased the renderer function spelling, triggering the exact-source readback gate despite no intended logic change. The transaction local variable has been renamed to `txMasterPatientDisplayLine` at declaration and both uses. A focused regression test asserts that the transaction module no longer contains the conflicting `firstLine` identifier. This changes no transaction logic or public API.

**Focused native proof before repeating the eight-case transaction harness:** new tool `Python/tools/diagnose_patient_program_vba_source_readback_native.py`. It builds a fresh synthetic XLSX/XLSM only; installs renderer first and transaction second; checks exact renderer source before and after the second module installation; checks exact transaction source; saves/closes; then reopens read-only with macros force-disabled and verifies both exact module sources. It preserves all outputs and writes readback dumps into the newly created output directory. It does not execute the transaction macro or open any patient-care workbook. The output directory must be new/non-existing; the script fails closed on reuse.

**Existing forensic evidence:** preserve `Excel/previews/DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010`, its single synthetic XLSM, both `READBACK_*.txt` dumps and `DIOMIL_SYNTH_GROUPED_NATIVE_20261201_202437_010.log` unchanged. The earlier eight-case harness remains **FAILED/INCOMPLETE**: it stopped in the first single-group case at VBA source readback; seven cases not run; no success manifest. Do not rerun it until the targeted source-readback smoke passes.

**Next PC sequence:** fast-forward safely to exact HEAD `9eaddd43393b6770fd9de24162d7cf9fed26b56d`, retaining all untracked files and stopping on any path collision. Then run only:

```powershell
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss_fff'
$outputDir = Join-Path "$PWD\\Excel\\previews" "DIOMIL_VBA_SOURCE_READBACK_SMOKE_$stamp"
if (Test-Path -LiteralPath $outputDir) { throw 'SAFETY STOP: output directory exists' }
python Python/tools/diagnose_patient_program_vba_source_readback_native.py --output-dir $outputDir
$smokeExit = $LASTEXITCODE
"NATIVE_SOURCE_READBACK_SMOKE_EXIT_CODE=$smokeExit"
```

Send complete output. Only if `NATIVE_SOURCE_READBACK_STATUS=GREEN` and both pre-save and post-reopen source checks match exactly should we start the full eight-case native harness, using a separate brand-new output directory. Do not reuse the previous failed directory.

**Safety boundary:** no production workbook, patient data, Grouped Save UserForm wiring, or transaction execution changed in this fix. Grouped Save remains disabled/unwired pending native transaction proof. Cross-patient provider/Robot semantics, shared-slot approval scope, all-program-empty policy, failed-Save crash durability, native UserForm interaction and operational acceptance remain open. No Gate 2, Apply/Restore or patient-care transaction authorized.


> **CI RESULT — SHARED-SLOT APPROVAL EVENT-HISTORY CODEC — 2026-12-02:** Exact-HEAD GitHub Actions run `46971616709` for commit `645d46f4c3e23bc54de4abdb705bd628a85811ea` completed **4/4 SUCCESS**. Full Python regression: **3,325 passed / 31 warnings on Windows** and **3,325 passed / 31 warnings on Ubuntu**. Both synthetic safety jobs SUCCESS. The exact decoder defect was a missing `time` import; fixed narrowly by changing `from datetime import datetime` to `from datetime import datetime, time`. No tests removed or weakened. **Operator PC focused verification is now the next gate:** safely fast-forward to exact HEAD `645d46f4c3e23bc54de4abdb705bd628a85811ea` using the tracked-cleanliness + untracked/ignored path-collision guard in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`, then run only `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`, capturing complete output and actual pytest exit code. The earlier 86-pass PC result predates the event-history codec and does not cover it. This remains pure Python/source-only: no durable Excel approval storage, trusted identity adapter, worksheet, VBA, bridge, UserForm or Grouped Save integration. Grouped Save remains disabled. Do not start workbook integration until PC focused tests pass and storage/authentication contracts are designed and tested.


> **OPERATOR PC RESULT — APPROVAL EVENT-HISTORY CODEC — 2026-12-02:** Operator safely synchronized (`SYNC_STATUS=GREEN`) to the current branch tip and ran exactly `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`: **95 passed in 1.26s**, actual pytest exit code **0**, marker `SHARED_SLOT_APPROVAL_FINAL_TESTS=GREEN`. This closes the operator-PC focused verification gate for the versioned canonical event-history codec, approval ledger, effective-schedule fingerprint, recurring shared-slot validator and recurring conflict checks. It does NOT prove durable persistence, protected approver identity/authentication, Excel/VBA/workbook/worksheet/bridge/UserForm integration, or operational acceptance. Next safe work: source-only architecture/specification for a trusted identity adapter and crash-safe durable append/recovery store, with explicit trust boundaries and tests before implementation. No production workbook or patient data touched. Grouped Save remains disabled.


> **LATEST OPERATOR-PC GREEN + NEXT TRUST DESIGN — 2026-12-02:** Operator synchronized safely and ran the three focused shared-slot approval files: **95 passed in 1.26s**, actual exit code 0, `SHARED_SLOT_APPROVAL_FINAL_TESTS=GREEN`. This verifies the current pure ledger, recurring shared-slot validator/conflict logic, effective-schedule fingerprint and canonical event-history codec on the operator PC. Result is recorded in `SHARED_SLOT_APPROVAL_SCOPE_RECONCILIATION_20261201.md`. New source-only architecture proposal: `SHARED_SLOT_APPROVAL_TRUST_AND_PERSISTENCE_DESIGN_20261202.md`. It audits the current caller-supplied approver allowlist and SHA-256 chain, existing workbook event-store limitations and the fail-closed verifier-attestation precedent. It proposes a protected OS identity adapter plus a separate durable store, with atomic append, authenticated checkpoint, recovery and synthetic failure gates. **No identity or persistence implementation selected yet.** The next design decision depends on whether approvers have separate Windows accounts and whether approvals must work across multiple PCs. Do not assume a workbook sheet or free-text provenance is trusted. No Excel/VBA/workbook/bridge/UserForm/Grouped Save integration; Grouped Save remains disabled.


> **LATEST TRUST-BOUNDARY CONTRACT — 2026-12-02:** Added `Python/rehab_core/shared_slot_approval_trust.py` and `Tests/test_shared_slot_approval_trust.py`: immutable authenticated-principal/authorization-decision records, provider protocol, strict binding to issuer + immutable subject ID + APPROVE/REVOKE action, and a default provider that always raises TRUST_UNAVAILABLE. Missing/malformed/mismatched/denied/provider-failure cases fail closed. Exact CI run `46975472193` at executable commit `d6e27db6f64734fe6a14960ed63b9a1a917390fe`: 4/4 SUCCESS; Windows **3,339 passed / 31 warnings**, Ubuntu **3,339 passed / 31 warnings**, synthetic safety **233 passed per OS**. This is an adapter contract only: no real Windows SID reader, protected role registry, external identity provider, signing key, persistence adapter, or approval-ledger/workbook/UserForm integration. **Next PC action:** sync to the current branch tip using the collision-guarded fast-forward procedure, then run only `Tests/test_shared_slot_approval_trust.py`; capture complete output and actual exit code. The earlier 95-pass focused run verifies the ledger/codec and is not repeated. Keep Grouped Save disabled. Deployment decision still required: separate Windows accounts vs shared login.


> **LATEST OPERATOR-PC TRUST CONTRACT RESULT — 2026-12-02:** After safe sync to branch HEAD `c51a3c87d10fb01f398562feffc79baf4bf5e91f`, operator ran only `Tests/test_shared_slot_approval_trust.py`: **14 passed in 0.71s**, actual exit code **0**, marker `SHARED_SLOT_TRUST_CONTRACT=GREEN`. This closes the new fail-closed trust-adapter contract PC gate. Do not rerun this test or the earlier 95 ledger/codec tests without a code change affecting them. The real identity provider, protected role registry and durable store are still not implemented; default trust provider remains unavailable and no approvals are wired to the workbook. Next work is architecture/contract for durable append and crash recovery, but actual provider/store selection remains dependent on deployment facts: separate Windows accounts vs shared login, and single-PC vs multi-PC use. Grouped Save remains disabled.


> **NEXT STORAGE CONTRACT WORK — 2026-12-02:** Added backend-neutral append-store protocol and in-memory synthetic reference model in `Python/rehab_core/shared_slot_approval_store_contract.py`, plus `Tests/test_shared_slot_approval_store_contract.py`. Contract covers expected-head compare-and-append, monotonic sequence, unique event IDs, idempotent retry by exact ID+payload, serialized concurrent writers, chained records, independently authenticated checkpoint interface, and explicit uncertain-commit reconciliation. Synthetic fault injection covers pre-insert, staged, pre-head-update, rollback and commit-before-response. **This is not durable storage**: no SQLite/database/filesystem backend, production key custody, OS identity, backup/restore or Excel integration. CI for the new store-contract test file is pending; do not call it green until exact-head run and operator-PC focused tests pass. Do not repeat the prior 95 ledger/codec tests or 14 trust-contract tests absent relevant changes. Grouped Save remains disabled.


> **NEXT PERSISTENCE STEP — 2026-12-02:** The new SQLite durable adapter prototype is `Python/rehab_core/shared_slot_approval_sqlite_store.py`, tested by `Tests/test_shared_slot_approval_sqlite_store.py`. It uses WAL + FULL synchronous, BEGIN IMMEDIATE, sequence/head CAS, unique case-folded event IDs, chained records, checkpoint verification, pre-commit readback, rollback and unknown-commit reconciliation. This is still NOT production-approved. Critical open gap: current checkpoint provider is stateless, so restoration of an older complete valid DB snapshot is not detected. Need independently maintained monotonic anti-rollback anchor and production Windows key custody/ACL/backup/recovery. Test key is synthetic only. CI for this new suite is pending. Do not wire into Excel/VBA/Grouped Save. The prior 4/4 CI on commit `5da12bca273798a8e215e98b5d2ec5d318276c8d` passed (Windows+Ubuntu full regression 3,367 each; synthetic safety 233 each); new SQLite commits require fresh CI.


> **ANTI-ROLLBACK GAP TEST — 2026-12-02:** Added a passing, intentionally explicit regression test that backs up a valid sequence-0 SQLite database, commits sequence 1, restores the old complete database, and demonstrates that the stateless checkpoint provider accepts the rollback. This is evidence of a known limitation, not approval to deploy. Production use remains blocked until an independently protected monotonic anchor/recovery protocol is designed and verified. The first SQLite CI exposed two failure-classification issues; fixes are committed and a fresh exact-head CI is pending.


> **ANTI-ROLLBACK ARCHITECTURE REVIEW — 2026-12-02:** Read `Documentation/SHARED_SLOT_APPROVAL_ANTI_ROLLBACK_ARCHITECTURE_20261202.md` before implementing the trust/service layer. It recommends evaluating a local Windows service as authoritative writer, with named-pipe caller SID, service-owned policy/database/key and ACLs; remote authoritative service is the stronger alternative. It also records three additional blockers: schedule-fingerprint epoch transitions are not yet modeled; event history does not persist issuer/subject/authentication/policy-version provenance; SQLite payloads contain patient identifiers and are currently plaintext; the generic store does not semantically validate approval events. Do not build service composition until these are specified. Exact-head full CI on code commit `114d628c729196c3b6dec0b7317e35d428320701` passed 4/4: Windows and Ubuntu each 3,388 passed; synthetic safety 233 passed on each. A subsequent documentation-only architecture update is pending its own exact-head CI.


> **WINDOWS SERVICE FEASIBILITY PREFLIGHT PREPARED:** `Python/tools/diagnose_shared_slot_service_prerequisites.py` is read-only and tested by `Tests/test_diagnose_shared_slot_service_prerequisites.py`. When next at the Windows PC, run `python Python/tools/diagnose_shared_slot_service_prerequisites.py`. It checks admin-token/service-create access and basic service prerequisites only; it does not install or modify anything and emits no username/SID/path. Wait for this PC step before deciding whether local Windows service B is feasible.


> **LATEST EXACT-HEAD CI — 2026-12-02:** Branch tip `8c8f85773b71debafadc3329e09b509aed74b832`, run `46979394794`, 4/4 jobs SUCCESS. Windows full regression 3,395 passed / 30 warnings; Ubuntu full regression 3,395 passed / 32 warnings; synthetic safety 233 passed on each OS. This closes CI for the SQLite prototype and mocked service preflight only. At the next Windows-PC session, run `python Python/tools/diagnose_shared_slot_service_prerequisites.py` (read-only). Do not rerun the full CI suites absent code changes. Production blockers remain: trusted Windows service/identity, anti-rollback authority, schedule epoch semantics, historical policy provenance, patient-data encryption/ACL/backup and domain-event composition. Grouped Save stays disabled.


> **LATEST CI CHECKPOINT — 2026-12-02:** Exact branch-tip commit `470c366da9403ca1a19e604e6ea5b6b875a7b41f`, run `46979777200`, 4/4 SUCCESS. Windows full suite including native read-only service preflight: 3,396 passed / 29 warnings. Ubuntu: 3,395 passed / 1 Windows-only skip / 31 warnings. Synthetic safety: 233 passed on each OS. Actual target-PC service permissions remain unverified. Next PC-only task is to run `python Python/tools/diagnose_shared_slot_service_prerequisites.py`; it is read-only. Grouped Save remains disabled pending the production trust/service and domain integration gates.


> **EVENT EPOCH / HISTORICAL IDENTITY DESIGN ADDED:** Read `Documentation/SHARED_SLOT_APPROVAL_EVENT_EPOCH_AND_PROVENANCE_20261202.md` before changing the ledger schema. It defines a trusted schedule-epoch transition so legitimate schedule changes do not leave stale events blocking every future approval, and it separates current authorization from historical policy-version evidence. It also specifies encrypted patient payloads and versioned migration. This is design only; current fail-closed resolver and event schema remain unchanged.


> **CURRENT CODE CHECKPOINT — 2026-12-02:** Exact branch-tip commit `834bd0930d8125bdc8904984cd6110485b4dd85f`, run `46980616723`, 4/4 SUCCESS. Windows full regression 3,397 passed / 29 warnings; Ubuntu 3,396 passed / 1 Windows-only skip / 31 warnings; synthetic safety 233 passed on each OS. This includes SQLite metadata-row fail-closed validation and the Windows-native read-only service preflight. Do not repeat full suites without code changes. At the next Windows-PC session run `python Python/tools/diagnose_shared_slot_service_prerequisites.py`. Then evaluate service feasibility. Production trust/anti-rollback, schedule epochs, historical authorization provenance, encrypted patient payloads, and service-to-ledger composition remain open. No Excel/VBA/Grouped Save integration. Grouped Save stays disabled.


> **TARGET-PC PREFLIGHT RESULT — 2026-12-03:** Windows diagnostic ran with exit code 0 and `PREFLIGHT_ONLY`: Windows=yes; read-only=yes; elevated admin token=no; SCM create-service access=no; ProgramData=yes; `sc.exe`=yes; pywin32=yes. Therefore the current PowerShell/Python session cannot install a Windows service. Admin elevation availability has not been established. Do not attempt installation or weaken trust architecture. Next decision: establish whether approved administrator elevation can be provided for a reviewed installer; if not, revisit deployment architecture while retaining equivalent independent identity, key custody, ACL and anti-rollback guarantees. No service installed; no Excel/VBA/patient data touched; SQLite remains prototype; Grouped Save disabled.


> **ADMIN ELEVATION AVAILABILITY — 2026-12-03:** Operator confirms an administrator account/password is available for a future approved service installation. No elevation has been performed and no password was shared. Keep diagnostics non-elevated until an installer and service design are reviewed. At installation time, operator enters credentials locally through Windows UAC; never ask for or receive the password in chat. Before service implementation, confirm deployment identity model (separate Windows accounts vs shared login) and scope (single vs multiple workstations). Current process remains non-elevated; no service/ACL/key changes; SQLite prototype only; Grouped Save disabled.


> **NEW STARTUP ROLE REQUIREMENTS — 2026-12-03:** Read `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`. Target PC has one Windows user; seven application roles are defined: Superuser; Physio (Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό); OT (Εργοθεραπεία); Speech (Λογοθεραπεία); Psychologist (Ψυχολογία); special PE (ΕΦΑ); Observer (no edit, print only). Non-Observer roles requested to use 4-digit PIN; Observer passwordless. Admin Observer needs patient-progress sheet. Critical: unique personal PINs are required for per-person audit on a shared Windows login; ordinary passwordless Observer cannot be distinguished from admin, so progress access requires separate admin authentication. Four-digit PIN residual risk and service-side hashing/rate limits/session expiry are documented. UI hiding/VBA protection alone is not security. Requirements only; no code or workbook changes. Confirm: unique PIN per staff, admin separate PIN, admin printing rights, future multi-PC scope.


> **PIN UX CLARIFIED BY OPERATOR — 2026-12-03:** Use one shared four-digit PIN per specialty, controlled by that specialty's responsible lead. Do not impose individual PINs per staff member. Each startup category has its own PIN box. Superuser has separate private PIN. Observer box empty + Enter = ordinary passwordless print-only Observer; dedicated Administrator PIN in Observer box + Enter = Administrator Observer with patient-progress sheet view. Role PIN identifies the specialty only, not the individual; audit must say so. Keep service-side hashing, throttling/lockout, expiry, no plaintext storage and fail-closed write enforcement. Admin-progress printing permission still to be decided. Requirements/design only; no implementation or workbook change. See `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`.


> **PRINTING RULE CONFIRMED — 2026-12-03:** Everyone may print everything they are authorized to see. Administrator Observer may print the patient-progress sheet; ordinary Observer may print its own visible content. Print permission never expands view/edit scope. No implementation yet. See `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`.


> **LATEST ACCESS CLARIFICATION — 2026-12-03:** Everyone prints the common **Master**. Do not use the earlier generalized statement that everyone prints all sheets they can see as the print rule. Role differences are in visibility and write permissions. Superuser sees every sheet, including therapist and patient statistics. Physiotherapists additionally see the therapy-replacement mechanism and **Daily Therapist**. Administrator Observer sees patient-progress sheets and their associated progress views. Existing write scopes remain as specified in the role matrix. OT/Speech/Psychology/Special PE visibility beyond Master is not yet defined; do not infer. Before implementing cell locks/worksheet protection, retrieve and review the operator's earlier detailed cell-locking instructions; do not recreate them from memory. See `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`.

> **PIN CHANGE / FORGOTTEN PIN — 2026-12-03:** Normal specialty PIN change requires current specialty PIN + new PIN + confirmation. If forgotten, the Superuser PIN may replace the old specialty PIN **only inside the change/recovery workflow** to set a new PIN for that specialty. This is not a general login bypass and must not grant specialty access. Applies to specialty roles 1–5; Superuser and Administrator PINs have separate change rules. Audit recovery method without recording PINs; rate-limit and invalidate old-PIN sessions. No implementation yet. See `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`.


> **ROLE POLICY CODE CONTRACT ADDED — 2026-12-03:** Pure deny-by-default contract: `Python/rehab_core/application_access_policy.py`, tests `Tests/test_application_access_policy.py`. It only expresses currently confirmed logical view/write scopes. It does NOT authenticate PINs, create sessions, map to real workbook cells, protect sheets, or authorize live Excel/VBA writes. Everyone: Master; Physio: replacement mechanism + Daily Therapist; Admin Observer: patient progress; Superuser: all declared views/stats. OT/Speech/Psychology/Special PE additional visibility remains unspecified and is denied by default. Write scopes are exact as operator specified; Observer/Admin Observer none. Master print only for all roles. Await exact-head CI before claiming tests green. Do not connect this to Excel until trust service and actual workbook mapping are ready.

> **CELL PROTECTION HISTORICAL BASELINE FOUND:** Read `Documentation/BACKLOG_FINAL_WORKSHEET_PROTECTION_2026-11-03.md` and `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`. These hold the earlier 23-sheet audit, sanctioned write paths and protection requirements. No blanket protection. BF and production are frozen; do not repeat their read-only inventory. Continue source mapping and new disposable candidates only.


> **ROLE POLICY EXACT-HEAD CI GREEN — 2026-12-03:** Commit `944833a526a8890a5f9b40aaffc07177a85a6c74`, run `47202409928`, 4/4 SUCCESS. Windows full suite 3,415 passed / 30 warnings; Ubuntu 3,414 passed / 1 skipped / 30 warnings; synthetic safety 233 passed each OS. Pure role policy contract only; no PIN auth, Windows Service, actual workbook mapping/protection or Excel/VBA integration. Do not repeat full suite without code changes.

> **NEXT SOURCE-ONLY STEP:** map logical read/write resources to exact workbook sheet names, forms, VBA macros and sanctioned write paths using `WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md` and the existing module source. Preserve unknown visibility and writes as deny-by-default. No workbook/VBA change until source mapping and historic protection instructions are reconciled.


> **MANUAL REPLACEMENT GATE HARDENING — CI PENDING:** The automatic replacement route already used the closed journal gate. Manual mutation routes lacked the same visible check. Guards were added to manual confirm, postpone, undo, private fact persistence and projection refresh before any write/unprotect/save. New focused assertions in `Tests/test_replacement_operator_recovery.py`. This intentionally keeps manual persistent replacement actions disabled while `DailyInputJournalApplyEnabled() = False`. Do not enable replacement. Exact-head CI run `47203024835` at commit `1b550d5b2610511310b911e51dbe8ee427781182` must complete 4/4 before claiming verified.

> **ROLE/SURFACE MAP:** Read `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md` for source-derived navigation and write-path mapping, including unresolved sheet visibility and role enforcement work. No workbook/VBA-in-Excel artifact changed.


> **MANUAL REPLACEMENT GATE HARDENING VERIFIED — 2026-12-03:** Commit `1b550d5b2610511310b911e51dbe8ee427781182`, run `47203024835`, 4/4 SUCCESS. Windows full suite 3,417 passed / 29 warnings; Ubuntu 3,416 passed / 1 skipped / 31 warnings; synthetic safety 233 passed each OS. Manual confirm/postpone/undo, fact persistence and projection refresh now share the closed journal gate. Gate remains False; replacement is still disabled. No native positive transaction or workbook modification claimed. Do not repeat this suite absent relevant code change.


> **REPORT VISIBILITY FINDING — 2026-12-03:** Patient and therapist statistics buttons are both placed on `THERAPIST_DAILY`. Patient button opens `PATIENT_HISTORY_REPORT` (daily/weekly/monthly/overall and selected-patient chart); therapist button opens `THERAPIST_HISTORY_REPORT` including management summary/export. Physiotherapists must see THERAPIST_DAILY, but therapist statistics are Superuser-only. Therefore role gates must protect the buttons AND direct public macros, not hide the entire THERAPIST_DAILY sheet. Confirm whether Admin Observer's patient-progress access means PATIENT_HISTORY_REPORT; do not assume. Admin progress printing is unspecified; everyone can print Master. See `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md`.


> **LATEST ROLE/SURFACE SOURCE TESTS GREEN — 2026-12-03:** Code commit `420cc4e7ef81713b1a466ee9a91c4f305f344b6e`, Actions run `47205944207`, 4/4 SUCCESS. Windows full suite 3,438 passed / 29 warnings; Ubuntu 3,437 passed / 1 skipped / 31 warnings; synthetic safety 233 passed each OS. Includes direct public report-macro registry completeness and exact patient-program treatment-to-Master-column write-scope mapping. Two omitted therapist public macros were caught and added, not excluded from the test. These are pure maps/tests only, not active auth or Excel enforcement. Read `ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md` and `ROLE_ACCESS_WRITE_ENTRYPOINT_INVENTORY_20261203.md` before next change. Current patient-program form still has shared all-treatment editor; do not allow specialty roles into it until per-treatment authorization is enforced in UI and authoritative transaction. Daily Apply, replacement, grouped save remain disabled.

> **DEMO ACCEPTANCE TRACKER v1 — 2026-12-06:** Read `Documentation/DIOMIL_DEMO_ACCEPTANCE_TRACKER_20261206.md` to track the planned 18 parts × 4 acceptance gates = **72 numbered criteria**. This is a fixed planning denominator, **not** an audited claim that 72 tests remain. First reconcile already-GREEN native/source evidence against exact criteria before reporting the true remaining count. For all future operator actions use `Μέρος n/18 · δοκιμασία m/4 · ID Dnn.m · accepted k/72` and record user time budget/actual time. The tracker changes no VBA/Excel and enables no blocked operations.

### 2026-12-06 — DAILY_REPLACEMENT_FACTS native ownership GREEN; next D01.1 gate

Operator-PC native Excel COM output: `Excel/previews/DIOMIL_REPLACEMENT_FACTS_FINAL_NATIVE_20261206_202049_034`, exit 0. Exact A:J headers, only selected J/Status changed, production VeryHidden verified before and after Save/Close/Read-only-Reopen, malformed schema/duplicate ID/missing ID rejected. No existing workbook opened; macros disabled; full Restore/Apply not invoked.

The earlier COM error was fixture-only: the synthetic workbook had no second visible sheet while the production worker correctly made DAILY_REPLACEMENT_FACTS VeryHidden. The fixture was corrected with a visible companion sheet; production worker code was unchanged. Exact CI commit `cd04740facb8ffd0adb23f7fa49430c060ca9eb0`, Actions run `47684233856`, 4/4 SUCCESS.

Read these D01.1 source findings before the next change:
- `DIOMIL_D01_1_INSTALLER_PIPELINE_RECONCILIATION_20261206.md`
- `DIOMIL_D01_1_LEDGER_INSTALL_PATH_FINDING_20261206.md`
- `DIOMIL_RESTORE_D01_1_SHEET_OWNERSHIP_20261206.md`

**Next:** establish the actual final-demo build/install path and embedded DAILY_CHANGE_LEDGER headers/module using a fresh disposable build; then reconcile the five-sheet allowed-write extents and native copy/rollback. Do not repeat successful MASTER, THERAPIST_DAILY, statistics, ledger-preflight or replacement-facts worker tests absent relevant code change. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count remains 8/72. No production workbook, Restore or Apply.

### Source-only finding — private demo ledger is inherited from the supplied shell (2026-12-06)

`prepare_real_data_practice_demo.py::run_private_trial` passes its explicit `--shell` as `intake` to `seed_trial_demo_workbook`. The seed copies that shell into a new private staging XLSM and refreshes the existing MASTER/navigation surfaces; it does not install a ledger variant or replace `modDailyChangeLedger`. `assert_clean_native_demo_shell` currently checks existing DAILY_CHANGE_LEDGER data rows are empty but does not validate header signature or embedded module source.

Therefore the final private demo inherits ledger schema/module from the exact supplied shell. Separately, `build_unified_preview.py` invokes the registration-menu builder that installs modern A:L; `build_daily_restore_bridge_preview.py` is a distinct legacy A:S path. Do not infer which one applies until the actual approved `--shell` is identified.

**Next:** identify the approved empty intake shell and provenance; inspect a fresh disposable copy's DAILY_CHANGE_LEDGER header row and embedded `modDailyChangeLedger` source read-only with macros disabled; then add a fail-closed schema/module identity check before any Restore/build path. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72. No ledger migration, production workbook, Restore or Apply.
## DIOMIL_H10_V5_AUDIT_CHECKPOINT_20261209 · 2026-12-09 · private shell candidate and independent audit GREEN

- Missing approved empty shell: instead constructed **private candidate** from exact H10 source `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm` (762065 bytes; SHA256 `444D99C7D3F1ECF785C61EAD3A3E468905853D152BB392E9C93FDBCAB24888FE`). **Original unmodified**.
- Operator Windows native Excel COM: `H10_CLEAN_SHELL_BUILD=CANDIDATE_CREATED_V5`, `SOURCE_SHA256_UNCHANGED=YES`, `NATIVE_SAVE_REOPEN=PASS`, `EXIT_CODE=0`. Private output `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. Never upload the real source, manual working copy, or private candidate to GitHub.
- **New independent read-only audit GREEN**, operator `EXIT_CODE=0`, `AUDIT_EXIT_CODE=0`: source/candidate SHA unchanged; 25 sheets; modern A:L ledger; patient registry/planner and history tables empty; targeted report ranges empty; `SOURCE_PATIENT_NAMES_IN_WORKSHEET_VALUES=NONE_DETECTED`; VBA/drawing package members present; no save or macro execution. This is **scoped evidence only**: `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO`. Do not infer full package privacy/graph cache or VBA operational approval from this report.
- V2/V3/V4 failures resolved through V5: `PATIENT_HISTORY_REPORT` protection modes must preserve `011`, achieved by the verified positional `Protect` call; V4 failed on two retained patient entries in `DAILY_INPUT` rows 21-22; V5 addressed them. Earlier source/probe tests need not be rerun.
- **Next:** test candidate against `assert_clean_native_demo_shell` and `assert_application_contract` read-only / without any production writes. Investigate PATIENTS D1 alias `Μολυσματικός` versus strict seed expectation `Λοιμώδης` with explicit fail-closed choice. Verify embedded modern A:L ledger VBA module identity and full privacy incl non-cell caches/comments/embedded objects before approval; then controlled Excel UI smoke. No Restore/Apply/grouped save authorized.
- Demo acceptance remains **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**. Full details: `Documentation/DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md`.


## 2026-12-10 — CURRENT RESUME POINT: V5 preflight GREEN, GitHub direct writes restored

**This is newer than older instructions elsewhere in this document. Resume here first; do not restart old empty-shell searches or repeat completed diagnostics.**

- Operator created a **private** candidate shell at `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. Native Excel COM V5 build `CANDIDATE_CREATED_V5`, Save/Close/Reopen PASS; source H10 unchanged. Independent read-only surface audit `GREEN` (25 sheets, modern A:L ledger, empty patient registry/planner and history, targeted reports; no known source patient names in worksheet values). **No privacy release or functional acceptance is implied.**
- Production `rehab_excel.trial_demo_native_seed.assert_clean_native_demo_shell` on this private V5 candidate reported `H10_V5_DEMO_SHELL_PREFLIGHT=GREEN` and `PREFLIGHT_EXIT_CODE=0`. Code fixes: PATIENTS D1 uses user-selected **Μολυσματικός**; 549 formula-only blank registry template rows are ignored without allowing incomplete real patient records. Focused new test suites: 3/3 each. Code commits `2d95519b` and `456a37ec` were pushed.
- **ChatGPT GitHub write access restored and verified**, not merely claimed: operator used GitHub connector Reconnect/verification; repository permissions then indicated `push=true`; ChatGPT successfully updated `Documentation/DIOMIL_NEXT_SESSION_HANDOVER.md` directly and read it back, commit `2aa2874acce9ed632f7792361aa4e319c4c1af79`. Work on documentation/Python remotely when operator is on mobile. When on PC use native Microsoft Excel tests. Local PC may need `git pull --ff-only` before subsequent work; check local status before any update. Never disconnect a working connector without a recovery plan.
- **Next actual technical gate:** verify V5 embedded VBA component identity and `modDailyChangeLedger` **module** version against modern A:L expected production contract, with macros disabled and no workbook save. The header/12-column shape alone is not VBA module proof. Existing `assert_application_contract` opens Excel without explicitly setting AutomationSecurity, so use a separate safe no-macro read-only diagnostic rather than running it unmodified. Then deep private-package privacy check, and only then controlled Excel UI smoke.
- **Scope restrictions:** do not run legacy A:S Restore against modern A:L. Grouped Save, live Apply/Restore and clinical writes not authorized. Acceptance tracker remains **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**; privacy acceptance NO, operational acceptance NO. The 72 are numbered criteria, not 72 pending pytest runs. Existing GREEN evidence stays valid only for its bounded scope. Original clinical XLSM and private candidate never go in public GitHub.
- Read `Documentation/DIOMIL_DEMO_ACCEPTANCE_TRACKER_20261206.md` and `Documentation/DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md` alongside this checkpoint. The latest handover is the authoritative continuation of this specific V5 milestone.


## 2026-12-10 — V5 ledger module identity diagnostic prepared (mobile source work)

- Source review confirmed that private trial seeding copies the supplied shell and **does not install or replace** `modDailyChangeLedger`. Therefore the V5 candidate's modern A:L sheet headers do not prove that the embedded VBA module is the matching modern A:L implementation.
- Added `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` and `Tests/test_h10_v5_ledger_module_readonly.py` in commits `044b054d` and `8846f11a`. The diagnostic opens only the operator-supplied private XLSM read-only, sets Excel `AutomationSecurity=3` (force-disable macros) before Open, requires exact modern A:L headers and compares the embedded `modDailyChangeLedger` source against `rehab_excel.daily_change_ledger_in_place_vba.VBA_CODE`. It never saves and closes with `SaveChanges=False`. It requires Windows + Excel and Trust access to the VBA project object model; if access is blocked it fails closed.
- GitHub Actions run `48569218548` for commit `8846f11a` was observed **IN_PROGRESS** at checkpoint time. Verify final result before asking operator to run anything. This CI covers source-level tests only; it cannot inspect the private V5 file.
- **Next on mobile:** wait for/verify CI; review any failure and correct only the diagnostic/tests. Do not claim embedded module identity until operator runs the diagnostic on PC against `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`.
- **Next on PC after CI GREEN:** sync branch; run:
  `$repo="$HOME\Documents\GitHub\EKA-REHAB-TIMETABLE"; $env:PYTHONPATH="$repo\Python"; python "$repo\Python\tools\diagnose_h10_v5_ledger_module_readonly.py" --workbook "$HOME\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm"; "DIAGNOSTIC_EXIT_CODE=$LASTEXITCODE"`
  Expected success markers: `H10_V5_LEDGER_MODULE_STATUS=GREEN`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`. A mismatch is a useful safety stop, not permission to install/replace the module in place.
- No acceptance count change: **8/72**, D01.1 IN_PROGRESS, privacy acceptance NO, operational acceptance NO. Do not repeat V5 build, independent audit, or intake preflight.


### CI follow-up — stale synthetic header fixtures corrected (2026-12-10)

The first CI run for the new read-only module diagnostic exposed 17 failures in older Tests/test_trial_demo_native_seed.py cases: their synthetic PATIENTS/PATIENT_PLANNER fixture headers still used the retired **Λοιμώδης** spelling, so the intended downstream fail-closed assertions were never reached. Production contract correctly requires the operator-approved **Μολυσματικός** header. Corrected only the two stale synthetic fixture header values (no production source change) in commit `bd5ef425e15c804042638ad44ae856a8fe74c6ce`. Follow-up Actions run `48569498341` is in progress; do not call the full suite GREEN until all four jobs finish successfully. This fixture-only alignment does not change the V5 candidate or its preflight evidence.


### 2026-12-10 CI closeout — V5 ledger module diagnostic source GREEN

- Latest branch HEAD checked: `0548df3bebb2b4365a53acc1798f8870b40c91a6`.
- GitHub Actions run **48569677256** for this HEAD completed `success`; all four jobs passed: full Python regression on Windows and Ubuntu, plus synthetic safety on Windows and Ubuntu. This resolves the prior CI failure: commit `8846f11a` exposed 17 stale synthetic fixture header values; commit `bd5ef425` corrected only the two stale fixture header spellings to the approved **Μολυσματικός**, and the follow-up full workflow passed. No XLSM or private candidate was changed.
- The macro-disabled, read-only V5 ledger module identity diagnostic and its four source-level tests are now CI-covered. The diagnostic sets `AutomationSecurity=3` and disables events before opening the candidate with `ReadOnly=True`, checks exact modern A:L headers and compares embedded `modDailyChangeLedger` source to the approved Python VBA source, then closes with `SaveChanges=False`. This is source/CI validation only, **not proof about the private V5 workbook**.
- **Next step is PC-only and remains unperformed:** after local Git sync, run `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` against `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm`. Expected: `H10_V5_LEDGER_MODULE_STATUS=GREEN`, `WORKBOOK_OPEN_READONLY=YES`, `MACROS_DISABLED=YES`, `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`. Requires native Windows Excel and Trust access to VBA project object model. A mismatch/access denial is a fail-closed diagnostic only; do not install/replace modules or save the workbook.
- Status unchanged: acceptance **8/72**, D01.1 **IN_PROGRESS / NOT PASSED**, privacy acceptance NO, operational acceptance NO. No live Restore/Apply/Grouped Save. Keep private XLSM and clinical data off GitHub.

<!-- DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216 -->
## Νεότερο checkpoint: Ημερήσια συναλλαγή / Journal / Apply / Rollback

Η αναλυτική κατάσταση, τα επιβεβαιωμένα ευρήματα, οι safety κανόνες και το ακριβές επόμενο βήμα βρίσκονται στο:

`Documentation/DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`

**Σημείο συνέχειας:** local HEAD `518725e4664865967ac78b5d76fde6f8c9081355` (τελευταία επιβεβαίωση χρήστη, όχι απόδειξη remote sync). Το `DailyInputJournalApplyEnabled()` παραμένει `False`. Υπάρχουν 407 untracked αρχεία που πρέπει να διατηρηθούν. Δεν έχει επιτευχθεί operational acceptance.

**Επόμενη εργασία:** εντοπισμός definitions και όλων των callers των `RestoreReplacementTransaction`, `ApplyValidatedDailyInputPayload` και `RenderTherapistWorkloadStrip` σε όλο το repository, συμπεριλαμβανομένων embedded/exported VBA components. Κατόπιν call graph, ενιαίο transaction design και synthetic success/failure acceptance. Δεν επαναλαμβάνονται GREEN tests χωρίς αιτία.
