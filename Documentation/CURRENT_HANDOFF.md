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

> **LIVE 2026-12-18 DIOMIL TRANSACTION HEAD:** Read `Documentation/DIOMIL_MASTER_CONTINUITY_GUIDE.md` followed by `Documentation/DIOMIL_OPERATION_JOURNAL_IMPLEMENTATION_GATE_20261217.md` for current Journal/recovery/transaction ownership status. All operator-confirmed historical synthetic Journal NORMAL/PENDING/FAILED, Applied Archive and ZIP-only recovery native subgates are GREEN and must NOT be repeated. Real H10 operation-level VBA rollback, complete phase attestation and functional demo are not yet accepted. Current source work includes three independent PREPARED/FAILED/recovery-candidate native source readbacks, fictional-only Excel Save terminal experiment, and **detached, noninstalled** parent-owned in-memory patch/replacement VBA staging code. `DailyInputJournalApplyEnabled()=False`; preserve all untracked forensic files. These later checkpoints supersede historical opening summaries below. Do not mistake source CI for native Excel or operational authorization.

> **LIVE CHECKPOINT POINTER — 2026-12-01:** For the operator's latest grouped Patient Program native evidence and exact limits, read `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. This is newer than the historical opening summary below. Reconcile it with the live `DIOMIL_SESSION_START_HERE.md` before action. The operator PC was last confirmed at `b64777b34a67e12481a7eb1789bb4e0b32df4006`; current live branch/code/test heads have advanced, so do not assume local synchronization. Grouped Save remains disabled; no eight-case native acceptance or real-data demo is established.

# Current Handoff


## ΕΝΑΣ ΕΠΙΣΗΜΟΣ ΟΔΗΓΟΣ ΣΥΝΕΧΕΙΑΣ, 17/11/2026

**ΠΡΩΤΗ ΑΝΑΓΝΩΣΗ:** [DIOMIL_MASTER_CONTINUITY_GUIDE.md](DIOMIL_MASTER_CONTINUITY_GUIDE.md). Τέσσερα πλήρη κεφάλαια μέσα στο **ίδιο** αρχείο. Όταν ο χρήστης γράψει «βρες το αρχείο οδηγό» ή «ψάξε τα 4 αρχεία με οδηγίες», διάβασε αυτό, επιβεβαίωσε current branch HEAD και συνέχισε χωρίς να επαναλάβεις πράσινα τεστ ή τις σκαναρισμένες 106/764 προτάσεις. Baseline actual source 61 holds, **15** collisions (11+4), PatientIDs confirmed 0, F/U/V=5/19/0, separate outpatient + native real-data DEMO + operator acceptance PENDING. Green 2.031 tests/OS ≠ αποδεκτό real XLSM.


## 2026-11-17 — Duplicate-same-source real-data finding covered by synthetic regression, CI GREEN

The newly discovered real review shape (4 duplicate ΛΟΓΟΘΕΡΑΠΕΙΑ rows sharing the exact source cell, weekday and clock) is now covered by TWO new **fictional-only** regression tests: `Tests/test_trial_weekly_projection.py::test_same_speech_therapy_source_slot_cannot_be_imported_twice` and `Tests/test_trial_admission_gate.py::test_identical_speech_therapy_proposals_fail_without_overlap_sheet_rows`. These prove the existing fail-closed gates reject duplicates even when the review `ΕΠΙΚΑΛΥΨΕΙΣ` tab is empty. No production source or VBA change and no private patient data in tests.

**Authoritative CI source-level gate:** SHA `6669489d28945808fcac38f288c8950e7fb55b40`, GitHub Actions [43971456352](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/43971456352), **2,031 pytest passed in Ubuntu and 2,031 in Windows, 4/4 jobs GREEN**. This DOES NOT approve any of the real-data holds, IDs, additional clinical facts, outpatient source or native XLSM. No real patient workbook modified. The validated private aggregate report remains `Documentation/REAL_SOURCE_UPLOADED_PAIR_READONLY_AUDIT_20261117.md`.



## 2026-11-17 — Strict all-764 appointment collision check found four MORE same-source duplicates

Supplemental actual-source read-only reconciliation applied the existing strict collision key (original patient source row, weekday, normalized clock) across all 764 weekly proposals. It found **15 conflict groups total**: 11 cross-specialty same patient/time and **4 extra identical-source-cell same-specialty LOGOTHERAPY duplicates**, not captured by the review workbook's 11 `ΕΠΙΚΑΛΥΨΕΙΣ` rows. Four same-source-cell duplicate candidates must be reconciled privately against the original, **NEVER silently dropped or admitted twice**. All proposed clock values parse and all weekday tokens are Mon-Fri; mandatory ΦΘ/robotic providers are present at candidate level. This is **another blocker for native import**, distinct from 61 holds, 0 confirmed IDs, F/U, and noncanonical outpatient source. Full aggregate documented in `Documentation/REAL_SOURCE_UPLOADED_PAIR_READONLY_AUDIT_20261117.md`; no patient-level data or hashes disclosed.



## 2026-11-17 — PRIVATE real manual + 12 Nov identity-proposal actual XLSX read-only proof (NO IMPORT)

**The two operator-uploaded XLSX files were actually accessible and inspected read-only in this conversation**, superseding previous "names only/not accessible" statements. Exact source filename is `ΠΡΟΓΡΑΜΜΑΤΑ  ΘΕΡΑΠΕΙΩΝ ΑΣΘΕΝΩΝ 10-11-26 .xlsx` (DOUBLE SPACE after ΠΡΟΓΡΑΜΜΑΤΑ and extra space before extension), explaining earlier `MANUAL_NAME_MATCH=False` and exact-name search 0. Partner file is `DIOMIL_ΕΛΕΓΧΟΣ_ΤΑΥΤΟΤΗΤΩΝ_ΠΡΟΤΑΣΕΙΣ_20261112.xlsx`. SHA checks confirmed both file bytes unchanged. **No patient names/IDs/records, raw source paths or private input hashes committed to GitHub.**

Actual-content aggregate evidence: source C:V schema matches; 106 matching reviewed patient rows, 764 proposed precise Monday-Friday treatments, zero provenance mismatches, 61 review holds, 11 overlap rows, 33 UNCONFIRMED old-ID suggestions, **zero confirmed PatientIDs**, 5 F reclining occurrences, 19 U legacy afternoon occurrences, zero V in `ΠΡΟΓΡΑΜΜΑ`. Two additional manual column-B rows are not reviewed patients and carry zero C:V treatments. The original source has an **auxiliary** `Εξωτερικοί Ασθενείς` sheet with 10 populated rows, but **NOT** the canonical approved `PATIENTS`/`OUTPATIENT_SCHEDULE` outpatient source. DO NOT assume those are 10 approved patients or sessions. Detailed privacy-safe counts and exact separate acceptance boundary: `Documentation/REAL_SOURCE_UPLOADED_PAIR_READONLY_AUDIT_20261117.md`.

**Critical status:** these uploaded files ARE usable for read-only real-source alignment and approval preparation, but 0 identities confirmed plus F/U and 61/11 holds means **NOT ACCEPTED FOR NATIVE SEED**; no real-data Excel COM build, no end-to-end UI, no operator acceptance. The 10 Nov manual's clinical currency must be separately confirmed. Keep existing MASTER VBA normal registration/display unchanged. Next task is per-patient and per-special-cell clinical review in authorized private environment; never infer data or upload private actual workbook into Git. Note that the aggregate check is independent workbook inspection, **not** execution of the official operator CLI or Windows COM.


## 2026-11-17 — Operator read-only input discovery blocked (0 manual, 1 review)

The user's second console log reports `MANUAL_FILES_FOUND=0`, `REVIEW_FILES_FOUND=1` after exact-filename recursive search of common Windows folders outside Git. The PowerShell safety stop was correct, but the user then separately ran `$p = $manualMatches[0]` and both read-only Python audit commands with **empty `$p`**. Each exited 2 at `argparse: --programme expected one argument`, before opening any workbook. These are *command argument errors*, NOT a finding about treatment fields or patient IDs. The original manual is still not located or inspected; the identity file is only a suggestion workbook.

**Corrected operator flow:** the exact self-contained, guarded PowerShell `& {...}` file-picker audit is in `Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md`. It displays two Windows XLSX selectors, refuses empty inputs and paths inside Git, executes read-only F/U/V and original/review alignment checks, checks SHA before/after, and emits only generic messages/aggregate counts. A `return` on cancel exits the *same* block, preventing downstream accidental calls. Filename mismatch is only a diagnostic; never confuse it with confirmed current source provenance.

No source workbook, VBA, patient identity or real DEMO has been changed/admitted. The previously fixed local branch/script presence remains proven; **no new git sync required just to run the inline block**. Do not repeat failed exact-name directory scan; no untrusted guessing, synthetic replacement, source deletion or native `--build`. Next operator action: select both authorized local workbooks using the picker, then report aggregate code/exit values only.



## 2026-11-17 — operator native Windows Git sync proof: local tools available (NOT real-source audit)

Operator supplied actual PowerShell console output from `C:\Users\Dionysis\Documents\GitHub\EKA-REHAB-TIMETABLE`. The local branch `work/afternoon-medical-scope-20261115` was initially **155 commits behind** `origin/work/afternoon-medical-scope-20261115`. `git fetch origin` succeeded, followed by `git merge --ff-only origin/work/afternoon-medical-scope-20261115` **fast-forward** from `837d6e4` to `3b47567`, with 71 changed files. Local `git rev-parse --short HEAD` reported **3b47567** and `Test-Path` verified BOTH missing tools now exist: `Python/tools/audit_real_manual_specials.py=True` and `Python/tools/audit_trial_source_alignment.py=True`. Earlier Python [Errno 2] failures were from missing local scripts, **not** a failed scan of the patient sources.

One isolated PowerShell `else` error appeared because the user entered `else` after completing a separate `if` command; the subsequent `git merge --ff-only` and both `Test-Path` checks were successful. No destructive Git reset/clean, patient workbook edit, import, native seed or clinical approval was performed. Public GitHub Actions at the prior head `3b47567` is GREEN (run 43965793601); it is distinct from this operator-side local tool presence proof.

**Next strict operator gate:** locate the exact two identified `.xlsx` inputs **in approved private Windows storage outside Git**, run the **read-only** special-field F/U/V inventory and read-only original programme versus `ΠΡΟΤΑΣΕΙΣ` identity proposal alignment. Collect only aggregate counts/return codes; source names/PatientIDs remain private. `ΠΡΟΤΑΣΕΙΣ` is not automatic PatientID authorization; 10 Nov manual is a historical baseline and needs currency sign-off. Never execute private native `--build` from these names alone. Continue from the updated `Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md` and existing source gates; do not ask to repeat the already-proven fetch/switch/merge.


## 2026-11-16 — Operator identified the historical A:V source and identity proposal filenames

The operator explicitly identified two **private, local** source candidates (filenames only; contents were NOT shared or examined in this session):

1. `ΠΡΟΓΡΑΜΜΑΤΑ ΘΕΡΑΠΕΙΩΝ ΑΣΘΕΝΩΝ 10-11-26.xlsx` — actual manual patient-treatment programme, dated **2026-11-10**.
2. `DIOMIL_ΕΛΕΓΧΟΣ_ΤΑΥΤΟΤΗΤΩΝ_ΠΡΟΤΑΣΕΙΣ_20261112.xlsx` — **identity proposals**, dated **2026-11-12**, **NOT a signed/confirmed identity approval solely by filename**.

Directly checked conversation/Project files, available Library XLSX metadata and GitHub repository contents; neither exact source was available as a readable/uploaded current workbook in the connected environment. No patient source rows were read, no real-data seed was executed, no native Excel demo was built. The 10 Nov snapshot is an **historical baseline** for alignment/diagnostics; for the practical acceptance week, the institution must confirm that it is still current or provide a fresh read-only manual snapshot. Do not silently substitute a synthetic file or claim identity matches are signed off.

**Next local operation** in institution-controlled Windows storage outside Git: confirm both files exist; run `Python/tools/audit_real_manual_specials.py` against the 10/11 actual manual and `Python/tools/audit_trial_source_alignment.py` against the named manual + review proposal. Capture ONLY non-identifying aggregate console summaries/return codes. F/U/V remaining populated is a deliberate blocker; successful source alignment is **not** PatientID confirmation. Continue with independent per-patient identity confirmation, current manual version and separate current outpatient source, then only the other existing admission/Excel/COM gates. Exact filename-specific commands: `Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md`.

Handoff and scope preserved: branch `work/afternoon-medical-scope-20261115`, latest known all-green code gate `bd14eec` / GitHub run 43809955230 (2,029 pytest Windows and Linux, 4/4 jobs); operator actual-data/native acceptance remains PENDING. No original manual, production baseline, frozen H2-H10 or existing VBA render was modified.


## AUTHORITATIVE RESUME — 2026-11-16: separate approved outpatients now joined in code

The current working branch is `work/afternoon-medical-scope-20261115`. GitHub Actions run [43809724956](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/43809724956) is GREEN at `70e1b88f6e3289bbc79fe411d4724e327622ff7f`: **2,029 pytest passed Windows; 2,029 pytest passed Linux; all 4 jobs successful**. This verifies code/synthetic contracts, **not a native private Excel candidate**. The earlier failing build test used a nonexistent fictional outpatient input and was corrected before this green run; no production VBA repair was needed.

**New implementation:** `Python/rehab_excel/trial_private_outpatient_projection.py` projects a separately approved current PRIVATE outpatient XLSX with the existing PATIENTS and OUTPATIENT_SCHEDULE schemas, exact weekday/clock/provider rows, source provenance and SHA. `trial_demo_source_projection.merge_trial_demo_outpatients` fails closed for duplicate PatientIDs and never mixes outpatient rows into inpatient PROGRAM_WEEKLY_SLOTS. The private CLI accepts `--outpatients` on read-only preflight and requires it for explicit native build. The native seed writer now writes the established OUTPATIENT_SCHEDULE, exposes outpatient sessions in DEMO_WEEKLY_VIEW, verifies native cells, and independently reopens the combined daily schedule through the existing production unified reader. See `Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md` for the updated command: previous examples missing `--outpatients` are superseded for full native build.

**Still NOT DELIVERED:** no authorized CURRENT manual/review/clinical approvals, separately approved outpatient export, or eligible clean empty VBA shell were accessible in the connected runtime. The original A:V F/U/V special-treatment holds are unchanged; without their approved mapping the process MUST stop before building. No Windows Excel/COM run with real data, no side-by-side 1:1 operator week, no live Save/Close/Reopen and no final user acceptance occurred. Keep baseline and H2-H10 frozen. Next: private authorized source audits and approvals; resolve F/U/V semantics without silent omission; clean shell; private unique XLSM COM build and complete native/operator acceptance. Do not repeat the previous reconstruction or ask for decisions already locked in the guides.


## Verified GitHub reconnection checkpoint — 2026-11-16 (real-data DEMO)

Direct connector inspection verified the authoritative branch `work/afternoon-medical-scope-20261115` at `b276f7b430c42cf1df46d791a122bfd2606dcf8f`. GitHub Actions run [43806683353](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/43806683353) completed successfully for that exact SHA: **2,021 pytest passed on Windows**, **2,021 pytest passed on Linux**, and **all 4 CI jobs succeeded**. This is synthetic/source regression only, NOT native Excel/COM real-data proof.

**Resume without reopening settled work:** The existing daily registration uses `PatientProgramMasterRender.RefreshMasterPatientProgram` and writes the supported treatment display (time, weekdays, provider) into MASTER. Its success is not contradicted by the separate bulk initial seed path. Do not redesign canonical MASTER rendering or alter the immutable baseline to address this integration gap.

**Actual next external gate:** Authorized private current manual A:V snapshot, approved ID/review workbook, independently approved clinical JSON, separately reviewed current outpatient source, and an entirely empty native VBA-ready XLSM are not available to this connected execution context. Run the existing private read-only F/U/V audit first; unresolved F reclining / U historical afternoon / V pool source semantics must not be silently omitted. Then run existing full real-source preflight; only after every gate passes may the Windows Excel/COM builder publish a new isolated private `*_DEMO_*.xlsm`. Outpatient source admission is currently an audit, NOT a merged native import. The final acceptance requires 1:1 Monday-Friday row/day/time/provider comparison and operator Save/Close/Reopen plus registrations/absences/replacements/exits.

**Status:** code CI GREEN; private source admission PENDING; full real native DEMO NOT CREATED; operator acceptance PENDING. Frozen H2-H10 proof remains untouched. Next session must start with this verified checkpoint and the real-data operator CLI, not earlier October branches.


## 2026-11-16 — Executable private real-source DEMO preflight

**New executable interface:** `Python/tools/prepare_real_data_practice_demo.py` and `Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md`. Default operation is **read-only full real-source validation** for an authorized current A:V manual XLSX, confirmed review XLSX, entirely empty application-ready VBA XLSM and independently approved private `clinical_approvals.json`. Uses the strict production source alignment, all-patient approved ID check, original weekday/time/provider reconciliation, unresolved F/U/V stop gates, existing native shell checks and SHA-256 stability of the clinical-approval JSON. Every input must remain off Git checkout. No real patient name, ID, room, doctor, MRN, source path or clinical exception content is emitted to stdout/stderr on handled errors. `--build --output <PRIVATE_*_DEMO_*.xlsm>` is an *explicit* Windows + native Excel/COM, exclusive-new-file second step and repeats the same approval gates. **No real source file has been run; no real-data XLSM exists, and end-to-end practical acceptance is still pending.** Previous synthetic/H8 workbook results do not count as the operator's comparison. First actual action is an authorized private preflight with current manual and approved clinical review, not a random synthetic seed. Native failure or changed approvals after a native operation requires freezing the candidate, not treating it as accepted. See the dedicated operator CLI runbook for exact commands/JSON schema.

**Current blocker:** F/U/V and independently sourced outpatient bookings remain unavailable to the current *inpatient-only* A:V admission bridge. If occupied, the complete real-data source fails closed, never silently drops treatments. Do not alter frozen H2-H10 evidence. Update all living handoff/status/test and delivery documents again with actual source-specific counts and results **only after** the first private native execution, without publishing PII.

## ΝΕΟ ΚΡΙΤΗΡΙΟ ΑΠΟΔΟΧΗΣ 2026-11-16: REAL-DATA DEMO

**Τρέχουσα απόφαση χρήστη:** Για αντιπαραβολή με το σημερινό χειροκίνητο πρόγραμμα το DEMO **υποχρεωτικά τροφοδοτείται από τα πραγματικά, ενημερωμένα δεδομένα** και όχι τυχαίους ασθενείς/ώρες/θεραπείες. Δεν ζητείται ένα ακόμη synthetic H8/CC αρχείο. Τα test fixtures συνεχίζουν μόνο για regression. Το ακριβές source/review/clinical approval παραμένει ιδιωτικό και δεν βρίσκεται διαθέσιμο στο παρόν GitHub connector περιβάλλον. Σταματά κάθε εισαγωγή αν υπάρχει ασάφεια source A:V, pending F/U/V ή mismatch με το χειροκίνητο.

**Τελευταίο εξακριβωμένο code checkpoint:** `9fcc610831211dc1baca900d4382771de857d8a3`, CI `43769366651`, 1.960 pytest GREEN σε Windows/Linux, synthetic safety GREEN. Καμία native real-data XLSM κατασκευή, readback ή τελική operator acceptance. **Ακριβής προτεραιότητα:** φρέσκο ιδιωτικό snapshot του χειροκίνητου, source/review mapping, επίλυση F/U/V/holds, clean πλήρες XLSM, private native seeding, 1:1 θεραπεία/ημέρα/ώρα/πάροχος σύγκριση, πρακτική ροή και Save/Close/Reopen. Ενημέρωση όλων των live reports με αποτέλεσμα ΚΑΘΕ native gate, όχι μόνο με κώδικα. Πλήρες σχέδιο: `Documentation/REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md`.

Last updated: 2026-11-15

## Mandatory read order for any new conversation or developer

1. `Documentation/ONBOARDING.md`
2. `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md` for the latest exact gate and frozen-artifact ledger
3. this file, especially the final **AUTHORITATIVE LATEST RESUME** section
4. `Documentation/CHECKPOINT_H7_BF_MANUAL_ACCEPTANCE_AND_PROTECTION_NEXT_2026-11-04.md`
5. `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`
6. `Documentation/PROJECT_STATUS.md` for the current milestone and remaining roadmap

The dated H7 recovery packet and final authoritative resume section supersede older historical instructions earlier in this long handoff. Older sections remain as chronology, not as current commands.

## Current branch

`work/history-statistics-rebuild`

## Current product compass

The system exists to:

- simplify patient entry, discharge, absence, return, treatment changes and therapist changes,
- provide a complete daily operational picture of the rehabilitation center,
- preserve patient and therapist history/statistics,
- track patient progress over time,
- link the timetable, patient record/folder and patient progress/history view.

Do not let a local technical workaround undermine those goals.

## DAILY_INPUT recovery status

The DAILY_INPUT native apply/restore recovery blocker is closed for the tested patient-absence scenario.

Fresh canonical workbook:

`Excel/previews/UNIFIED_CLOSE_DAY_RECOVERY_20261101_X.xlsm`

Native scenario:

- patient `ΖΑΛΟΚΩΣΤΑΣ`,
- all-day absence,
- reason/status `διακομισμένος`,
- Apply once,
- Restore once.

Observed green result:

- patient removed correctly from MASTER and THERAPIST_DAILY during active absence,
- patient restored correctly to MASTER and THERAPIST_DAILY,
- `MASTER_SCHEDULE!D8` returned to its internal `PATIENT_PLANNER` formula with no `[1]` external-workbook qualifier,
- `MASTER_SCHEDULE!M8` returned to `παρών`,
- `DAILY_CHANGE_LEDGER` row moved from `ACTIVE` to `RESTORED`,
- `RestoredAt` was populated,
- DAILY_INPUT source row was cleared after restore.

Canonical fix commit:

`70f1564` — `Fix DAILY_INPUT restore formula contract`

Native X proof checkpoint:

`921422f` — `Record green native X restore proof`

## Close-day durable history status — H2 closed

The earlier Y candidate failed before persistence because clean days were rejected by DAILY_INPUT preparation. Y is frozen failed evidence.

Bounded fix:

- `4ea05f4` — `Allow clean days in close-day preparation`
- `2b457df` — `Cover clean close-day preparation`

Fresh green close-day/history proof:

`Excel/previews/UNIFIED_CLOSE_DAY_HISTORY_20261101_Z.xlsm`

Operator-confirmed native Z flow completed successfully:

- focused close-day/history regression gate green,
- fresh Z build green,
- read-only preflight green,
- native `CloseOperationalDay` executed once successfully,
- post-close inspector green.

Exact inspector field values were not pasted, so do not invent them.

Checkpoint:

`eed0eb0` — `Record green native Z close-day proof`

H2 durable close-day persistence is therefore closed/operator-confirmed.

## Closed-day correction/version chain — H3 backend green

The H3 backend now has operator-confirmed native proof.

Focused source gate:

`35 passed in 3.23s`

The implemented H3 stack includes:

- pure-core amendment/version-chain contract,
- preservation of previous finalized snapshot,
- explicit `SUPERSEDED` status for the prior version,
- replacement `CURRENT_FINAL` snapshot with exactly `version + 1`,
- `supersedes_snapshot_id` linkage,
- append-only `DAY_AMENDMENT_STARTED` and `DAY_AMENDMENT_FINALIZED` events,
- atomic native Excel persistence in one COM session,
- no `Save()` until every preflight and semantic read-back passes,
- read-only amendment preparation,
- source SHA-256 binding between preparation and apply,
- post-save semantic verification,
- independent amendment outcome inspector.

Fresh green native artifact:

`Excel/previews/UNIFIED_DAY_AMENDMENT_20261101_AB.xlsm`

Observed inspector output:

```text
DAY AMENDMENT OUTCOME OK
Date: 2026-10-30
Version: 1 -> 2
Current snapshot: finalized:2026-10-30:v2
Therapist/day history rows: 16
```

This proves:

- version 1 is preserved as superseded history,
- version 2 is the new current final snapshot,
- the version chain is contiguous,
- the current amended snapshot has zero unresolved sessions by contract,
- therapist/day history exists for v2,
- amendment events are present and correctly linked under the inspector contract.

Checkpoint:

`19fd49c` — `Record green native AB day amendment proof`

AB is frozen green evidence and must not be reused or repaired in place.

AA is not authoritative proof. A safety stop showed AA already existed, after which a copy command was still issued. Freeze AA as uncertain evidence and never reuse it.

## App-wide navigation convention

`Save & Exit` is an application-shell action, not a MASTER-only feature.

Canonical behavior comes from `modMasterToolbar.ExitApplication` and appears on:

- `MASTER_SCHEDULE`,
- `DAILY_INPUT`,
- `THERAPIST_DAILY`,
- `REPLACEMENTS`.

It saves the workbook, restores the normal Excel interface, and exits/closes the application workbook.

`Κλείσιμο ημέρας` and future `Διόρθωση κλεισμένης ημέρας` are business operations. They must remain distinct from `Save & Exit` and must not duplicate or silently replace it.

## Important interpretation of diagnostic logs

The remaining `%TEMP%` restore / DAILY_INPUT error logs observed after X had timestamps around 18:44 and belong to the earlier failed W run. X restored successfully at approximately 19:06. Do not treat those stale logs as X failures.

## Small post-recovery usability follow-ups

These are not blockers for history/statistics work:

- when a patient is marked `διακομισμένος`, the visible status text may still show strike presentation,
- patient-absence ledger `FromText` currently says only `Κανονικό πρόγραμμα`; a later usability enhancement should show the original therapist and scheduled time, reusing the same scheduling/replacement facts already used in therapist-absence workflows.

Do not reopen the recovery track solely for these cosmetic/history-display enhancements.

## Current application contract

`modCloseDayAction` is already present in `REQUIRED_APP_COMPONENTS` in `Python/rehab_excel/application_contract.py`.

Therefore the older 2026-10-30 close-day checkpoint instruction to promote `modCloseDayAction` into the contract is obsolete.

## Exact next step

Continue H3 with the explicit user-facing closed-day correction workflow.

The next implementation slice must:

1. expose a separate `Διόρθωση κλεισμένης ημέρας` action in the application shell,
2. keep correction separate from ordinary DAILY_INPUT editing and from `Save & Exit`,
3. require an explicit amendment reason/summary before persistence,
4. prepare the amendment read-only first,
5. apply only the hash-bound prepared payload,
6. preserve the existing v1→v2 atomic/version-chain guarantees,
7. use a fresh uniquely named workbook for every native UI smoke,
8. only after native UI proof move on to H4 historical reporting/statistics.

Do not restart DAILY_INPUT or close-day recovery debugging unless new evidence specifically points there.

## Roadmap after H3 UI integration

### H4 — first historical report slice

Report at least:

- therapist,
- day,
- occupied timeslots,
- active-session count,
- final operational outcome counts,
- actual workload,
- planned workload when available.

Then add weekly therapist workload history/trend.

### H5 — patient historical statistics

Add:

- scheduled/delivered,
- missed/no-show,
- department cancellation / specific-session cancellation,
- patient absence days/reasons,
- replacement/suspension outcomes,
- later 15-day progress trend.

### H6 — therapist profile/statistics

Add:

- current workload,
- historical workload/trend,
- absence days/reasons,
- replacements/history,
- scheduled vs delivered.

## Native artifact rule

Freeze prior smoke artifacts. Never repair/reuse them.

- W: failed restore evidence only.
- X: green apply/restore evidence only.
- Y: failed close-day preparation evidence only.
- Z: green close-day/history proof only.
- AA: uncertain amendment candidate, never reuse.
- AB: green H3 amendment/version-chain proof only.

Every new native UI test must use a fresh uniquely named workbook.

## Retired approach

Do not revive the post-build recovery patch/wrapper path:

- `Python/tools/patch_native_restore_recovery.py`
- `Python/tools/build_unified_preview_native_recovery.py`

Normal builds use only:

`Python/tools/build_unified_preview.py`

## Safety essentials

- production baseline `Rehab_Center_System_v27_1.xlsm` is immutable,
- unique fresh preview for every native test,
- preserve source hash and VBA,
- finalized day must always have unresolved/orphan sessions = 0,
- no broad THERAPIST_DAILY clearing,
- no blind alphabetic rebuild loops,
- Python tests before native proof,
- native proof before integration,
- no silent destructive rewrite of historical snapshots.

## User working preference

Continue proactively without waiting for repeated `ok`. Ask for user action only when a genuinely local/native result is required. Keep detailed checkpoint notes for every meaningful outcome so a future conversation never needs to rediscover the same ground.


## Latest checkpoint — 2026-11-04: H7 accepted, protection audit next

H7 patient/therapist statistics and integrated toolbar are now **user-confirmed functional** on disposable BF:
`Excel/previews/UNIFIED_PATIENT_HISTORY_H7_20261104_BF.xlsm`.

Evidence:
- 26 focused source tests passed in 4.87s.
- BF independent read-only integrated audit passed.
- User manually confirmed all functions worked correctly: toolbar placement, RefreshAll, both statistics reports, and direct return to THERAPIST_DAILY.
- RefreshAll is retained; it invokes six operational procedures.
- Both history report sheets are visible; technical history sheets remain veryHidden.

Do not patch or reuse BF; it is frozen green smoke evidence, not production.

**Current active task: final worksheet edit-protection hardening.**
Read:
- `Documentation/CHECKPOINT_H7_BF_MANUAL_ACCEPTANCE_AND_PROTECTION_NEXT_2026-11-04.md`
- `Documentation/BACKLOG_FINAL_WORKSHEET_PROTECTION_2026-11-03.md`

Next exact command after pull and with Excel closed:
```powershell
python -m pytest Tests/test_workbook_protection_audit.py -q
python .\Python\tools\audit_workbook_protection.py `
  ".\Excel\previews\UNIFIED_PATIENT_HISTORY_H7_20261104_BF.xlsm"
```
The new audit is read-only. Share full output. Do not implement blanket protection until each sheet's intended edit zones and macro/form write zones are mapped. Protecting sheets is the next milestone, but no Protect/Unprotect changes have yet been made.

## Protection audit follow-up — 2026-11-04

The first five-test run had 4 passed, 1 failed because the test expected an explicit `"UsedRange.Locked"` source literal. The audit already queried the value; diagnostic output is now a dedicated `UsedRange.Locked:` label. Protection allowance reporting now runs for every worksheet. Fix commit: `1d65d90`.

Operator also issued the read-only audit command but did not paste its output. Do not infer results. Pull `1d65d90`, rerun `python -m pytest Tests/test_workbook_protection_audit.py -q`, then rerun the read-only audit on frozen BF and provide the full output. No sheet protection changes yet.

## 2026-11-04 protection inventory received

BF read-only audit completed successfully and is documented in `Documentation/CHECKPOINT_H7_BF_MANUAL_ACCEPTANCE_AND_PROTECTION_NEXT_2026-11-04.md`. 18/23 worksheets are currently unprotected; five are protected (PATIENT_HISTORY_REPORT and four technical history sheets). Workbook ProtectStructure=False. All UsedRange.Locked=True but this does not enforce editing restrictions while ProtectContents=False. Technical histories remain veryHidden. No sheet protection has been changed.

A test assertion still failed because source contained `"UsedRange.Locked:"` while test requires exact `"UsedRange.Locked"`. Corrected to `print("UsedRange.Locked", locked_label)`, commit `e89e36f`. Pull and rerun `python -m pytest Tests/test_workbook_protection_audit.py -q`. After green, begin read-only source audit of sanctioned VBA/Python write ranges before designing any protection change.

## 2026-11-04 update — protection audit tests GREEN, VBA write map underway

Operator reran `Tests/test_workbook_protection_audit.py` and reported **5 passed in 0.64s**. This validates the read-only sheet protection inventory helper.

Full tracked-source write map is documented in:
`Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`.

Key confirmed details:
- DAILY_INPUT manual entry zones are dynamic but current BF spec resolves to therapist A7:F16 and patient A21:E40; B2 is a generated date.
- MASTER_SCHEDULE, THERAPIST_DAILY, PATIENTS, PATIENT_PLANNER, OUTPATIENT_SCHEDULE, SETTINGS, and history/ledger sheets have known macro/backend write paths.
- Python COM backends use separate Excel instances, so session UserInterfaceOnly does not authorize them automatically.
- workbook structure protection cannot be enabled blindly because multiple workflows create sheets dynamically.
- several sheets remain unresolved because RefreshAll calls workbook-embedded macros not fully represented by tracked source.

A new read-only VBA source inventory was added:
`Python/tools/audit_vba_write_surfaces.py` and `Tests/test_audit_vba_write_surfaces.py`.
The inventory reads all VBA components in BF read-only and reports sheet references, content/format writes, visibility, protection, and workbook state changes. No protection implementation has been applied.

Next command after pull:
```powershell
python -m pytest Tests/test_workbook_protection_audit.py Tests/test_audit_vba_write_surfaces.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Protection diagnostics tests failed" }

python .\Python\tools\audit_vba_write_surfaces.py `
  ".\Excel\previews\UNIFIED_PATIENT_HISTORY_H7_20261104_BF.xlsm"
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: VBA write-surface audit incomplete" }
```
Expected 8 passed. Share the complete VBA inventory. BF remains frozen smoke evidence; do not patch BF or production.

## 2026-11-04 — exact BF protection audit received and reviewed

Operator uploaded `H7_PROTECTION_AUDIT.txt`. It reports `ReadOnly=True`, `Workbook unchanged: True`, 23 worksheets, `ProtectStructure=False`, and `ProtectWindows=False`. 18 sheets have `ProtectContents=False`; five are protected. Every sheet reports `UsedRange.Locked=True`, but Locked has no enforcement on the 18 sheets while ProtectContents=False. The exact per-sheet visibility, UsedRange and cell counts are recorded in `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`.

Important discovery: `THERAPIST_HISTORY_REPORT` is visible, blank (UsedRange A1), and unprotected in BF. Its report renderer also lacked guaranteed re-protection after an error occurring after `Unprotect`. This is a real, narrowly scoped gap. Test-first fix:
- `45ed8c9`: add tests for protection after install and error cleanup.
- `9a1574e`: therapist report VBA cleanup always re-protects with `DrawingObjects:=False, Contents:=True, Scenarios:=True`; installer protects the blank report immediately after creating buttons and verifies ProtectContents=True / ProtectDrawingObjects=False.

No native workbook has been changed by these source edits. BF remains frozen. Next: pull and run `python -m pytest Tests/test_therapist_history_ui.py -q`. If green, prepare a uniquely named fresh H7 protection smoke and verify blank-sheet protection, report refresh in all modes, clickable buttons, and error cleanup. Do not yet implement broad protection for the other 17 sheets; intended user-entry zones and all write paths must be reconciled first.

The VBA scanner's 1,146 matching lines across 64 components are lexical candidates, not 1,146 proven writes. It includes sheet references, reads, formatting, visibility and protection properties. Use the full audit output for semantic classification, not direct unlock-range decisions.


## Active protection slice — therapist report only (2026-11-04)

BF is frozen, functionally accepted evidence. Its read-only audit showed 18 unprotected sheets, including a blank visible `THERAPIST_HISTORY_REPORT`. No blanket worksheet protection has been applied.

The targeted therapist report protection fix is in source:
- `45ed8c9`: regression tests for protection after install and on VBA error cleanup.
- `9a1574e`: VBA cleanup always re-protects after report failure; installer protects the blank report sheet while keeping shapes clickable.
- `5c3aaea`: installer saves, closes, then reopens in a separate `ReadOnly=True` Excel session and verifies persisted module, visible report, `ProtectContents=True`, `ProtectDrawingObjects=False`, toolbar binding, and veryHidden technical sheets.
- `870c1db`: test requires this persisted read-only audit.

The operator's first run passed 12 focused tests in 3.69s. Since then the read-only persisted verification and one regression test were added. Rerun the now-13-test gate:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

python -m pytest Tests/test_therapist_history_ui.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Therapist report tests failed" }
```

If green, create a fresh BG from the trusted H6 source (not BF) using the existing integrated installer:
```powershell
python .\Python\tools\prepare_h7_integrated_ui_smoke.py `
  --source .\Excel\previews\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm `
  --output .\Excel\previews\UNIFIED_PATIENT_HISTORY_H7_20261104_BG.xlsm
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BG preparation failed; freeze BG, do not retry or repair" }
```

The preparation script installs unified day-save UI, therapist history UI (now including saved read-only protection verification), and patient history UI. It refuses overwrite and verifies the source/destination SHA-256 before install. After successful BG preparation, run:
```powershell
python .\Python\tools\audit_workbook_protection.py .\Excel\previews\UNIFIED_PATIENT_HISTORY_H7_20261104_BG.xlsm
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BG protection audit incomplete" }
```

Expected BG protection delta: therapist report is now protected (`ProtectContents=True`) while its drawing objects remain unprotected/clickable; the other 17 unprotected worksheets are unchanged. Then manually verify therapist statistics open and daily/weekly/monthly/overall views refresh, report buttons work, and patient report/previous navigation remain unchanged. Do not protect any additional sheet until the embedded VBA inventory and human edit zones are reconciled. BF and AZ remain frozen source/evidence; never overwrite them.

## BG native smoke failed; positional COM protection correction in progress — 2026-11-04

The operator ran the new 13-test gate. Result: `12 passed, 1 failed`. The only failing test was stale: it searched for the technical sheet list inside `install_therapist_history_ui`, while implementation correctly moved it into `_audit_persisted`. Test corrected to inspect the helper.

The subsequent BG preparation reached therapist report install and failed with `Therapist-history report buttons must remain clickable`. BG is frozen, failed evidence: do not reopen/edit/repair/reuse/overwrite. AZ and BF remain unchanged.

Source corrections:
- `03f6afb`: explicit positional COM call `Protect("", False, True, True)`, explicit empty-password Unprotect, precondition checks, and detailed state error.
- `d8e8418`: persisted audit now reports ProtectContents/ProtectDrawingObjects values and verifies all five report buttons are visible and have OnAction.
- `27339cf`, `5beda80`: test corrections and new assertions.
- `fd551a3`, `5c766ff`: include all four technical history sheets in veryHidden verification.

The focused suite now contains 15 tests. Next:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest Tests/test_therapist_history_ui.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Therapist report tests failed" }
```
Expected 15 passed. Only then create new `BH` from AZ (not BG), with unique destination `UNIFIED_PATIENT_HISTORY_H7_20261104_BH.xlsm`. Freeze BH on any failure. Do not suppress the button/protection assertion. New error text will include actual ProtectContents and ProtectDrawingObjects values. No broad protection implementation until this targeted report protection passes.


## AUTHORITATIVE LATEST RESUME — 2026-11-04: BG failed, 15-test gate pending

For a new conversation, first read:
1. `Documentation/ONBOARDING.md`
2. `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md` (exact state, safety rules, commands)
3. This file
4. `Documentation/CHECKPOINT_H7_BF_MANUAL_ACCEPTANCE_AND_PROTECTION_NEXT_2026-11-04.md`
5. `Documentation/WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`

This dated checkpoint supersedes earlier sections above wherever they still say BG is the next smoke or that only a 13-test gate is required.

Current state:
- BF is accepted, green, frozen evidence. Do not patch/reuse.
- AZ is the trusted source workbook. Do not modify.
- BG is a failed, frozen smoke. Preparation stopped at therapist report protection verification. Do not reopen, repair, reuse, or overwrite.
- Only the blank visible THERAPIST_HISTORY_REPORT protection slice is in scope. No broad worksheet protection.
- Latest source gate contains 15 tests and has NOT YET BEEN rerun after the latest COM/test corrections.

Immediate next operator action, with Excel closed:
```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

python -m pytest Tests/test_therapist_history_ui.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Therapist history tests failed" }
```
Expected 15 passed. Do not prepare any workbook unless all 15 pass.

Only after green, create a new BH from AZ (never from BG, never over BF):
```powershell
$source = ".\Excel\previews\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm"
$output = ".\Excel\previews\UNIFIED_PATIENT_HISTORY_H7_20261104_BH.xlsm"
if (!(Test-Path -LiteralPath $source)) { throw "SAFETY STOP: AZ source missing" }
if (Test-Path -LiteralPath $output) { throw "SAFETY STOP: BH exists; do not overwrite" }
python .\Python\tools\prepare_h7_integrated_ui_smoke.py --source $source --output $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BH preparation failed; freeze BH" }
```
Then run read-only protection audit on BH and manually verify report entry, all four modes, five report buttons and return navigation. Expected therapist report state: ProtectContents=True and ProtectDrawingObjects=False. All four technical history sheets must remain veryHidden. If BH fails, freeze it and stop.

The actual COM root cause of BG has not yet been established. The latest implementation uses positional Excel COM Protect arguments and reports observed ProtectContents / ProtectDrawingObjects values. Do not suppress the assertion or protect drawing objects to make it pass.

Full recovery packet: `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md`.

## 2026-11-04 update — 15-test gate GREEN; BH native smoke authorized

Operator confirmed `Tests/test_therapist_history_ui.py`: **15 passed in 4.11s**. This supersedes the preceding pending-test status.

Next step is now authorized: create a fresh `UNIFIED_PATIENT_HISTORY_H7_20261104_BH.xlsm` from trusted `UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm`, following the exact safety-checked command in `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md`. Excel must be closed; refuse any existing BH destination. BG remains frozen failed evidence. BF remains frozen accepted evidence. AZ remains trusted and unchanged.

If BH preparation succeeds, run the read-only workbook protection audit and share its complete output. Do not manually test or continue to broader worksheet protection until the audit confirms the intended narrow delta.

## AUTHORITATIVE LATEST RESUME — 2026-11-04: BH failed; patient-report installer regression isolated

**Do not follow the earlier instruction to manually test BH.** The complete BH read-only audit was received. Therapist report protection is correct, but `PATIENT_HISTORY_REPORT` is unexpectedly unprotected. BH is frozen failed evidence; do not repair, reuse, or overwrite it.

Root cause is confirmed in source: `install_patient_report_components()` calls `report.Unprotect()` and clears the sheet, then returns without re-protecting it. The patient installer audit did not check the protection properties. The patient report renderer re-protects after a report render, which explains why BF's manually used report appeared protected.

Source correction has been committed:
- `81a8615`: two patient installer protection regression tests.
- `0fd7435`: protect blank patient report at install with positional COM args and verify both protection flags.
- `61ebf11`: verify patient report protection in the install audit and persisted read-only reopen.

Tests have **not** yet been run after these changes. Next, with Excel closed, pull and run the combined 33-test gate specified in `Documentation/SESSION_RECOVERY_H7_PROTECTION_BG_FAILURE_2026-11-04.md`. Only if all 33 pass, create a fresh `BI` from trusted `AZ`, never from BH/BG/BF. Run the complete read-only audit. The expected state is that both patient and therapist report sheets are protected with DrawingObjects=False, while the four technical history sheets remain protected and veryHidden. Do not click-test or accept BI until that audit passes.

Artifact ledger: AZ trusted/frozen; BF accepted/frozen; BG failed/frozen; BH failed/frozen due patient-report protection regression; BI next candidate, gated by 33 tests.

## AUTHORITATIVE LATEST RESUME — 2026-11-04: 33-test gate GREEN; BI next

Operator confirmed the combined H7 protection regression gate: **33 passed in 4.13s**.

The verified breakdown from the four current test files is 15 therapist UI + 7 patient UI + 8 integrated toolbar/patient-order + 3 previous-screen navigation = 33. This corrects the stale 32-test breakdown in the recovery packet's earlier section; the latest exact test result is authoritative.

Next, with Excel closed:
1. Pull the latest `work/history-statistics-rebuild` branch.
2. Create fresh `UNIFIED_PATIENT_HISTORY_H7_20261104_BI.xlsm` from trusted `UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm`.
3. Refuse an existing BI destination. Do not use BG/BH/BF.
4. Run the complete read-only protection audit against BI.
5. Do not manually interact with BI unless the entire audit passes.

Exact PowerShell commands:

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

$source = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H6_20261103_AZ.xlsm"
$output = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H7_20261104_BI.xlsm"

if (!(Test-Path -LiteralPath $source)) { throw "SAFETY STOP: AZ source missing" }
if (Test-Path -LiteralPath $output) { throw "SAFETY STOP: BI already exists; do not overwrite" }

python .\\Python\\tools\\prepare_h7_integrated_ui_smoke.py --source $source --output $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BI preparation failed; freeze BI" }

python .\\Python\\tools\\audit_workbook_protection.py $output
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: BI read-only audit failed; freeze BI" }
```

Expected: both `THERAPIST_HISTORY_REPORT` and `PATIENT_HISTORY_REPORT` have `ProtectContents=True` and `ProtectDrawingObjects=False`; all four technical history sheets remain protected and veryHidden; no unrelated worksheet protection changes; audit reports `ReadOnly: True` and `Workbook unchanged: True`.

If BI preparation or audit fails, freeze BI and share the complete output. If the read-only audit passes, then perform the manual integrated report/toolbar acceptance. No broad protection of other worksheets is authorized yet.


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

## AUTHORITATIVE LATEST RESUME — 2026-11-07: BI functional UX feedback; H8 analytics dashboard now priority

The operator has reviewed the BI manual UI and supplied substantive changes required before H7/H8 product acceptance:
- RefreshAll asks for multiple OK dialogs; button's need is questioned. If retained, one terminal success message only, never false success on error.
- Patient statistics must show **patient names**, not codes.
- Therapist four period views look identical and «Ημέρες» shows 1. Confirm history coverage and make finalized-day count and period boundaries explicit; do not assume a period aggregation bug without multi-day evidence.
- Therapist workload, genuine therapist absence facts, replacements and other core KPIs must be clearly and comprehensively shown. Existing workload percentages are in source but hidden in a wide table; the therapist historical schema has no independently proven absence-count field.
- Patient participation rate and meaningful derived outcome percentages are missing.
- Both overall and per-patient/per-therapist views require prominent, legible charts with correct period, denominator, trend and missing-data handling.

**Acceptance disposition changed:** BI source gate + install + protection audit GREEN, but BI **not UX/product accepted**. Do not label H7 complete, do not perform broad protection of remaining 17 sheets, and do not patch or overwrite BI. Freeze BI as source of operator findings; AZ/BF remain frozen; BG/BH failed frozen.

The authoritative specification, source-grounded observations, acceptance rules, order, unresolved policy decisions and test gates are in:
`Documentation/H8_STATISTICS_DASHBOARD_OPERATOR_FEEDBACK_2026-11-07.md`.

Work continues in source with priority: RefreshAll call-chain audit, patient-name join, period coverage banner and KPI definitions, then native Excel dashboard charts with per-person drilldowns. Do not invent an absence KPI or attendance denominator before source contracts are validated. The next native smoke must use a new suffix and follow source test and read-only audit gates. No new workbook has been produced for this feedback yet.

## Source checkpoint — 2026-11-07 H8 implementation (native gate pending)

Operator requested implementation without further approval. Tracked source commits have now changed the patient TSV and VBA renderer to show registry names and `Συμμετοχή %` (performed/scheduled), with strict duplicate-ID rejection, safe unknown-name fallback and zero denominator as empty; both patient outcome and therapist planned/actual slot overview native charts have been added to report VBA with single named chart deletion/rebuild on mode switch. Therapist report explains its finalized-day coverage. Existing related tests have been aligned to the changed schema/layout, and a new `Tests/test_h8_patient_names_and_participation.py` covers these source contracts.

The source checkpoint and exact next PowerShell source-test gate are in `Documentation/H8_STATISTICS_DASHBOARD_OPERATOR_FEEDBACK_2026-11-07.md` (latest section). **No tests have been reported after this source edit and no native H8 workbook exists.** BI is frozen diagnostic evidence, not an installation target. Further requirements still open: RefreshAll subordinate dialog diagnosis/remediation, full patient/therapist per-person charts, absence source/provenance, multi-period tests and acceptance. Do not claim H8 complete or authorize general protection.

## Operator source regression result — 2026-11-07: 50 GREEN

The operator ran the exact combined 7-file H8/H7 gate specified in `Documentation/H8_STATISTICS_DASHBOARD_OPERATOR_FEEDBACK_2026-11-07.md` and confirmed **50 passed in 3.71s**. This supersedes the previous status saying no source tests had been reported for the first H8 slice. The first H8 names/completion/overview-chart source gate is GREEN. This is **not native Excel verification** and does not accept BI's UX or finish H8. Continue next H8 source slices and rerun their tests before a new, unique native workbook; never alter frozen AZ/BF/BG/BH/BI.

## H8 next code slice — 2026-11-07: per-person chart drilldown source staged

After the operator's `50 passed in 3.71s` H8/H7 source gate, source commits added:
- `57d7220`: patient `ShowSelectedPatientChart` to redraw one native chart for the selected patient row. Mode/Back buttons remain; worksheet protected again on success/error. Selecting outside a data row produces an informational message without mutating content.
- `2dca8ac`: therapist `ShowSelectedTherapistChart` with the same selection and protection contract.
- `fbde9a1` and `a3ecbcc`: report windows freeze only top controls (row 4), allowing scrolling to charts and detailed data.
- `186ce00`, `5531c28`: corresponding source regression tests.

**Critical state:** those per-person chart changes were committed **after** the reported 50-test green run. They are **not yet tested by the operator**, and no native H8 workbook exists. They do not prove the Excel COM rendering or charts are correct. The remaining user requirements include genuine therapist absences with source provenance, clean RefreshAll single-message flow, robust multi-day/multi-period coverage and final individual trends, plus native acceptance. Frozen BI remains unmodified. Do not create new smoke until fresh source regression tests pass.

Next targeted command (Excel closed):

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }
python -m pytest `
  Tests/test_h8_patient_names_and_participation.py `
  Tests/test_patient_history_ui_h7.py `
  Tests/test_patient_history_reports_h7.py `
  Tests/test_h7_patient_mode_switch_and_toolbar_fix.py `
  Tests/test_therapist_history_ui.py `
  Tests/test_h7_integrated_toolbar_and_patient_order.py `
  Tests/test_h7_history_previous_screen_navigation.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 drilldown regression tests failed" }
```

After source green, continue trusted source inventory and single-message RefreshAll remediation before a fresh uniquely named H8 native smoke. This is a source checkpoint, not release authorization.

## Operator proof — 2026-11-07, H8 per-person chart source gate GREEN

The operator confirmed the **seven-file targeted regression suite completed: `52 passed in 5.51s`**. This result is later than the per-person chart source commits `57d7220`, `2dca8ac`, `fbde9a1`, `a3ecbcc`, `186ce00`, and `5531c28`. Thus the current committed patient/therapist native chart source contracts and H7 report regressions passed source tests. It does **not** prove chart behavior in live Excel, VBA procedure interactions, read-only protection after chart interaction, single-message RefreshAll behavior or genuine therapist-absence KPIs. No H8 native workbook has been created or accepted. Preserve AZ/BF/BG/BH/BI frozen. Priority is remaining source audit / targeted remediation and then a fresh uniquely named native workbook with complete persisted state audit before manual tests.

## H8 RefreshAll diagnostic bridge staged after 52 GREEN (2026-11-07)

The operator's previous seven-file gate returned **52 passed in 5.51s**. Since then, source commits `00eb3d4` and `012a936` added `Python/tools/audit_h8_refresh_dialogs.py` plus three focused tests. This is a new **read-only** VBA dependency/dialog candidate audit. It does not execute macros, change Excel, patch Module3 or claim that lexical MsgBox sites necessarily appeared at runtime. It recursively inspects `RefreshAll` and its six known operational delegates; missing/ambiguous VBA definitions fail closed. Every exit closes the workbook `SaveChanges=False`.

**Next exact gate with Excel completely closed** (new tests were not part of the operator's 52-pass confirmation):

```powershell
git pull --ff-only origin work/history-statistics-rebuild
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: Git pull failed" }

python -m pytest Tests/test_h8_refresh_dialog_audit.py -q
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 refresh audit source tests failed" }

$proof = ".\\Excel\\previews\\UNIFIED_PATIENT_HISTORY_H7_20261104_BI.xlsm"
if (!(Test-Path -LiteralPath $proof)) { throw "SAFETY STOP: frozen BI not found" }

python .\\Python\\tools\\audit_h8_refresh_dialogs.py $proof
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: H8 RefreshAll audit incomplete or failed" }
```

Return the full diagnostic output, particularly each `DIALOG CANDIDATE` and `MISSING PROCEDURE` line. This is non-mutating inspection of **frozen BI**; do not click any refresh buttons, save BI, run installers or create the next H8 workbook. Once authoritative call sites are established, make targeted source-safe dialog cleanup while preserving all six operational effects and failure notifications. Analyst must not blindly suppress intermediate error or confirmation prompts.

**Other pending H8 work:** therapist absence history provenance/definitions, full individual trend charts across multiple finalized periods, new source and Excel COM native chart proof, patient metric cancellation-policy semantics. Current source status is 52-pass gate for previous per-person chart slice; **the new refresh diagnostic source tests are still pending**.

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

## Operator BJ native build and independent audits GREEN — 2026-11-07

Operator supplied full PowerShell transcript for fresh `Excel/previews/UNIFIED_PATIENT_HISTORY_H8_20261107_BJ.xlsm`, created from trusted frozen AZ after **63 passed in 5.63s**. All three required gates completed:

- Builder: `H7 INTEGRATED COPY VERIFIED`, `UNIFIED DAY SAVE UI INSTALL OK`, `THERAPIST HISTORY UI INSTALL OK`, `H7 PATIENT HISTORY UI INSTALL OK`, `H7 INTEGRATED UI INSTALL OK`, `H8 REFRESH ONE-MESSAGE INSTALL OK`, `H8 DASHBOARD PREPARATION OK`. Source and older frozen evidence unchanged. Persisted VBA reopen checks OK.
- Independent worksheet audit: `ReadOnly: True`, `Worksheet count: 23`, `Workbook unchanged: True`, `WORKBOOK PROTECTION AUDIT COMPLETE`. Both `PATIENT_HISTORY_REPORT` and `THERAPIST_HISTORY_REPORT`: `ProtectContents=True`, `ProtectDrawingObjects=False`, `ProtectScenarios=True`, visible. Four technical sheets `FINALIZED_DAY_SNAPSHOTS`, `THERAPIST_DAY_HISTORY`, `PATIENT_SESSION_HISTORY`, `DAY_HISTORY_EVENTS`: `Visible=2`, `ProtectContents=True`, `ProtectDrawingObjects=True`. Other 17 worksheets remain at unprotected baseline, without blanket changes.
- Independent integrated audit: `ReadOnly: True`; `RefreshAll` canonical button caption `ΑΝΑΝΕΩΣΗ`, left=170 top=563.6; therapist and patient history controls at left=270 and 424, same top; all expected four VBA modules present; reports visible, technical sheets veryHidden; `H7 INTEGRATED AUDIT OK; workbook not changed`.

**Disposition:** BJ *native creation/persisted installation/protection/navigation read-only audits GREEN*. **Manual Excel UX/functional acceptance is PENDING**, including actual chart creation, modes, patient names, individual selected-person chart, KPI and 1-message refresh; do not claim overall H8 green or future production readiness. No output suggests a failed audit or failed build. BJ is the sole authorized disposable manual candidate; do not reinstall/rebuild/overwrite it.

### Next safe manual operator smoke (BJ only)

Open BJ in native Excel with macros enabled. Do not alter production workbook, save/close day, amend history or run arbitrary macros. First test patient stats entry, view name and completion %, overview chart, select a **data row** then `Γράφημα ασθενή`, change daily/weekly/monthly/overall and `← Προηγούμενη`. Then therapist stats: planned/actual workload graph, data-row `Γράφημα θεραπευτή`, four periods and return. Do not interpret a single finalized day as an aggregation failure; the source report uses only CURRENT_FINAL days. Preserve report protection: buttons and chart clickability without allowing manual cell writes. Finally click `ΑΝΑΝΕΩΣΗ` **once only** after checking the previous report UI, and observe expected single terminal `Όλα ενημερώθηκαν.` with no intervening success dialogs. The six operational refresh functions still need actual effect verification; if an error, multiple dialogs, chart failure, missing name, incorrect %, inaccessible button, or odd content occurs: STOP, record exact message/screen and freeze BJ as diagnostic. Do not retry installer or manually patch BJ. Report successful per-screen evidence before marking any manual acceptance.

Known remaining H8 scope: therapist-absence source provenance and genuine absence KPI, adjusted clinical participation denominator policy, richer multi-period per-person trends, full sheet write-path protection. The two current reports have initial overview and selected-row charts, not yet full longitudinal dashboards.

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


## AUTHORITATIVE LATEST RESUME — 2026-11-12 (this supersedes ALL earlier "next" commands)

The canonical full recovery/operator handbook is `Documentation/AUTHORITATIVE_RESUME_20261112.md`. **Read it next.** Last operator output: focused tests **42 passed in 3.06s**, native synthetic recurring identity migration **179 IDs verified**, original frozen CC unchanged, synthetic H8 history unchanged (25 days/522 patient-session rows/150 therapist days/150 attendance facts/25 finalization events). Recorded at `Documentation/NATIVE_SYNTHETIC_RECURRING_ID_MIGRATION_20261112.md` commit `78de466`.

Three frozen successful native proofs, never overwrite, re-run, or use for further modification:
1. `Excel/previews/UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm`
2. `Excel/previews/UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm`
3. `Excel/previews/UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm`

Canonical synthetic source remains `Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm` and stays immutable. GitHub `work/history-statistics-rebuild` latest verified code run `43313086923`: **1646/1646 full Python tests on each Windows/Linux**, targeted Windows **182/182**. Both verify Python and mock COM only, **not** native Excel event writing.

`Python/rehab_excel/recurring_change_event_source.py` now implements a strict read-only optional effective-dated `RECURRING_CHANGE_EVENTS` schema. No event has been saved on actual Excel, no permanent therapy change/rollback native proof or UI exists. The current work is to build a separate synthetic-only event append plan and then native one-shot Save/reopen/rollback on a NEW output path; do not reuse any frozen A. Real-patient transfer/admission stays blocked by unresolved identities, held cells and shared-slot conflicts; do not publish real trial MASTER. See full exact workflow, source files, safety guards, privacy, what remains and commands in `AUTHORITATIVE_RESUME_20261112.md`.

**Safe source tests** from repository root on Windows (no Excel needed): `python -m pytest Tests/test_recurring_therapy_changes.py Tests/test_recurring_change_preview.py Tests/test_stable_recurring_ids.py Tests/test_recurring_id_migration_plan.py Tests/test_install_synthetic_recurring_ids_native.py Tests/test_recurring_change_event_source.py -q`. Full suite: `python -m pytest Tests -q --disable-warnings --maxfail=35`. Always first `git pull --ff-only origin work/history-statistics-rebuild`; if it fails, stop. Never execute historical native runbooks again using existing filenames. After any failure freeze the candidate and use a new name after a code fix. No current operator task is requested.



## AUTHORITATIVE APPEND-PLAN CHECKPOINT — 2026-11-12 (most recent)

Follow `Documentation/AUTHORITATIVE_RESUME_20261112.md` for full operator rules, frozen files and private-data boundaries. New source-only append-plan commits: `a0791a3` core `recurring_change_append_plan.py`; `3a44486` regression tests; `38b3b28` GitHub Linux/Windows CI integration. The planner binds a candidate EventID to immutable AssignmentID, previously observed schedule entry, current event history, strict append chronology and source SHA256. No workbook write has been implemented or permitted.

Do NOT run the prior native Excel A runbooks again. Do NOT claim this plan is a native Excel event append or verified rollback. Exact source test command from repo root: `python -m pytest Tests/test_recurring_change_append_plan.py Tests/test_recurring_change_event_source.py Tests/test_recurring_change_preview.py Tests/test_recurring_therapy_changes.py -q`. Stop on failure; review latest workflow `diomil-synthetic-safety.yml` and report both Windows/Linux complete-regression results. Next: close any test gaps, establish a fresh synthetic-exclusive native event append write/readback/rollback design. The validated earlier operator outcome remains 179 IDs and unchanged original CC.

**Append-plan source gate now GREEN:** GitHub Actions `43314844755` at `38b3b28`, complete regression **1,652/1,652 Windows and Linux**; Ubuntu targeted **188/188**, all four jobs green. No native event write proof. Frozen synthetic candidates A remain untouched. Documentation-only commits do not authorize Excel execution.


## 2026-11-13 priority checkpoint: real-source integrated trial demo

The user explicitly reconfirmed that the **next visible milestone is a single usable Microsoft Excel demo built from the recently supplied real clinic schedule**, with already implemented Diomil mechanisms. This real-source demo was in preparation before recent synthetic H10/recurring-change work. Do not restart the architecture or substitute another purely synthetic statistics demo.

**Immediate next steps:** inspect existing private real-source review and read-only admission pipeline (Python/rehab_excel/trial_admission_gate.py, Python/tools/preflight_trial_excel_sources.py, and tests). Find latest actual private staging/preflight evidence and re-evaluate unresolved patient identity, source cells, patient-time conflicts and shared provider slot decisions. The historical figures **61 ambiguous cells and 11 candidate overlaps** are staging observations, not an approved or necessarily current census. Do not silently import, fabricate, auto-approve, publish or leak private patient records.

Identify native-proven application mechanisms and assemble a NEW isolated, never-before-used macro-enabled trial candidate with only verified facts. Newer recurring-event writeback/rollback may remain disabled pending separate native proof. Preserve immutable baseline, private source, synthetic CC and all frozen evidence. Require source hashes, no-overwrite gate, independent native Excel Save/close/reopen/readback, privacy review and operator acceptance. Python CI green does not establish native Excel proof.

**Status:** next priority recorded; **no integrated real-data demo has yet been completed or accepted**. No delivery date was promised. Update all affected docs as implementation progresses. The user will resume next conversation and prefers proactive work without repeated OK.


## 2026-11-13 weekend operator trial priority

The operator explicitly plans to bring **real clinic workflow scenarios on Saturday 2026-11-14 and/or Sunday 2026-11-15**. The immediate goal is an actual openable **integrated real-source trial XLSM**, not further isolated synthetic feature work. Prioritize preflight of the latest private patient schedule, resolving any blockers with the operator, assembly from already native-proven mechanisms, and native Excel acceptance. Feature scope can be reduced to proven functions. Do **not** assert the workbook is ready until a new unique candidate has actually been created, privacy-cleared, saved/reopened and inspected in native Microsoft Excel. No unsupported deadline guarantee. Any unresolved patient identity or conflicting source record must be quarantined or stop the affected import, never guessed; no sensitive source upload to public GitHub. Weekend scenarios are tests to execute, not proof of currently implemented features. The operator should be shown a truthful readiness checklist and blocker list upon resumption.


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


## 2026-11-15 — Native VBA inventory completed; next gate

The operator uploaded DIOMIL_H10_VBA_INVENTORY_FINAL_20261115.txt. The read-only native inventory completed for all three distinct H10 VBA projects:
- UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm: 67 components.
- UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm: 67 components.
- UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm: 66 components.
- UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm is byte-identical to the CC probe and was correctly skipped as a duplicate with original status 0.

All distinct candidates were ReadOnly=True, macros disabled before open, events disabled, and source hashes unchanged. No workbook was modified. Excel rejected the optional manual Calculation setting; this is explicitly a warning, not a successful manual-calculation assertion.

The initial component comparison shows 30 named application components mapped to tracked Python generators/installers and 37 unresolved components (10 generic standard modules plus 27 worksheet/document modules). The 66-component candidate lacks one zero-code-line document module; its identity remains unresolved because the captured console encoding corrupted non-ASCII names.

See Documentation/H10_VBA_OWNERSHIP_AND_WRITE_SURFACE_MAP_20261115.md for the detailed preliminary mapping.

The write-surface auditor was hardened: macros/events disabled, read-only open, hash before/after, Unicode-safe names, and sanitized output without raw VBA source lines. Its tests and native write-surface audit are the next operator gate. The gate must cover the three distinct candidates; do not repeat the byte-identical duplicate.

Exact next action: run Tests/test_audit_vba_write_surfaces.py together with Tests/test_audit_vba_project_inventory.py and Tests/test_audit_integrated_workbook_structure.py, then full pytest regression, then Python/tools/audit_vba_write_surfaces.py against the three distinct candidate paths. Do not proceed to workbook protection changes or synthetic workbook construction until unresolved components and write surfaces are reconciled.

The native inventory does not certify any H10 candidate as the whole-program synthetic demo. All source candidates remain frozen.


## 2026-11-15 — first write-surface audit was safely incomplete; cap and classification corrected

The operator uploaded DIOMIL_VBA_WRITE_SURFACES_20261115_185058.txt. All three distinct candidate workbooks opened ReadOnly=True with macros/events disabled. All three source fingerprints remained unchanged and the report explicitly confirms no workbook was modified.

However, all three audits correctly returned INCOMPLETE because the old per-component output cap truncated modTherapistHistoryReport: 265 matched source lines, with only 200 emitted. Each report therefore printed 1,331 operations while component headers account for 1,396. This is a tooling-output limitation, not a workbook failure.

The auditor has now been changed to MAX_MATCHES_PER_COMPONENT=500 and MAX_TOTAL_MATCHES=5000, with regression coverage for the known 265/1,396 counts. Its classifier was also corrected so a direct .Value/.Value2/.Formula assignment is distinguished from a value read/access; the scan is static evidence of candidate surfaces, not proof that every property access mutates a cell.

The uploaded report showed the same component match counts and operation categories across the three distinct candidates. This is useful evidence but must be reconfirmed with the corrected auditor.

Next action: pull the latest branch, run focused auditor tests and full pytest regression, then rerun the sanitized write-surface audit on the same three distinct candidates. The new reports must show 1,396 matched operations per workbook (unless the updated classification only changes categories, not match totals), no COMPONENT OUTPUT TRUNCATED, VBA WRITE-SURFACE AUDIT COMPLETE, SOURCE HASH UNCHANGED: YES, and NO WORKBOOK WAS MODIFIED. The fourth byte-identical CC candidate remains skipped.


## 2026-11-15 — completed uncapped native write-surface audit and full regression

Operator uploaded DIOMIL_FULL_20261115_185519.txt and DIOMIL_VBA_WRITE_SURFACES_FINAL_20261115_185519.txt.

Full regression: 1,824 passed, 1 skipped (Windows symlink unavailable), 26 warnings, 29.18 seconds. The three focused auditor tests were run before the full suite; the full suite also includes Tests/test_audit_vba_write_surfaces.py and passed.

All three distinct native candidates completed the uncapped read-only audit:
- UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm: 67 components, 1,396 matched source lines.
- UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm: 67 components, 1,396 matched source lines.
- UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm: 66 components, 1,396 matched source lines.

For all three: ReadOnly=True; macros disabled before open; Excel events disabled; VBA WRITE-SURFACE AUDIT COMPLETE; SOURCE HASH UNCHANGED: YES; NO WORKBOOK WAS MODIFIED. No truncation or incomplete markers remain.

The audit lists 35 components with at least one candidate source-pattern match in each workbook. Reconciliation against the 67-component inventory must account for two worksheet/document module names rendered differently between inventory and audit (component 008 / worksheet 7, and component 061 / worksheet 22). After normalizing these name-encoding aliases, 32 components have no matched operation pattern: 23 have zero code lines, and 9 have source code but no line matching the current audit patterns. These are NOT proven safe or read-only; they are simply outside the current static pattern detector and remain a targeted review item. The earlier handoff's reference to 37 unresolved components was inaccurate and is superseded by this 32-component reconciliation.

The 1,396 matches per workbook are candidate source-pattern locations, not 1,396 confirmed runtime writes. The classifier separates Value/Value2/Formula access from direct assignment, but static matching cannot establish call reachability, runtime execution, indirect effects, or full write semantics. Do not modify native workbooks as part of this review.

Next: finish the targeted review of the 9 non-empty unmatched components and inspect candidate categories in the 35 matched components, prioritizing direct cell writes, range/structure mutations, workbook saves, and protection changes. Keep the 23 zero-code components as inventory-only; do not treat them as unexplained executable code.

### Reconciliation count clarification

The 32-component no-match reconciliation (23 zero-code + 9 non-empty) is grounded in the 67-component inventory candidate and applies to the two 67-component reports. The CC read-only probe has 66 components and the same 35 matched components, so its arithmetic remainder is 31, not 32. Its candidate-specific component inventory has not yet been reconciled item-by-item; do not project the 23/9 breakdown onto that 66-component workbook. The two worksheet-module display-name aliases are normalized only when matching against the 67-component inventory.


## 2026-11-15 — targeted source review of unmatched components

Reviewed the tracked generators and regression tests for the named components that had no worksheet-write pattern:
- modRegistrationMenu: ShowRegistrationMenu only displays frmRegistrationMenu modelessly. The UserForm routes to patient, therapist, student and outpatient UI. No direct worksheet writes in this module.
- modOutpatientSchedule: ShowOutpatientScheduleForm only opens frmOutpatientSchedule. The form reads PATIENTS and SETTINGS, sends the request to outpatient_schedule_bridge_cli.py, receives a verified preview path and source SHA-256, then launches authoritative_commit_worker_cli.py. The actual workbook mutation is delegated to the Python preview/commit path, not performed by direct VBA cell assignments.
- modOutpatientScheduleManager: entry macro opens the manager form. The form reads OUTPATIENT_SCHEDULE to display records and delegates create/edit to the outpatient form/edit module. Its own direct role is list/navigation, not schedule writeback.
- modSchedulingConflict: modal confirmation dialog for therapist double-booking. Defaults to change/cancel; only returns the user's explicit Accepted decision. No workbook writes in this module.
- modDoubleBookingReview: not a no-op. It deletes and writes temporary JSON/TSV request/response files, launches Python preparation/apply/authoritative-commit tools, and closes the source workbook before the authoritative worker commits and reopens it. This is an external file/process/workbook-lifecycle surface and the old worksheet-only detector missed it.

Existing regression coverage was inspected: Tests/test_registration_menu_vba.py, Tests/test_double_booking_review_vba.py, Tests/test_outpatient_schedule_form_vba.py, Tests/test_outpatient_schedule_manager_vba.py and Tests/test_scheduling_conflict_popup_vba.py. These tests assert the UI contracts, bridge/worker wiring, source/preview separation and authoritative commit handoff. They are source-contract tests, not proof of a native end-to-end runtime click path in the H10 candidates.

Module5 (1 code line), Module6 (26 lines), and two worksheet/document modules (19 and 12 lines) still require identity/procedure review. Their native VBA source is not available in the repository's tracked generator files. Do not guess their purpose. The next auditor revision reports procedure identifiers and worksheet names for every non-empty component with no current pattern match, without printing VBA source text. It also scans external file I/O, process launches and workbook close calls, in addition to worksheet mutation surfaces.

Next operator gate: pull the latest branch; run focused auditor tests, full pytest regression, and the same three-candidate read-only native audit. Inspect the NO_PATTERN_MATCH_COMPONENT records, especially Module5, Module6 and the two worksheet modules. Preserve all workbook hashes.


## Latest continuation gate — 2026-11-15

The VBA auditor was further extended after the first targeted source review:
- emits NO_PATTERN_MATCH_COMPONENT records with escaped component name, type, line count, worksheet name when applicable, and procedure identifiers only; it never prints source text;
- detects external file create/write/delete/read, process launches, and ThisWorkbook.Close in addition to worksheet and workbook write surfaces;
- excludes procedure declaration lines from operation matches;
- recognizes .Run(...) calls with or without whitespace.

New focused regression tests cover procedure inventory, external I/O/process/lifecycle classification, and declaration-line exclusion. These latest changes have not yet been executed on the operator's Windows/Excel machine. The previous 1,824-pass full regression and completed native audit predate these latest changes and must not be presented as validation of them.

Next operator gate: pull branch work/afternoon-medical-scope-20261115; run Tests/test_audit_vba_write_surfaces.py and the existing integrated-structure/VBA-inventory tests; run full pytest; then rerun the sanitized audit on the same three distinct H10 candidates. Upload the focused/full regression logs and final write-surface report. The new report should expose procedure identifiers for the remaining unmatched non-empty components and separately classify the external file/process operations in modDoubleBookingReview. Preserve ReadOnly=True, disabled macros/events, unchanged source hashes and no workbook modifications.


## Operator validation received — 2026-11-15 19:34 UTC

Evidence bundle: DIOMIL_VBA_SOURCE_REVIEW_20261115_193409.txt

Results:
- Focused auditor/inventory/structure tests: 24 passed.
- Full pytest: 1,829 passed, 1 skipped (symlinks unavailable), 26 warnings, 29.64 seconds.
- Native read-only VBA write-surface audit completed for all three H10 candidates: UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm, UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm, and UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm.
- Each audit reports 1,569 matched operations, SOURCE HASH UNCHANGED: YES, and NO WORKBOOK WAS MODIFIED.
- Read-only safeguards reported: ReadOnly=True, macros disabled before open, Excel events disabled.

The same eight no-pattern components appear in each candidate: ThisWorkbook document module (19 lines; Workbook_Open/Activate/Deactivate/SheetActivate/BeforeClose), worksheet module for PATIENT_PLANNER (25 lines; Worksheet_Change), Module6 (26 lines; NormalizeTimeMS and NormalizePresenceMS), Module5 (1 line; no procedure), modRegistrationMenu, modOutpatientSchedule, modOutpatientScheduleManager, and modSchedulingConflict. The four named UI/navigation components were source-reviewed separately and are not direct worksheet-write procedures. The workbook event module, PATIENT_PLANNER Worksheet_Change, and Module6 still need explicit ownership/behavior review; Module5 should be checked for whitespace/attribute-only/empty content before classifying as inert.

The modDoubleBookingReview external file/process/workbook-close behavior is now visible in the audit, confirming why the former worksheet-only scan was incomplete. Do not interpret the 1,569 pattern matches as 1,569 confirmed writes: the report includes accesses, reads, formatting/navigation, and writes. The classification is a static surface inventory, not runtime proof.

Next: review the three remaining behavior-bearing no-pattern components (ThisWorkbook events, PATIENT_PLANNER Worksheet_Change, Module6 time/presence normalization); classify Module5; then consolidate component ownership, side-effect type, target sheets/files/processes, and test/native evidence into the master write-surface map. No further workbook mutation or native write trial is authorized by this audit.


## Native VBA audit and regression results — 2026-11-15 19:34 UTC

Operator uploaded DIOMIL_VBA_SOURCE_REVIEW_20261115_193409.txt. Evidence reviewed:
- Focused tests: 24 passed in 2.50s.
- Full pytest: 1,829 passed, 1 skipped, 26 warnings in 29.64s (1,830 collected).
- Three distinct VBA candidates completed the read-only write-surface audit. Each reports ReadOnly=True, macros disabled before open, Excel events disabled, SOURCE HASH UNCHANGED: YES, and NO WORKBOOK WAS MODIFIED.
- Candidate hashes: RECURRING_IDS = 4df997b6a5e5b0b56b37127ee00dd8710cc26c7c118f1742d58c9969bcbe7afa; NATIVE_WRITE = fa9765da7079137bcb1ff935c3d08bc84b409c8335f9cd719f3583b89e4fc67d; CC_NATIVE_READONLY_PROBE = 1bd5e58e905f91acb55e5a706cd8b4563b5a98c170a9ec60fe76c95617420b13. Candidate counts are 67, 67 and 66 VBA components respectively.
- The separate native inventory reports Excel calculation mode could not be set to Manual because of a COM error. This is a warning, not a failed audit; retain it as an explicit limitation. ReadOnly and macro/event safeguards were confirmed.
- The write-surface audit detects 1,569 matched operations in each candidate. Treat this as a static pattern inventory, not 1,569 proven mutations or a runtime execution trace.

Unmatched-component investigation now has useful identities:
- The 19-line DOCUMENT_MODULE is the workbook event module: Workbook_Open, Workbook_Activate, Workbook_Deactivate, Workbook_SheetActivate, Workbook_BeforeClose.
- The 25-line worksheet document module maps to PATIENT_PLANNER and contains Worksheet_Change.
- Module6 (26 lines) contains NormalizeTimeMS and NormalizePresenceMS. These are helper procedures with no current write-surface pattern match; inspect their actual implementation/consumers before assigning a stronger classification.
- Module5 contains one code line and no recognized procedure.
- modRegistrationMenu, modOutpatientSchedule, modOutpatientScheduleManager and modSchedulingConflict are now identified by entry procedure names and their source-level roles are documented in the targeted review.
- modDoubleBookingReview is positively identified as an external side-effect orchestrator: temporary file create/delete/read/write, Python process launches and workbook close/reopen coordination. The scanner reports these explicitly (16 matches in the module), so it must be treated as a write/lifecycle owner even though it has no direct worksheet assignment in the entry module.

Important audit limitation: procedure names and pattern matches identify ownership candidates, not full semantics. The two event procedures, Module6 helpers and one-line Module5 still require implementation-level review and caller/callee tracing. Do not mark the VBA ownership map fully closed yet. The inventory emits component names in escaped Unicode where applicable; no source text or cell values were printed.

Next step: complete the remaining source-level trace for Workbook events, PATIENT_PLANNER.Worksheet_Change, Module6 and Module5 using tracked VBA generator/source where available, and record unresolved native-only code honestly. Do not modify source workbooks. The regression and read-only audit gate is green; proceed with documentation and static ownership analysis, not production workbook changes.


# AUTHORITATIVE LATEST RESUME — 2026-11-15 19:40 UTC

Current branch: work/afternoon-medical-scope-20261115  
Latest evidence bundle: DIOMIL_VBA_SOURCE_REVIEW_20261115_193409.txt

## Latest verified gates

- Focused tests: 24 passed.
- Full pytest: 1,829 passed, 1 skipped, 26 warnings (1,830 collected).
- Three distinct H10 candidates completed the sanitized native VBA write-surface audit.
- Each candidate: ReadOnly=True; macros disabled before open; Excel events disabled; SOURCE HASH UNCHANGED: YES; NO WORKBOOK WAS MODIFIED.
- Each candidate produced 1,569 static operation-pattern matches. These are source-pattern locations, not confirmed runtime writes.
- Native inventory had one non-blocking limitation: Excel Calculation could not be switched to Manual because of a COM error. Preserve this warning in future summaries.

## Current VBA reconciliation

The latest sanitized report identifies the same eight no-pattern components in each candidate:
1. ThisWorkbook document module (19 lines): Workbook_Open, Workbook_Activate, Workbook_Deactivate, Workbook_SheetActivate, Workbook_BeforeClose.
2. PATIENT_PLANNER worksheet module (25 lines): Worksheet_Change.
3. Module6 (26 lines): NormalizeTimeMS, NormalizePresenceMS.
4. Module5 (1 line): no recognized procedure.
5. modRegistrationMenu: ShowRegistrationMenu.
6. modOutpatientSchedule: ShowOutpatientScheduleForm.
7. modOutpatientScheduleManager: ShowOutpatientScheduleManager.
8. modSchedulingConflict: ConfirmTherapistDoubleBooking.

The four named UI/navigation modules have been matched to tracked generators and reviewed at source level. They are not direct worksheet-write procedures. modDoubleBookingReview is not among the no-pattern components in the latest run: its external file I/O, Python process launches and workbook close lifecycle are detected by the expanded audit.

Still requiring source-level behavior review: ThisWorkbook event procedures, PATIENT_PLANNER.Worksheet_Change, Module6 helper implementations/consumers, and the one-line Module5 content. Procedure names alone do not establish semantics. The tracked repository does not currently provide their exact embedded VBA source as standalone source files. Do not infer or rewrite them from names.

## Important status distinctions

- Native inventory and sanitized write-surface audit: COMPLETE for the three distinct candidate workbooks.
- Source ownership mapping: PARTIAL.
- Runtime behavior/branch reachability proof: NOT ESTABLISHED by static source-pattern matching.
- Full synthetic integrated demo: NOT YET ACCEPTED.
- Actual patient-source admission and treatment mapping: separate controlled data gate; do not import private source data into a synthetic candidate without the agreed admission process.

## Next action

Continue with source-level review of the four remaining native-only components. If their exact VBA text is not available in tracked source, create a narrowly scoped local diagnostic that emits only safe structural metadata (procedure names, statement-category counts, and per-procedure hashes), never source text, patient names, cell values or formulas. Then compare those signatures across the three candidates. Do not modify or save any candidate workbook.

This section is the authoritative current resume and supersedes older CURRENT_HANDOFF branch/status statements and earlier H10 unresolved/no-pattern counts above. Historical entries remain as chronology, not as current instructions.


## 2026-11-15 — source-redacted procedure profiling added

The read-only VBA auditor now emits additional metadata for components with no operation-pattern match:
- per-component SHA-256 fingerprint;
- per-procedure SHA-256 fingerprint;
- procedure line range and body-line count;
- statement-category counts only (assignments, branches, loops, date/time operations, event/Target references, calls, other).

It does not emit VBA source lines, literals, patient names, cell values, or formulas. This is intended to compare the embedded implementations across the three native candidates and provide a safe structural profile for the four remaining native-only components (ThisWorkbook events, PATIENT_PLANNER.Worksheet_Change, Module6, Module5).

New regression tests cover source redaction, stable procedure hashes, profile counts and the emitted metadata contract. These latest profile changes have NOT yet been executed locally. The previously reported 24 focused passes / 1,829 full passes validate the preceding auditor revision, not this new profile revision. A fresh focused/full/native run is required before relying on the new profile output.


## 2026-11-15 19:50 — PROCEDURE PROFILE GREEN; ThisWorkbook event ownership confirmed

Primary acceptance report: `Documentation/H10_VBA_NATIVE_PROCEDURE_PROFILE_ACCEPTANCE_20261115.md`.

Operator evidence: `DIOMIL_VBA_PROFILE_BUNDLE_20261115_195014.txt`, plus separate focused/full/native reports. Focused: **27 passed**. Full regression: **1,832 passed, 1 skipped, 26 warnings**. Three distinct H10 XLSMs: **all native read-only audits complete**, 1,569 source-pattern matches apiece, source hashes unchanged, no workbook modified. All three report identical structural records for **44 nonempty VBA components**; the 8 no-pattern components also share identical code-module fingerprints across candidates. This confirms only structural/observed-source consistency, not end-to-end runtime correctness.

**New code-level reconciliation:** Native one-line `Workbook_Open`, `Workbook_Activate`, `Workbook_Deactivate`, `Workbook_SheetActivate` and `Workbook_BeforeClose` procedure-body SHA-256s were matched exactly against four-space-indented event calls in tracked `Python/rehab_excel/application_shell_vba.py::_EVENT_SPECS`. Their source owner and event-to-shell routing are now established. A new regression guard, `Tests/test_h10_native_workbook_event_hash_contract.py`, was committed, but has **not** yet run; the earlier 1,832-pass result predates it.

`Module5` has a single reported line yet native normalized `CodeModule.Lines` output hashes to the SHA-256 of empty text; no callable procedure present. Do not delete it. Remaining native-only behavioral/call-graph scope: `PATIENT_PLANNER.Worksheet_Change` and `Module6.NormalizeTimeMS/NormalizePresenceMS`, plus review of their callers. Do not infer these semantics from names or hashes. Continue on tracked source and read-only structural evidence; do not change frozen XLSM files. The real-patient source admission and complete synthetic integration workbook are separate milestones.


## 2026-11-15 — static VBA write-surface cross-candidate verifier committed

New code: `Python/tools/verify_h10_vba_profile_reports.py`, `Tests/test_verify_h10_vba_profile_reports.py`. The report verifier parses sanitized UTF-16/UTF-8 VBA audit outputs and checks three unique named H10 candidates, safety and hash markers, expected component counts (67/67/66), complete operation totals, and cross-candidate component/fingerprint/operation/profile equality. Its new regression suite uses synthetic report fixtures only.

Independently parsed uploaded native report `DIOMIL_VBA_PROFILES_20261115_195014.txt`: each of three candidates has 44 nonempty component records and 1,569 operation-pattern matches. Category counts per candidate: 282 direct Value/Formula assignment candidates, 111 range/structure candidates, 17 Protect, 17 Unprotect, 26 workbook saves, 4 workbook closes, 28 external launches, 91 external file write/delete, 46 external file read, plus 373 value accesses, 80 worksheet references, 464 format/other and 30 visibility/action candidates. All three reports agree in these category counts. This is static-source-pattern evidence, not operational runtime mutation proof.

Full detailed matrix: `Documentation/H10_VBA_NATIVE_PROCEDURE_PROFILE_ACCEPTANCE_20261115.md`. No source workbook or clinical data was modified or committed. The new verifier/tests were not part of the preceding 1,832-pass full regression and must be validated before claiming their acceptance. Do not require repeat native workbook runs solely for documentation; run the new verifier against the already uploaded sanitized profile log on the operator's next ordinary test gate if necessary. Remaining native event-semantic work: `PATIENT_PLANNER.Worksheet_Change` and `Module6` normalization rules/callers.


## 2026-11-15 — local verification of existing H10 evidence, no new native Excel needed

The exact uploaded `DIOMIL_VBA_PROFILES_20261115_195014.txt` was parsed offline with the GitHub verifier's comparison logic: **GREEN** for 3 distinct workbooks, 44 nonempty VBA components each, 1,569 categorized matches each and 12 procedure-profile hashes each, with equality of recorded components/operations/profiles across all three. This validates the archived profile report, not any live write behavior. The earlier 1,832-pass regression predates the newer source changes.

Added read-only auditor `POSSIBLE_CALL_EDGE` metadata collection for no-pattern components (including `PATIENT_PLANNER.Worksheet_Change` and `Module6`), with quoted strings/comments excluded and only declared procedure identifiers emitted. Added synthetic tests in `Tests/test_audit_vba_write_surfaces.py`. These newest code/tests have not yet been operator-tested.

Per-workbook write-surface priorities, from the archived report: `modTherapistHistoryReport` (74 direct assignment candidates), `modPatientRegistrationBridge` (42), `modDailyChangeLedger` (29), `modGlobalReplacementAction` (25), `modReplacementOperator` (20), legacy `Module4` (18). `modDoubleBookingReview` is an external file/process/workbook-lifecycle owner despite having 0 direct worksheet assignments. Detailed caveats and sheet references are in `Documentation/H10_VBA_NATIVE_PROCEDURE_PROFILE_ACCEPTANCE_20261115.md`.

Immediate next stage: no need to repeat old inventory. When the next operator/native gate is genuinely required, run the new focused tests and read-only auditor on the three frozen workbooks, capture `POSSIBLE_CALL_EDGE` records, verify unchanged hashes, and trace any identified event/normalizer callees. Do not claim the new tests green before their run. Then continue to full-cohort synthetic integration design, keeping actual patient intake separate.


## 2026-11-15 — call-edge reconciliation now covered by tests

The targeted, source-redacted `POSSIBLE_CALL_EDGE` output was integrated into `Python/tools/verify_h10_vba_profile_reports.py`. The verifier now compares candidate references between all three distinct workbooks in addition to component metadata, operation matches and procedure fingerprints. New synthetic tests in `Tests/test_verify_h10_vba_profile_reports.py` exercise matching call edges and an intentionally divergent third-candidate edge. Quoted string literals and VBA comments are excluded during the native candidate extraction; the output is still only a *possible reference*, not proven runtime call execution.

**Latest change test status:** the new call-edge extraction, verifier extension and regression assertions have been committed but have not yet been executed on the operator's Windows source checkout. The previous 1,832-pass full suite is not proof for these new commits. The previously uploaded native profile report did not yet include call-edge records, so it cannot establish the unknown PATIENT_PLANNER event's actual call targets.

No additional Excel workbook was opened or saved during this GitHub-only update; previously frozen native evidence remains unchanged.


## 2026-11-15 — verifier hardening and one-command Windows call-edge gate

Changes implemented on `work/afternoon-medical-scope-20261115`:

1. Fixed a real parser defect: the `POSSIBLE_CALL_EDGE` regex accidentally escaped `\\s`, `\\S` and `\\d` twice, preventing correct recognition. The corrected expression has an explicit parsing regression test.
2. The native read-only auditor now searches **all components with existing operation matches** for potential references to `NormalizeTimeMS` and `NormalizePresenceMS`, not just the eight no-pattern components. Existing no-pattern call-edge records are retained. These are **candidate identifier references**, not proof of runtime invocation.
3. Corrected normalized no-pattern `component_sha256`: its line separator is now an actual LF, not a literal backslash plus `n`. **Previous native source-redacted component fingerprints are historical fingerprints from the old algorithm**; they are comparable within that original report, but must not be compared directly against newly generated component fingerprints. Per-procedure hashes were already normalized with LF and are not affected by this component-hash correction.
4. The verifier now refuses malformed operation/profile/call-edge records and compares each component's declared `matched_operations` count to the number of parsed operation rows, in addition to global counts, safety attestations and three-candidate equality. Regression cases for malformed input and mismatch were added.
5. Created `Scripts/run_h10_vba_call_edge_gate.ps1`. It enforces the correct branch, existence of three frozen reference XLSMs, fresh unique output logs, focused pytest, full pytest, read-only native auditor, 3/3 successful audit/hash/no-modification markers and the offline three-candidate verifier. It bundles results into a single upload file. The script never saves or edits a source XLSM and does not automatically retry failed candidates.

Archived uploaded report `DIOMIL_VBA_PROFILES_20261115_195014.txt` was inspected offline again: exactly three completed audit blocks, each with 1,569 parsed operation rows, 12 procedure profiles and eight no-pattern components. This is a read-only check of **old evidence**, not proof for the newer scanner/verifier or the new one-command gate.

**Validation status:** All newest source changes and PowerShell runbook are committed, but no post-change Windows PowerShell/pytest/native run has yet been observed. Do not describe the new version as accepted until the next operator report. The previously accepted 1,832-pass regression and three preserved source hashes remain valid for their earlier revision. The next required native evidence is not an integration installation; it is the targeted call-edge proof needed to resolve `PATIENT_PLANNER.Worksheet_Change` and `Module6` helper callers.

### Exact operator command when the next gate is ready

With Excel closed, from the repo directory:

```powershell
git pull --ff-only origin work/afternoon-medical-scope-20261115
if ($LASTEXITCODE -ne 0) { throw "SAFETY STOP: git pull failed" }
powershell -NoProfile -ExecutionPolicy Bypass -File .\Scripts\run_h10_vba_call_edge_gate.ps1
```

Upload the printed `DIOMIL_H10_CALL_EDGE_BUNDLE_*.txt`. The PowerShell script stops on failed source regression, absent candidates, incomplete native results, changed workbook fingerprints, or cross-candidate differences. It does not grant permission for a writable synthetic demo or for any real patient migration.

After successful evidence review, continue the new fully synthetic integrated fixture design, maintaining explicit separation from frozen native candidates and real admission paths.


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


# AUTHORITATIVE LATEST RESUME — 2026-11-15 20:50 UTC

The 20:40 expanded all-procedure call-edge/formula-UDF gate has now been executed by the operator. Its result supersedes the preceding 20:40 note saying it was still pending. See the accepted evidence and next work in the latest 20:50 appendix above this resume marker: 45 focused tests passed; full regression 1,856 passed / 1 skipped / 26 warnings; 3/3 distinct H10 candidates passed read-only VBA and structure audits; hashes unchanged; no workbook modified. The only skip is the Windows symlink limitation in `test_afternoon_sheet_preview.py`.

**Product target reaffirmed:** one functional integrated Excel demo using the operator-reviewed patient/treatment source, not a disconnected synthetic statistics sample. The private source and identity-review workbooks are available as conversation uploads and were inspected locally; they must remain private and must not be committed. A:T is the supplied core mapping; U/V are additional afternoon/pool source fields. Identity proposals are not confirmations; no real-patient import is authorized.

**Next engineering slice:** inspect and reconcile `trial_admission_gate.py`, `preflight_trial_excel_sources.py`, `trial_import_plan.py`, and `trial_weekly_projection.py` against a synthetic A:V source-shaped fixture. Implement/extend tests before any native writer. Keep unresolved identity/source/conflict holds fail-closed. Do not ask the operator to re-upload the two already available source files.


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

## 2026-11-15 — A:V weekday candidate projection (source-only)

The pure module `Python/rehab_excel/trial_source_weekday_projection.py` now maps individual A:V-shaped rows into candidate `SourceWeeklyEntry` records, reusing `rehab_core.programme_mapping.make_weekly_entries`. It has no workbook input/output and no identity auto-approval. Only a separate, explicitly confirmed PatientID may be supplied by the future private admission flow.

- A treatment clock with a blank weekday field becomes exactly five recurring weekdays (ΔΕ–ΠΑ), using `implicit_daily=True` locally without changing the general parser default.
- Blank clock creates no slot; nonblank days/provider alongside a blank clock become a privacy-safe missing-clock blocker.
- Explicit weekday/time groups keep their own exact weekday and clock; invalid patterns and weekends are blocked.
- Reclining F and afternoon/pool U/V are retained as blockers until their dedicated operational rules exist. If any field blocks, the complete row returns no admissible candidates, not a silently truncated programme.
- Source cell coordinates and clinical review provenance remain necessary. The module does not establish identity confirmation, overlap resolution, native importer functionality, or application acceptance.

Synthetic-only regression: `Tests/test_trial_source_weekday_projection.py`. These new tests are **not yet verified green** until their own CI result is checked. The previously accepted 1,869-pass CI applies to its earlier commit, not this addition.

**Immediate next integration work:** connect the source-row reader and explicitly confirmed private identity mapping to this projection; add the complete patient registry projection and bind the original programme SHA256 to the plan before any native Excel writer. The first requested deliverable remains a single operational demo for admissions, discharge, absences, replacements, therapists and students; H9/H10 analytics are not the immediate gate.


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


## 2026-11-15 — DEMO legacy planner visual mirror, no schedule compression

Delivered `Python/rehab_excel/trial_demo_planner_mirror.py` and focused `Tests/test_trial_demo_planner_mirror.py`. The private native DEMO seeder now writes a `PATIENT_PLANNER` time/day/provider for each admitted (patient, specialty) **only when** all granular weekdays share one clock and provider and no weekday repeats. Full five-day programmes display `Καθ/να`; irregular weekdays are preserved explicitly. The native readback verifies the mirror. Different clocks, providers, or same-day multiple slots remain exclusively in the full `DEMO_WEEKLY_VIEW` and authoritative `PROGRAM_WEEKLY_SLOTS`; they are NOT silently compressed into an incorrect legacy MASTER cell. The existing daily reader overlays granular weekly entries to prevent double-counting. No original clinical workbook or frozen proof artifact was modified.

**Scope:** user-visible compatibility improvement for the initial practice DEMO, not complete navigation/UX acceptance. Python CI for this new commit must be separately confirmed. Next: ensure the native template and registration/discharge/replacement VBA read the same source, then isolated Windows Excel/COM acceptance with a private empty demo shell.

## 2026-11-16 — DEMO navigation from MASTER to granular weekly appointments

Native-only DEMO installer `Python/rehab_excel/trial_demo_weekly_navigation.py` adds a dedicated **Πλήρες εβδομαδιαίο** button on `MASTER_SCHEDULE` to open `DEMO_WEEKLY_VIEW`, plus a **← MASTER** return button. It installs an isolated `modDemoWeeklyNavigation` VBA module, calls the existing `KeepApplicationShell`, and leaves the four canonical MASTER toolbar controls untouched. The private `trial_demo_native_seed.py` installs the button in its fresh staged workbook and verifies the persisted macro + both button actions via read-only Excel COM before publishing. The detailed view retains complex weekday/time/provider entries without loss; the legacy planner mirror remains intentionally limited to unambiguous single-clock/provider cases.

Synthetic test `Tests/test_trial_demo_weekly_navigation.py` checks form/module wiring, idempotent button installation and non-interference with existing MASTER navigation. The code-level GitHub CI for the navigation commit must be confirmed separately; no completed native Windows Excel source-data seed or interactive user acceptance is claimed. **Next gate:** obtain eligible private empty shell/approved identities and produce the first disposable native workbook to exercise daily absences, replacements, patient registration/discharge and student/therapist registration in one application. Do not repeat H2-H10 frozen proof gates for this source-level change.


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

**Supersedes all earlier “next” subsections above:** The user cannot evaluate random/synthetic patients or schedules against their manual process. Use a **fresh, institution-approved private copy of the ACTUAL current manual workbook** and a current approved review, not a synthetic operator candidate. Full original A:V/per-weekday source reconciliation, separately approved patient clinical fields and F/U/V contracts are required. Keep raw files and outputs off GitHub. The current branch is `work/afternoon-medical-scope-20261115`. Latest green code-only CI at decision time `9fcc6108` / run `43769366651`, 1.960 pass Windows/Linux. **NOT YET native-real-data delivered or accepted**. Do not ask user repeatedly to say OK. One unified practical demo with real records is priority; no parallel synthetic demo for the user. When native pilot is genuinely available, update every live document with current SHA, target source snapshot age, private source hashes (redacted evidence only), blockers and real operator outcomes. **Definitive full handoff:** `Documentation/REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md`.


## 2026-11-16 — F/U/V read-only gate, 1,991 tests GREEN

**Concrete new gate, not a synthetic replacement for the user's real-data DEMO:** `Python/rehab_excel/trial_special_fields_audit.py`, `Python/tools/audit_real_manual_specials.py`, `Tests/test_trial_special_fields_audit.py` provide the first **single-source-only** private read-only inspection of actual manual A:V columns **F** (reclining, known 30-minute ΦΘ-related operation), **U** (legacy afternoon, no auto-import) and **V** (morning pool). No review/clinical approval/clean XLSM required for this *diagnostic* first command. It checks original source sheet/header, SHA-256 before/after, cached and raw Excel formula values (never omit formula-only cells), missing-patient source rows, time parseability, all counts and no PII emitted. The tool **never creates sessions, guesses F/V weekdays or imports old U**. It returns 0 if F/U/V truly empty (not whole source approval), 3 for pending real special records, 2 on safety stop. Exact local command, interpretations and privacy gates: `Documentation/REAL_MANUAL_SPECIAL_FIELDS_AUDIT_20261116.md`.

**Verified code evidence:** `95157af7dbb32c6cb8aca210c503ffbb7f63be17`, GitHub Actions `43804737124`, **1,991 passing pytest in both Windows and Linux**, all four full/synthetic CI jobs successful. This is not proof that the real private manual has been scanned or a working native Excel was built. **Real-data DEMO remains NOT DELIVERED.** F/V day/provider/duration-aware scheduling approval, U source scope and independently reviewed outpatient programme remain blockers. Next meaningful step is run the read-only audit against the operator-approved private CURRENT manual snapshot, capture only totals, finish explicit F/V mapping and standalone outpatient source, then eligible private native seed and full side-by-side weekday/operator acceptance. Frozen H2–H10 proof artifacts remain untouched.


## 2026-11-16 — Mandatory F/U/V source gate before real DEMO seed

`Python/tools/prepare_real_data_practice_demo.py` now calls `inspect_real_manual_special_fields(programme)` **before reading approved clinical values, building source plans or invoking native Excel**. Any populated F reclining, U legacy afternoon or V morning pool field (including Excel formula-only content with empty cache), or an orphaned source row, gives a privacy-safe **SAFETY STOP**. This ensures that even a stale review workbook cannot silently hide real original-source special therapies. F/V clock parseability is diagnostic only: **days/duration-aware scheduling and authoritative source treatment review are still required**. U remains expressly non-importable from the historical column; separately entered authorized afternoon appointments belong to their own programme. The standalone command `python Python\tools\audit_real_manual_specials.py --programme "<PRIVATE_CURRENT_MANUAL>.xlsx"` reports only aggregate counts and returns 3 for blocked real specials, 0 if no F/U/V cells are populated, 2 on structural safety failure. No original workbook or native XLSM was changed in the GitHub development environment.

**Tests:** `Tests/test_prepare_real_data_practice_demo.py` adds explicit refusal of preflight and native build before clinical approval/Excel on pending F/U/V/orphan formula cells, alongside `Tests/test_trial_special_fields_audit.py`. Verified integrated hard-stop code checkpoint `a9d2f0afd8b119b69a562475525d30d35d7cd8a3`: **1,993 tests passed on Windows and Linux, 4/4 CI jobs successful** in GitHub Actions run `43805000757`. This is source/synthetic regression evidence, not a real-manual scan or native Excel acceptance. Real private source inspection, source review, native Excel candidate and user acceptance remain **PENDING**. The new hard-stop is deliberate and must NOT be bypassed with invented patients or source omissions.

## 2026-11-16 — Operator clarification: existing MASTER special-treatment rendering is authoritative

**Confirmed against existing VBA implementation:** `Python/rehab_excel/patient_program_master_render_vba.py` already calls `WriteTreatmentCell(master.Cells(masterRow, 7), ..., "Ανακλινόμενο")` and `WriteTreatmentCell(master.Cells(masterRow, 6), ..., "Πισίνα")`. `BuildTreatmentDisplay` writes **time on the first line and weekdays on the following line** using `vbLf`; `WriteTreatmentCell` applies `WrapText=True`. This existing MASTER cell presentation is preserved, NOT a missing feature to reimplement.

**Important semantic correction:** The special F/U/V fail-closed check is **only a gate against unreviewed automatic import from the source A:V workbook**, not a prohibition of reclining, pool or other special therapies in DIOMIL. The treatment codes and familiar MASTER placements remain supported where existing application source, approval and scheduling rules apply. In particular reclining is a known separate 30-minute physiotherapy-related service, pool is a morning treatment, and afternoon physiotherapy uses a separate programme namespace. The new code must not remove buttons, treatment columns, user-entered existing records or hide special-therapy workflow. A source's missing weekdays/therapist/duration semantics must be resolved before **automatically translating that particular source cell**; never invent a session. Confirm native Excel rendering/readback on the first private real-data DEMO. This clarified scope supersedes any wording implying blanket rejection of an established treatment.

## 2026-11-16 — Existing MASTER content and formatting reused in real-data DEMO

**User clarification confirmed in source, NOT a new MASTER design:** `Python/rehab_excel/layout_contract.py` defines MASTER headers, treatment locations (D ΦΘ, E ρομποτικό, F πισίνα, G ανακλινόμενο, H εργο, I λογο, J ΕΦΑ, K ψυχολόγοι, L απογευματινό, M κατάσταση). `patient_program_master_render_vba.py` already implements `RefreshMasterPatientProgram`, `BuildTreatmentDisplay`: the actual treatment cell content is **clock (top line), weekdays (next line), optional approved provider (third line)**, wrapped and centered; `master_visual_style.py` owns existing colors, dimensions, header/identity styling, clinic banners. `PATIENT_PLANNER` has each matching `<treatment>_Ώρα`, `<treatment>_Ημέρες` and optional provider. These contracts are preserved rather than re-created.

**Integration defect discovered/targeted:** `master_projection_writer.py` must first sort admitted patients; its original one-cell formula templates, when used by the trial seeder, do NOT guarantee the already established multiline treatment display. New `Python/rehab_excel/trial_demo_master_display_bridge.py` reopens ONLY the disposable private staged `NATIVE_DEMO_STAGE.xlsm`, **requires** the already-installed `PatientProgramMasterRender.RefreshMasterPatientProgram` VBA module, calls it for each imported inpatient after the existing MASTER projection + visual style, and saves. It **does not install a duplicate formatter, change cell layout, modify the operational original or touch H2-H10 proofs**. Independent read-only `verify_private_demo_master_display` checks exact time, weekdays, optional provider and Excel WrapText for each losslessly represented (patient, treatment) in the initial trial; mismatches or a missing established VBA macro **fail closed** before publishing. The existing `DEMO_WEEKLY_VIEW` still shows all weekday/time variants where the legacy single-cell representation cannot show them losslessly. Import of actual source F/V/U special treatment fields is a SEPARATE unresolved input-admission contract; **none of the already supported treatment categories is prohibited**.

**Proof scope:** `Tests/test_trial_demo_master_display_bridge.py` checks original VBA column placements, full content/format order, sample persisted readback, deliberate tampering, missing/stale macro and seeder call order. CI for this latest commit is tracked separately. Native Windows/COM real-data candidate has **not** yet been executed. Required next actions are exact real manual source F/V/outpatient approval, private native seed and operator comparison, not another MASTER redesign.


## 2026-11-16 — Real outpatient source audit reuses existing application schema

**Current verified architecture:** Normal patient registration/program editor already writes `PATIENT_PLANNER` and uses `PatientProgramMasterRender.RefreshMasterPatientProgram` for the existing MASTER cell content. The new bulk real-data DEMO seed is a *different* initial-population path; it does not imply the old MASTER renderer was broken. Do NOT rebuild established cell formatting, controls or clinical treatment categories.

**Next separate real-data source bridge:** `Python/rehab_excel/trial_private_outpatient_audit.py` and `Python/tools/audit_real_outpatient_source.py` inspect only a PRIVATE, institution-approved current outpatient export in `.xlsx` form. They require the already-supported `PATIENTS` and `OUTPATIENT_SCHEDULE` sheets and their existing exact leading column headers. Reuse `read_patient_registry`, `read_outpatient_schedule` and `parse_day_pattern` to check outpatient identity/type/name consistency, Mon-Fri days, times, provider for ΦΘ, no robotic outpatient, per-weekday duplicate bookings, no formula-only or orphan source rows and SHA-256 read-only preservation. CLI emits only aggregate counts; never names/IDs/paths. `Tests/test_trial_private_outpatient_audit.py` uses only fictional private fixtures. **This is a diagnostic admission precondition, not an outpatient import or proof of completeness**. Full native outbound bridging from this separate approved source into the same private XLSM remains PENDING. Do not infer outpatients from the existing inpatient A:V review or omit them from the final pilot. Full command and schema: `Documentation/REAL_OUTPATIENT_SOURCE_EXISTING_SCHEMA_AUDIT_20261116.md`.

**Real workbook and operator acceptance status remains unchanged:** no current actual source files available in GitHub, no private native Excel produced or verified, outpatient source admission/merged seed and F/U/V approvals still open, 1:1 real manual comparison pending. Previous 2,002 test green code checkpoint `3cfdf61b` with GitHub run `43805735643` establishes the earlier MASTER bulk-display integration, not outpatient native acceptance. Check the new outpatient audit CI separately. Frozen H2–H10 acceptance files stay immutable.

 
## AUTHORITATIVE LATEST HANDOFF — 2026-11-25 — DAILY_INPUT evidence chain

Current branch: `work/afternoon-medical-scope-20261115`  
Latest code/test HEAD: `e7ce7526de2c000cff9410819267f73fdc6ffc79`  
Latest documentation commits follow this code/test HEAD; confirm live branch HEAD before any local sync.

### Most recent confirmed operator result

The operator synchronized the branch and ran the focused 13-file Windows suite: **214 passed, 1 skipped in 12.34s**, with no pytest warnings summary (zero warnings reported for that exact focused run). The skip is the symlink-specific receipt test because symlink creation is unavailable on that Windows platform. This confirms the earlier 40 ZipFile deallocation warnings are no longer reproduced in that focused suite. Do not generalize to full repository or CI warning totals.

### New code/test checkpoint

Added the partial native MASTER diagnostic:
- `Python/rehab_excel/daily_input_master_projection_native.py`
- `Tests/test_daily_input_master_projection_native.py`
- Detailed contract: `Documentation/DAILY_INPUT_PROJECTIONS_NATIVE_READBACK_DESIGN_20261125.md`

GitHub Actions run `45657152050` completed SUCCESS, all four jobs:
- Windows Python 3.11: **2848 passed, 35 warnings, 48.64s**.
- Ubuntu Python 3.11: **2848 passed, 34 warnings, 28.83s**.
- Both synthetic safety jobs passed.

The diagnostic layers native Excel COM read-only room/patient-identity/status evaluation over the existing OOXML MASTER formula audit. It uses an injected fake COM for CI tests. No real Excel COM execution occurred. It is a partial MASTER diagnostic only, not a complete PROJECTIONS_REOPEN verifier or report adapter. Native THERAPIST_DAILY AssignmentID extraction, full provider/session membership, all affected projection scopes and source-ledger linkage remain open.

### Exact next engineering steps

1. Audit the independent preflight source of every expected MASTER projected field; never derive expected values from the MASTER being checked.
2. Build a read-only native THERAPIST_DAILY saved-source reader that reconstructs actual immutable AssignmentID, PatientID, treatment, provider, service date and exact-minute start-time facts from a trustworthy source. Do not infer assignment IDs from display labels or clock counts.
3. Reconcile those observed facts against independent preflight facts and approved shared-slot membership.
4. Verify every affected therapist/day view and link the complete MASTER + therapist projection set to the exact DAILY_INPUT and authoritative ledger facts for the same operation/source/date.
5. Only then add the PROJECTIONS_REOPEN report adapter. Keep its registry status non-authorizing until independent trusted verifier/build-manifest attestation exists.

PREPARED and INPUT_AND_LEDGER remain REPORT_ADAPTER_ONLY. PROJECTIONS_REOPEN and the other remaining evidence kinds remain NOT_IMPLEMENTED. No actual positive transaction, receipt authorization, journal append, Apply/Restore, real-data demo acceptance or Gate 2 enablement. Gate 2 stays closed.

No user action is required for the source/synthetic engineering steps above. PC/native Excel smoke tests and any real-data/operational approval remain reserved for the operator.

 
### Additional source-chain findings for the next therapist verifier

The current source audit found a reusable identity chain: stable AssignmentIDs are bound by `stable_recurring_ids.py`; dated sessions retain the AssignmentID prefix in `session_id`; daily replacement facts retain the exact target session and effective provider/time; `DailySessionState` preserves base identity while computing effective daily state. The visible THERAPIST_DAILY grid contains provider/time/patient display cells, not AssignmentID. The next reader must derive effective expected assignments from the authoritative source/ledger/replacement data and uniquely reconcile every visible cell. Ambiguous or missing joins are safety stops. Full detail: §7 of `DAILY_INPUT_PROJECTIONS_NATIVE_READBACK_DESIGN_20261125.md`.

 
The display-label audit for THERAPIST_DAILY is now resolved against `patient_centric_preview.py`: shared patients include day-pattern suffixes, same-patient multi-assignment cells include treatment/day detail lines, replacement source/destination cells have specific arrow/date conventions, student provider labels are separate, and outpatient distinction is fill-only. Reuse the established renderer to derive exact expected cell text; do not write an ad hoc patient-name parser. Fail closed on duplicate display-name ambiguity. Details: design doc §7.1.

 
### New native therapist projection diagnostic

Added `daily_input_therapist_projection_native.py` and fake-COM tests. It requires an independently supplied full expected render map for all 126 THERAPIST_DAILY patient cells and all 18 provider headers, then compares the complete native Excel read-only grid and time rows. CI run `45658828780`, HEAD `71ff839699782615e9968d4213c9b8d42ea90bc6c`, SUCCESS: Windows 2859 passed / 32 warnings; Ubuntu 2859 passed / 35 warnings; both synthetic safety jobs passed.

The expected-grid generator is not yet implemented. No AssignmentID is inferred from display labels, and no phase report adapter exists. `PROJECTIONS_REOPEN` remains NOT_IMPLEMENTED. Next: build the complete 126-cell expected grid from the established stable-ID, unified schedule, date-effective, daily ledger/replacement and patient-centric renderer paths. See design doc §8.

 
### Latest therapist expected-grid builder checkpoint

Added `daily_input_therapist_projection_expected.py` and tests. It builds the complete 126-cell expected therapist display from caller-supplied immutable stable-ID base entries, dated sessions/states and patient/student registries, reusing the existing patient-centric renderer. It also derives expected active therapist AssignmentID facts and rejects unstable identities, per-cell duplicate display names and StudentID/TherapistID collisions.

A student-replacement test found and fixed a real preview resolver defect: final render lost provider kind. Student labels now resolve by canonical StudentID, and stale `student_number` access was removed from the patient-centric and outpatient presentation paths.

GitHub Actions run `45660810319`, HEAD `5a91058f0c9f78f63c19a70366987d8685796af7`, SUCCESS:
- Windows: 2866 passed, 36 warnings.
- Ubuntu: 2866 passed, 32 warnings.
- Both synthetic safety jobs passed.

No real Excel was run. The builder still relies on caller-supplied, independently validated source facts; it does not read/authenticate PATIENT_EXITS, recurring events, DAILY_INPUT, ledger or replacements itself. The native full-grid reader and expected-grid builder are not yet joined into an operation-bound diagnostic/report adapter. `PROJECTIONS_REOPEN` remains NOT_IMPLEMENTED. See design doc §9.

 
### Composite native projection binding checkpoint

Added `daily_input_projection_native.py`. It binds a prior native INPUT_AND_LEDGER readback, independent MASTER expected facts + source digest, the full 126-cell expected therapist grid + source digest, and fresh native MASTER/THERAPIST_DAILY readbacks to the same exact saved XLSM bytes and service date. It rejects digest/date/count/metadata drift and source mutation.

GitHub Actions run `45662463260`, HEAD `6b55d2242b7ba1d3ec01ce01f5affa235717f94c`, SUCCESS: Windows 2877 passed / 33 warnings; Ubuntu 2877 passed / 35 warnings; both synthetic safety jobs passed.

This is non-authorizing composition only. It does not execute the prior INPUT_AND_LEDGER verifier, authenticate caller-supplied result objects, bind operation ID, produce a report/receipt, or independently capture all source/ledger/replacement facts. MASTER native value scope remains room/name/status only. `PROJECTIONS_REOPEN` remains NOT_IMPLEMENTED. Detailed limits/next work: design doc §10.

 
### THERAPIST_DAILY unused provider slots

The native reader/expected-grid builder now allow an unused provider header to be blank while still checking all 18 header positions and all 126 patient cells. Duplicate populated headers within a block fail, and occupancy beneath a blank header fails. CI run `45663881144`: Windows 2880 passed / 34 warnings; Ubuntu 2880 passed / 32 warnings; both synthetic safety jobs passed. Fake COM only; no actual Excel. See design doc §11.

 
### DAILY_INPUT full preflight/native diagnostic checkpoint — 25/11/2026

New modules assemble the existing canonical source readers for one explicit service date and programme baseline, build MASTER and full therapist-grid expectations, then orchestrate native INPUT_AND_LEDGER, MASTER and THERAPIST_DAILY readbacks against the same workbook hash/date. CLI: `Python/tools/diagnose_daily_input_projection_native.py`; requires Windows plus explicit `--service-date` and `--baseline-date`; macro-disabled/read-only, aggregate-only output.

CI run `45667684716`: Windows **2897 passed / 29 warnings**; Ubuntu **2897 passed / 32 warnings**; both synthetic safety jobs passed.

Do not mistake this for operational authorization: tests use fake COM/synthetic data only. Shared-clock approvals are not authenticated and the CLI accepts none. No operation-bound attestation, report/receipt, complete native source-sheet capture or full MASTER treatment/style readback. `PROJECTIONS_REOPEN` remains NOT_IMPLEMENTED; Gate 2 closed. See design doc §12.

 
### Native source-sheet capture checkpoint

The native projection diagnostic now begins with a separate read-only COM capture of every populated literal cell in the present source-sheet allowlist (PATIENTS, PATIENT_PLANNER, SETTINGS, weekly/outpatient schedules, stable IDs, exits, recurring changes, students, DAILY_INPUT, ledger and replacement facts). Formula/error cells, out-of-bounds ranges, typed-value mismatches and workbook hash drift fail closed. Five core sheets are mandatory. The wrapper then runs INPUT_AND_LEDGER, MASTER and THERAPIST_DAILY native readbacks.

CI run `45675024806`: Windows **2907 passed / 31 warnings / 45.12s**; Ubuntu **2907 passed / 31 warnings / 29.14s**; both synthetic safety jobs passed, including the source Excel-version CLI output assertion.

Still no real operational Excel run, trusted approval provenance, operation-bound attestation, report/receipt or Gate 2 authorization. See design doc §13.

 
### Native MASTER formula/value coverage extension

The native MASTER reader now checks all 10 canonical formula columns plus status per projected row, validates exact PATIENT_PLANNER links, reads all 11 evaluated cells, rejects formula errors and compares infectious flag, room, patient/doctor identity and status to independent preflight facts. Literal doctor identity is handled separately. Composite evidence binds the expected formula/evaluated counts.

CI run `45676238896`: Windows **2911 passed / 30 warnings / 45.81s**; Ubuntu **2911 passed / 33 warnings / 29.60s**; both synthetic safety jobs passed.

Remaining: treatment formula results are link/error checked but not yet compared to independent expected values; styles/package resources remain unverified. Fake COM only, no real Excel. Gate 2 remains closed.

 
### Source formula and MASTER readback refinement

Native source capture now permits only direct same-row PATIENTS links in PATIENT_PLANNER A:E; native formula text and result must match literal PATIENTS values. Other formulas and stored errors fail closed. The native MASTER reader now compares all 10 formula results plus status to their literal PATIENT_PLANNER source cells, in addition to independent checks for infectious flag, room, identity and status.

CI run `45677349897`: Windows **2916 passed / 30 warnings / 34.64s**; Ubuntu **2916 passed / 32 warnings / 28.98s**; both synthetic safety jobs passed.

This remains fake-COM regression only, not real Excel acceptance. Treatment outputs are source-equality checked but not all independently business-value checked; styles/package resources and trusted operation-bound receipt remain open. Gate 2 closed.

 
### MASTER expanded K/L boundary

In the 13-column layout, K (psychologists) and L (afternoon programme) remain outside the current native MASTER readback. The existing projection writer clears them and rewrites A:J plus M status; its test expects K/L blank. Patient-program VBA may repopulate K on edit; afternoon physiotherapy is separately stored and shown in the patient panel. A green A:J/M result is not proof of K/L. No code behavior changed. See design doc §15.

 
### PATIENT_PLANNER formula compatibility correction

Native source capture supports both direct same-row PATIENTS A:E links and the exact blank-guarded A:E formulas emitted by `planner_identity_formulas()`. It preserves Excel's exact-empty behavior and checks formula results against literal PATIENTS values. An integrated real-OOXML/fake-COM test now covers the production formula set. Native MASTER readback also has coverage for the expanded 13-column schema with status in M; K/L remain outside proof.

CI run `45679125582`: Windows **2922 passed / 30 warnings / 42.15s**; Ubuntu **2922 passed / 31 warnings / 29.86s**; both synthetic safety jobs passed.

No real Excel/operational XLSM. Gate 2 remains closed.

 
### PATIENTS / PATIENT_PLANNER mirror check

The native source capture now verifies A:E for every populated PATIENTS patient row. Planner formulas must match supported OOXML formulas and their source values; planner literals must exactly equal PATIENTS values. The one-call wrapper requires the identity-mirror row count to equal the preflight patient count, catching row/ID/room/name/status/infectious drift before later readbacks.

CI run `45680015176`: Windows **2923 passed / 32 warnings / 44.62s**; Ubuntu **2923 passed / 29 warnings / 24.37s**; both synthetic safety jobs passed. No real Excel/operational XLSM.


### 2026-11-28 — Υποχρεωτικός PowerShell execution rule

Επαναλήφθηκε γνωστό σφάλμα τμηματικής επικόλλησης: try ολοκληρώθηκε χωριστά, finally εκτελέστηκε στο νέο prompt ως άγνωστη εντολή, το Start-Transcript έμεινε ανοικτό και το Move-Item απέτυχε λόγω file lock. Το FINAL_STATUS=B του wrapper δεν είναι έγκυρο schema αποτέλεσμα. Το schema comparison των τριών frozen candidates παραμένει PENDING, όχι B.

**Από εδώ και πέρα:** για μακρά/κρίσιμη εργασία προτιμάται πλήρες μοναδικό .ps1 που εκτελείται μία φορά με powershell.exe -NoProfile -ExecutionPolicy Bypass -File <script.ps1>. Εναλλακτικά, ένα πλήρες & { ... } σε μία μόνο επικόλληση/υποβολή. Ποτέ χωριστά else/catch/finally, braces ή here-string terminators. Μην μετακινείς ενεργό transcript· πρώτα Stop-Transcript. Έλεγχε αμέσως κάθε $LASTEXITCODE και σταμάτα στο πρώτο failure. Πλήρης κανόνας: Documentation/POWERSHELL_OPERATOR_EXECUTION_STANDARD.md και §4.253 του master guide.

**Τρέχουσα τοπική κατάσταση:** branch work/afternoon-medical-scope-20261115, τελευταίο operator-confirmed local HEAD b2be9373, clean tracked status. Το PREPARED_SNAPSHOT focused test: 1 passed. Στοχευμένο warning diagnostic: 109 passed, 1 skipped (symlink unavailable), exit 0. Το εγκεκριμένο CC source απέτυχε σωστά στο projection preflight λόγω απουσίας Ψυχ_Ώρα από PATIENT_PLANNER. Η σύγκριση των τριών frozen candidates δεν ολοκληρώθηκε λόγω PowerShell wrapper split· μην επαναλάβεις τα ήδη πράσινα tests ή τον structural auditor χωρίς λόγο. Επόμενο βήμα: νέα, σωστά εκτελούμενη read-only schema comparison των τριών frozen candidates, με έλεγχο των baseline hashes και ακριβών headers. Κανένα workbook δεν έχει μεταβληθεί.


### 2026-11-28 — Pending replacement inventory snapshot added

Added \`daily_input_pending_decision_inventory.py\` and synthetic tests. It derives every and only unresolved \`THERAPIST_ABSENT\` session from the exact immutable \`DailyInputProjectionPreflight\` states, checks exact SessionID/PatientID/date/original-provider/original-time joins, counts all five daily statuses, binds the operation source hash separately from the current evidence-workbook hash, and creates deterministic canonical JSON. The evidence writer is exclusive, root-confined and revalidates the inventory digest before writing.

Full CI run **46161976361**, exact code/test HEAD \`bf8c6e34c71c45208f8312ff857aafe698cff07c\`: Windows **2958 passed / 28 warnings**, Ubuntu **2958 passed / 27 warnings**; both synthetic safety jobs passed.

This is a target inventory model/artifact only. It does not contain provider options or operator decisions, is not a workbook sheet or native Excel verifier, does not write XLSM/VBA or create a phase report/receipt. \`PENDING_DECISION_INVENTORY\` remains \`NOT_IMPLEMENTED\`. Next mobile step: build its separate native-readback report adapter by reusing the existing composite source-capture diagnostic. Gate 2 remains closed.

**PC-only queue unchanged:** read-only schema comparison of the three frozen H10 candidates remains pending after the earlier split PowerShell wrapper. The invalid \`FINAL_STATUS=B\` remains unusable. No frozen workbook was modified.


### 2026-11-28 — PENDING_DECISION_INVENTORY phase-report adapter implemented

Added \`daily_input_pending_decision_phase_adapter.py\` and its synthetic tests. The pending inventory module now also strictly decodes canonical JSON and reads exact artifact bytes under the evidence root. The adapter re-derives the complete inventory from the independent preflight, compares it with the reopened artifact, binds operation/source/date/workbook digest, reuses the existing composite native read-only Excel verifier, checks consistent native Excel version and all expected readback counts, then exclusively publishes and reopens the canonical phase report.

Contract status: **REPORT_ADAPTER_ONLY**, not IMPLEMENTED/trusted. Synthetic tests use injected fake native evidence; no actual Excel COM run is claimed. No workbook/VBA/production data changes; no receipt/journal/Apply/Restore/Gate 2 authorization.

Final CI run **46162899470**, exact code/test HEAD \`1b90e3dab9e5dc3d4bd9166e5c321ab665495cde\`: Windows **2964 passed / 30 warnings**, Ubuntu **2964 passed / 28 warnings**; both synthetic safety jobs passed. An earlier CI attempt exposed one stale test expectation for the number of report-only adapters (2963 passed, 1 failed); it was updated to include PENDING_DECISION_INVENTORY and the final exact head is GREEN.

**Next mobile engineering task:** implement \`REPLACEMENTS_REOPEN\` report adapter over existing replacement facts/suspension data, with exact operation/date/workbook binding and synthetic negative tests. No chooser/decision logic yet.

**PC queue:** frozen H10 candidate schema comparison remains pending; prior split wrapper's FINAL_STATUS=B is invalid. Local PC HEAD after current GitHub commits is not confirmed.


### 2026-11-28 — REPLACEMENTS_REOPEN report adapter implemented

Added \`daily_input_replacements_reopen.py\`, \`daily_input_replacements_reopen_phase_adapter.py\` and synthetic tests. The adapter requires the preceding PENDING_OPERATOR_DECISION operation and exact prior pending inventory. It joins each pending target to the immutable final session and requires exactly one outcome: an active replacement fact or an explicit TREATMENT_SUSPENDED cancellation. It checks replacement facts against effective daily states, suspension identity/date/state, exact final workbook digest, and reuses the existing macro-disabled native source-cell capture for DAILY_INPUT and DAILY_REPLACEMENT_FACTS. It publishes a canonical evidence artifact and phase report exclusively, with readback.

REPLACEMENTS_REOPEN registry status: **REPORT_ADAPTER_ONLY**. CI native capture is injected/fake; actual Excel COM has not run. The report does not authenticate the separate OPERATOR_RESOLUTION obligation, is not a trusted attestation, and does not enable receipt/journal/Apply/Restore. No workbook/VBA/production data mutation. Gate 2 remains closed.

Final CI run **46165623512**, exact code/test HEAD \`ad18f3305bd3d5f3a3caa7c1f6b55df575940f5a\`: Windows **2972 passed / 29 warnings**, Ubuntu **2972 passed / 28 warnings**; both synthetic safety jobs passed.

**Next:** build the separate OPERATOR_RESOLUTION evidence artifact/reader and bind the exact decision record to the pending inventory and operation. Do not infer operator approval from the lifecycle enum alone.

PC frozen H10 candidate schema comparison remains pending; prior split wrapper's FINAL_STATUS=B is invalid. Local PC HEAD is not yet confirmed.

## 2026-11-28 — H10 K schema comparison diagnostic added; local frozen-file read pending

The previous schema comparison wrapper failure remains a **wrapper SAFETY STOP**, not a candidate failure. No candidate was classified BAD and the frozen workbooks remain untouched.

Added on the active branch:
- `Python/rehab_excel/h10_k_schema_compare.py`: pinned baseline manifest and read-only OOXML schema comparison helpers.
- `Python/tools/diagnose_h10_k_schema_compare.py`: one-command diagnostic for the three frozen candidates.
- `Tests/test_h10_k_schema_compare.py`: synthetic tests for the pinned manifest and MASTER header-row detection.

The tool uses the existing `WorkbookPackageProbe`, checks each candidate against the exact SHA-256 and byte-size recorded in `INTEGRATED_TEST_BASELINE_MATRIX_20261115.md`, verifies ZIP integrity and VBA presence, then checks:
- MASTER header row identified by the exact B/C `Θάλαμος` / `Ασθενής` pair, with exact K/L/M labels.
- Exactly one row-1 occurrence of each PATIENT_PLANNER header: `PatientID`, `Ψυχ_Ώρα`, `Ψυχ_Ημέρες`, `Ψυχ_Ψυχολόγος`.
- Source SHA-256 and size unchanged after inspection.

It prints no patient values. It does not launch Excel/COM, save or modify a workbook, select an integration baseline, prove synthetic provenance, or grant native/operational acceptance. `_G` means exactly one schema match; `_B` means the completed comparison found zero or multiple matches; `_S` means a safety/baseline/read failure.

Three GitHub commits currently contain the files:
- `963f9968bdd9c96fa3f558fe69a64e607b1a2420`
- `f625ecac3b0ad6fe91373e2306e445f4875f608e`
- `54c104fb138a526deb20f0f1ce4adee3faeac956`

At this documentation update, GitHub Actions synthetic safety runs for those commits were still in progress. No local Windows test or frozen-file comparison has yet been executed. Do not call this Python GREEN, native Excel GREEN, or candidate selection.

**Next PC action:** fast-forward the local branch, run only `Tests/test_h10_k_schema_compare.py`, then run `Python/tools/diagnose_h10_k_schema_compare.py`. Preserve the generated report and return its complete output. Do not rerun the older structural auditor, the previously green receipt tests, or any frozen workbook operation.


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


## 2026-11-29 — Universal time/day group rule and next PC inventory

Operator confirmed that slash-separated time groups and weekday groups must have exactly matching counts for every treatment. Shared parser `programme_mapping.split_weekly_cell` now enforces this. One clock with one ungrouped weekday list remains valid; two clock/day groups pair left-to-right; one clock with multiple slash-separated day groups is rejected. ΕΦΑ repeated weekday at distinct explicit times remains preserved. Cross-platform full regression run `46272048297`: Windows 3,009 passed / 33 warnings; Ubuntu 3,009 passed / 31 warnings; all four jobs succeeded.

Source inspection found the interactive `frmPatientScheduling` still has one day-pattern selector and one time selector per treatment. Multi-group authoring through the UI is not implemented/proven; granular `PROGRAM_WEEKLY_SLOTS` remains the lossless representation. Do not put slash-time strings in legacy single-clock PATIENT_PLANNER fields.

The uploaded 10/11/2026 manual was read-only inspected in this conversation: 5 populated F reclining cells, 19 U legacy-afternoon cells, 0 V pool cells; source unchanged. It remains a historical snapshot and the F/U/V seed gate remains closed.

New privacy-safe tool/test staged: `Python/tools/inspect_disposable_treatment_catalogue.py` and `Tests/test_inspect_disposable_treatment_catalogue.py`. It inspects only an XLSM under `Excel/previews`, outputs treatment catalogue labels, planner headers and aggregate counts, never patient/provider names or IDs, does not execute macros or save, and verifies source digest unchanged. GitHub CI run `46272846380` is pending at this note. Next PC action after CI confirmation: sync branch and run this tool against `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm`; use its aggregate output to establish actual treatment menu/schema readiness before patient workflow. Do not use `inspect_patient_planner_schema.py`, which prints patient identifiers/names. Do not finalize a test day until the target workbook's patient-data context is confirmed.


**CI completion update (29/11/2026):** GitHub Actions run `46272846380`, exact code/test HEAD `68f2fd8beb00ddc2f97e836d85b9adccf2c1e2d7`, completed **4/4 jobs SUCCESS**. Full regression: Windows **3,012 passed, 34 warnings**; Ubuntu **3,012 passed, 30 warnings**. The new privacy-safe disposable treatment catalogue inspector and its synthetic tests are included in this GREEN run. The later parser docstring-only correction is commit `70cd06c19993ab0b459ad601fb4a14449edb6f80` and changes no behavior. Actual local workbook inspection is still PENDING.

## 2026-11-29 — Current operator continuation: read-only treatment catalogue/schema inventory before DEMO workflow

The previous PC inventory is now fully implemented and CI-verified. Tool: `Python/tools/inspect_disposable_treatment_catalogue.py`; tests: `Tests/test_inspect_disposable_treatment_catalogue.py`. GitHub Actions run `46272846380`, code/test HEAD `68f2fd8beb00ddc2f97e836d85b9adccf2c1e2d7`: 4/4 jobs SUCCESS; Windows 3,012 passed / 34 warnings; Ubuntu 3,012 passed / 30 warnings. Current branch HEAD at this handoff is documentation-only descendant `79282aef1d93bd74c20ea7bf712bd7229629ab2c`.

**Next PC action:** close Excel; confirm clean local branch; fast-forward; run the inspector only against `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm`. It uses openpyxl read-only, no Excel/COM/macros/save; reports SETTINGS E treatment labels, SETTINGS I psychologist count, PATIENT_PLANNER headers/duplicates, PROGRAM_WEEKLY_SLOTS headers/count, PATIENTS/PATIENT_PLANNER aggregate row counts, VBA presence and SHA-256 before/after. It does not print patient names, PatientIDs or therapist names. Exit 0 proves read-only inspection and source unchanged, not schema completeness or DEMO acceptance. Do not use legacy `inspect_patient_planner_schema.py`, which emits patient identifiers/names.

The operator clarified that workbook names may be former or current patients and are being used for this work. Treat the workbook as private/potentially real patient data, not fictional-only. No patient edits, test day, finalization or save during this inventory. Do not upload output containing patient-level data; this tool is designed to emit only privacy-safe schema and aggregate counts.

**Why this is the next step:** determine the exact available specialty menu and planner schema, including Ψυχ and PROGRAM_WEEKLY_SLOTS, before entering/editing a patient. The result determines whether to use a new schema-ready disposable derivative or proceed to controlled patient/program workflow.

**Next functional roadmap:** (A) catalogue/schema readiness; (B) patient registration/edit and treatment add/change/remove; (C) MASTER/PATIENT_PLANNER/PROGRAM_WEEKLY_SLOTS readback; (D) Save/Close/Reopen; (E) ΦΘ replacement conflict check against every other specialty's weekday-specific times; (F) daily history/statistics only through an approved disposable path. The current form supports add/edit but explicit removal and effective-dated programme-change history remain unproven. UI authoring of multiple slash-separated groups is not implemented/proven, despite shared parser support. Do not store slash-time strings in legacy single-clock fields.

Universal weekday/time convention: applies to all specialties; exact equal counts of slash-separated clock/day groups, paired left-to-right; hyphen joins days sharing a time; one clock + one ungrouped day list remains valid; repeated weekdays in separate groups remain separate appointments. ΦΘ has stable recurring times; other-specialty time variation matters primarily to patient-conflict detection during ΦΘ replacement search.

The 10/11/2026 manual is historical; its read-only counts F=5, U=19, V=0 remain unresolved import blockers. No bypass of F/U/V, no automatic import of old U, no inferred outpatient source. Afternoon UI remains deferred. Gate 2, Apply/Restore and positive operational transactions remain closed. See the new detailed operator plan in §4 of `DIOMIL_MASTER_CONTINUITY_GUIDE.md`.


## 2026-11-29 — Latest grouped patient-program work

Latest branch work after the earlier catalogue inventory checkpoint:

- Grouped programme model/expansion: `Python/rehab_excel/patient_program_groups.py`.
- Rollback-safe in-memory weekly partition writer: `Python/rehab_excel/weekly_slots_writer.py`.
- Grouped bridge protocol: `patient_program_bridge.py expand-vba`, with actual tab-delimited SLOT records.
- Lossless repeated CURRENT parser: `patient_program_current.py`.
- PC results: grouped+writer+reader **26 passed**; bridge after tab-delimiter fix **15 passed**; CURRENT parser after correcting test fixtures **5 passed**.
- Latest form source change: `patient_program_form_vba.py` now accumulates every repeated CURRENT row in per-treatment VBA Collections, displays multi-row summaries, retains the single-row legacy editor path, and blocks editing/automatic completion/legacy save when multiple rows exist. The old one-row save is explicitly fail-closed for multi-row data.

**Important:** the latest VBA form source and its new source-contract tests have not yet been run on the PC. No true multi-group editor or two-sheet save transaction exists yet. The Python weekly writer is not called by VBA and does not save a workbook. No native Excel round-trip has been done.

**Immediate PC action after fast-forward:** `$env:PYTHONPATH="$PWD\Python"; python -m pytest -q Tests/test_patient_program_form_vba.py`. Return complete output. Do not rerun unrelated previously green suites.

**Next engineering sequence:** after form tests pass, add an actual multi-row group editor; serialize rows to SLOT; implement a native VBA transaction that resolves source-cell mappings from live headers, snapshots both PATIENT_PLANNER and the affected PROGRAM_WEEKLY_SLOTS partition, writes and independently verifies both, saves once, and rolls back both on failure. Then use only an approved disposable XLSM for native Excel save-close-reopen verification. No production/frozen workbook edits.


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


## 2026-11-29 — Latest engineering checkpoint: duration-aware ΦΘ replacement validation

**Live branch HEAD:** `27e856e23cb95cfdeee01bf4525384f1e269f9ec`  
**CI:** Actions run `46306496297`, final code/test HEAD above, **4/4 SUCCESS** (Windows and Ubuntu full regression; Windows and Ubuntu synthetic safety).

The ΦΘ replacement candidate filter and daily replacement hard check now reject interval overlaps, not only identical start times. Standard treatments use 45 minutes; Ανακλινόμενο uses 30 minutes; touching endpoints are allowed. Four focused tests cover the candidate filter, recliner duration, daily replacement and guided final validation.

**Important scope limit:** `recurring_patient_conflict_ids`, used by the separate permanent recurring-assignment check, remains exact-start-time. Do not describe all patient conflict paths as duration-aware.

**No PC action is required to validate this source change:** the full cross-platform CI is GREEN. The outstanding PC-only step remains the single privacy-safe read-only catalogue inspection of `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm` using `Python/tools/inspect_disposable_treatment_catalogue.py`, after closing Excel and fast-forwarding the local branch. Do not use the PII-printing legacy planner inspector, edit the workbook or finalize a test day during the inventory.

**Next mobile engineering task:** continue the real multi-group patient-program editor design and implementation. Repeated CURRENT rows are preserved and summarized, but no actual multi-row editor or coordinated PATIENT_PLANNER + PROGRAM_WEEKLY_SLOTS transaction exists. Keep multi-row saving disabled until both representations can be snapshotted, written, independently read back, saved once and rolled back together. No native Excel or operator acceptance is implied by this CI result.

## 2026-11-29 — Handoff correction: grouped patient-program implementation and guide recovery

The active branch was compared with the last full guide checkpoint `27e856e23cb95cfdeee01bf4525384f1e269f9ec`: it is 77 commits ahead. The current branch's Master Continuity Guide had been reduced from 4,445 lines to only §4.267 (12 additions / 4,436 deletions). The full guide was restored from the last complete checkpoint, the current §4.267 was retained, and §4.268 was appended. New guide blob is `7bfd4379040058b30e1f1ac991b16e0e2824f6be`; restoration commit `19d314e00bf0540d235898b9a7c5afcb876ec1dc`.

Current source inspection:
- `patient_program_form_vba.py` has ordered repeated-CURRENT collections, grouped draft controls (New/Add/Update/Remove), and read-only grouped expansion validation.
- `patient_program_bridge.py` supports `expand-editor-vba` and emits SLOT rows; it does not write the workbook.
- `patient_program_transaction.py` coordinates two worksheets in memory and rolls back in-memory values/formats; it performs no file I/O or workbook save.
- The live UserForm's `SavePatientProgramAtomic` remains legacy single-row persistence and deliberately rejects grouped-edit state. The grouped validation button does not save.
- Therefore there is still no VBA-integrated two-sheet transaction, durable Save/Close/Reopen proof, or operational grouped programme editing.

The current native diagnostic source contains the corrected Auto_Open pattern and lowercase Windows bridge-path candidates. The operator's latest native run stopped on strict source mismatch at line 9 / column 30 (P versus p). The source correction exists, but no exact-current-HEAD CI GREEN was independently verified in this review. Do not weaken strict VBA equality.

**Next:** verify CI for the exact branch HEAD; after green, PC fast-forward and rerun only `diagnose_patient_program_form_native.py` using the existing disposable source/output variables. Capture any next SAFETY_STOP verbatim. Cloud/mobile work may continue on the VBA-native grouped transaction integration, reusing the existing grouped contract/writer and preserving the fail-closed save guard. Do not rerun already-green parser/bridge suites without a relevant change.

The uploaded 10/11/2026 manual remains historical and read-only: F=5, U=19, V=0. No source workbook or Excel file was modified. Full real-data seed remains blocked; outpatient source/clinical approvals are not inferred. Gate 2, Apply/Restore and positive operational transactions remain closed. See Master Guide §4.268.

### Additional integration blocker — MASTER projection

A second source trace found that `patient_program_transaction.py` clears legacy `PATIENT_PLANNER` time/day/provider cells for every grouped partition, while `patient_program_master_render_vba.py::BuildTreatmentDisplay` reads only those legacy cells and not `PROGRAM_WEEKLY_SLOTS`. The replacement reader does overlay granular rows for scheduling, but MASTER rendering does not. Therefore connecting the current transaction as-is would make the MASTER treatment cell blank after grouped save. Before enabling grouped persistence, retain a faithful single-group legacy mirror and extend the existing MASTER renderer to render every granular group for multi-group treatments; include MASTER in independent readback and rollback tests. See Master Guide §4.269.

### 2026-11-29 — Grouped MASTER renderer source implementation (verification pending)

After identifying in §4.269 that the MASTER renderer read only PATIENT_PLANNER while the in-memory grouped transaction cleared those cells, `patient_program_master_render_vba.py` was updated. It now reads matching `PROGRAM_WEEKLY_SLOTS` rows first, groups by clock and optional name, preserves weekday order and repeated weekdays at distinct clocks, and falls back to legacy cells only when no matching granular rows exist. A present but malformed granular sheet fails closed. Four source-contract tests were added to `Tests/test_patient_program_master_render_vba.py`.

Commits: code `c1956ea38c5b719fe02e0246a2e9c569e019bc10`; tests `21671a349c184f49ddc3634f0b496497ab5f62fe`. **Not yet run in pytest/CI or native Excel.** Next: focused renderer tests, then disposable native install/readback and visual check for wrapping/row height. Grouped Save remains disabled until two-sheet transaction and MASTER readback/rollback are proven. See Master Guide §4.270.

### 2026-11-30 — Exact-HEAD CI GREEN

Verified GitHub Actions run `46315266378` against exact branch HEAD `3b54f13fa13dff111a667b329236676db8cd39d8`: 4/4 jobs successful. Windows full suite 3,095 passed (31 warnings); Ubuntu full suite 3,095 passed (28 warnings); Ubuntu synthetic safety 233 passed; Windows synthetic safety 233 passed. The new grouped MASTER renderer tests are included. This is Python/mock/synthetic CI only, not native Excel/VBE, visual or Save/Close/Reopen acceptance. Next engineering step is VBA-native grouped persistence using bridge SLOT rows, with PATIENT_PLANNER + PROGRAM_WEEKLY_SLOTS + MASTER snapshot/readback/rollback. Grouped Save remains disabled. See Master Guide §4.271.

### 2026-11-30 — MASTER source-cell integrity + isolated native diagnostic

The grouped MASTER renderer now rejects any matching weekly row whose SourceCell differs from the exact PATIENT_PLANNER treatment time-cell address. Missing time header with a present granular sheet also fails closed. An isolated installer changes only PatientProgramMasterRender; a new disposable native diagnostic installs it with macros disabled, verifies unrelated VBA source unchanged, saves/closes and reopens read-only for exact source readback. It does not render cells or touch patient data.

Exact-HEAD CI run `46316572070` at `f1ab4ffbe8a1b07d40351f69e1ec797ba35f22b9`: 4/4 jobs successful. Full suite 3,103 passed on Windows (34 warnings) and Ubuntu (30 warnings); synthetic safety 233 passed on both OS. This supersedes the earlier stale-test-assertion failure, which was fixed and rerun successfully.

Next PC action after fast-forward: run `Python/tools/diagnose_patient_program_master_render_native.py --source $source --output $masterOutput` on an approved disposable preview. This is source-install/readback only. Then create a separate synthetic native render smoke test for grouped cells, row heights and wrapping. The patient-program form native diagnostic remains separate. Grouped Save remains disabled. See Master Guide §4.272.

### 2026-11-30 — Native MASTER diagnostic SAFETY_STOP and next action

PC diagnostic stopped at the guard comparing unrelated VBA component inventory/source: `Unrelated VBA component inventory/source changed`, exit 2. The diagnostic deletes its disposable output on exception. It opens Excel on the disposable copy, not the source; however, the final source-hash postcondition was not reached, so don't claim that check passed. No source modification is indicated.

Added name-only mismatch details to the diagnostic: added component names, missing names, changed component names. No VBA source or patient-cell content is printed. Exact-HEAD CI run `46317178297` at `cfe48548230fa1aa474bc229fe0e0a08d9a87e06`: Windows/Ubuntu full regression 3,104 passed each (31 warnings each); synthetic safety 233 passed each; 4/4 jobs GREEN. This validates instrumentation only, not the native mismatch.

Next: fast-forward to current branch HEAD and rerun on the same approved disposable source with a new output filename. Do not manually rename or alter components. Use the name-only delta to isolate the issue. MASTER native acceptance and grouped Save remain blocked. See Master Guide §4.273.

### 2026-11-30 — Native grouped transaction source staged; not wired

Added `Python/rehab_excel/patient_program_transaction_vba.py` with isolated installer and public `PersistGroupedPatientProgram(patientId, response)`. It strictly parses SLOT output, validates the existing weekly source and source-cell mapping, rechecks patient same-start and treatment-duration overlaps (45 minutes standard / 30 minutes Ανακλινόμενο), replaces target partitions without shifting other patients, preserves a single-group legacy PATIENT_PLANNER mirror only when lossless, clears legacy single-value cells for multi-group schedules, snapshots PATIENT_PLANNER + PROGRAM_WEEKLY_SLOTS + MASTER D:K, verifies all three projections, saves once, and restores all three in-memory snapshots/events on pre-commit failure.

New source-only disposable installer/readback diagnostic: `Python/tools/diagnose_patient_program_transaction_native.py`. Exact-HEAD CI run `46413466606` at code/test HEAD `0b5e2fa115234ce59d02d6b352401c18700b7ba5`: Windows 3,128 passed / 30 warnings; Ubuntu 3,128 passed / 32 warnings; synthetic safety 233 on both OS; 4/4 GREEN.

**Not accepted:** VBA not yet natively compiled/executed; no transaction invoked; no native Save/Close/Reopen; module not wired to form; multi-group Save remains disabled. In-memory rollback is not crash-safe/durable proof. Explicit all-group removal and separate therapist-capacity/cross-patient conflict checks remain out of scope. Current shared parser permits same weekday at different clocks only for ΕΦΑ; transaction mirrors this existing rule.

Next PC: run MASTER renderer native diagnostic with fresh output and interpret name-only component delta; then run transaction-module native install/readback diagnostic on approved disposable source. After both gates, create a separate synthetic workbook fixture to execute success and forced-failure rollback. Only then wire form Save. See Master Guide §4.274.

### 2026-11-30 — Synthetic native grouped transaction harness prepared

Added `Python/tools/diagnose_patient_program_transaction_synthetic_native.py` and focused tests. It builds fresh four-sheet XLSX fixtures with fictional IDs only, converts them to XLSM in isolated native Excel, installs the actual renderer and transaction modules, and tests: (1) one-group legacy mirror, (2) multi-group legacy clear, (3) the canonical ΕΦΑ same-weekday/distinct-clock case, and (4) a forced post-write renderer failure with three-surface rollback and unchanged disk readback. It verifies exact VBA source after Save/Close/ReadOnly-Reopen and preserves a second synthetic patient's rows. Macro security is lowered only inside a separate Excel instance for the newly generated synthetic workbook; no patient-care workbook is opened.

Exact-HEAD CI run `46416168595` at code/test HEAD `90ba39ad596568ef2e1a0c43bdc75a121faf6dab`: Windows and Ubuntu full suites each 3,142 passed (32 warnings); synthetic safety 233 passed on both OS; 4/4 GREEN.

The harness is prepared, NOT yet executed on the PC. No native transaction acceptance or VBA execution is claimed. The transaction module remains unwired; grouped Save remains disabled. See Master Guide §4.275.

### 2026-11-30 — Explicit treatment-group removal protocol added

Closed the source-level gap where removing the final group of a previously scheduled treatment could not be represented. New bridge flag `--clear-treatment "Treatment|SourceCell"` emits a strict CLEAR record. The form tracks whether a treatment had CURRENT rows and only emits CLEAR when the user explicitly enters group-edit mode and removes all those pre-existing groups. A new empty treatment remains invalid. The native transaction accepts mixed SLOT+CLEAR responses only and blocks CLEAR-only all-program-empty requests, validates patient/treatment/source-cell, clears only the selected patient+treatment partition, clears legacy planner cells, and verifies empty weekly and MASTER readback before its one Save.

Focused bridge, native transaction and form tests added. Exact-HEAD run `46419692577` at `fcac94ce2fb4b7b00a54d649b2c6886d8fe9c6a9`: Windows and Ubuntu full suites each 3,155 passed / 31 warnings; synthetic safety 233 passed on each OS; 4/4 jobs SUCCESS. This is source/CI evidence, not native Excel execution. Native MASTER component-delta diagnostic remains pending; transaction native install/readback and synthetic execution remain pending. Save button remains fail-closed. See Master Guide §4.276.

### 2026-11-30 — CLEAR safety refinement; all-program-empty remains blocked

The explicit CLEAR protocol is now deliberately restricted to a mixed SLOT+CLEAR response. The form builder, Python bridge and native VBA parser all reject CLEAR-only responses with zero SLOT records until the all-program-empty policy is explicitly approved. The form also tracks prior CURRENT groups and enters group-edit mode before removing a final single legacy group, preventing stale draft values from re-creating it. The native transaction rejects CLEAR when that patient+treatment has neither existing weekly rows nor a nonblank legacy planner schedule.

The synthetic native harness now covers mixed SLOT+CLEAR (clear synthetic ΦΘ while replacing with Εργο), in addition to single-group mirror, multi-group clear, ΕΦΑ repeated weekday/distinct clock and forced rollback. It retains five synthetic XLSM outputs and does not open a patient-care workbook.

Exact-HEAD CI run `46421724036` at code/test HEAD `9fd49327e098c76c34c3461650c3f5760dbcd250`: Windows full regression 3,159 passed / 32 warnings; Ubuntu 3,159 passed / 28 warnings; synthetic safety 233 passed on each OS; 4/4 SUCCESS. Native Excel execution remains pending.

The full Master Continuity Guide was restored from the intact prior version and re-verified at 4,772 lines after adding §4.276. The complete historical chapters and §4.275 synthetic-harness checkpoint remain present.

Next PC gates: rerun MASTER renderer diagnostic using component-name delta; run isolated transaction-module install/readback; then run the five-output synthetic native harness. Only after all native gates pass may the Save button be wired. Grouped Save remains disabled. See Master Guide §4.276.


### 2026-11-30 — Grouped editor draft-selection safety correction

Source review found that the UserForm's shared `mSelectedGroupIndex` was not reset when switching treatments. This could carry a selected group position into another treatment and let a later Update target the wrong collection position. The form could also discard uncommitted group-control values when switching treatments or pressing New.

Implemented in `Python/rehab_excel/patient_program_form_vba.py`:
- Added `GroupEditorHasUncommittedChanges()` to detect changed selected-group values and unadded group values.
- Added `RestoreTreatmentSelection()` to return the treatment list to the current editor when switching is blocked.
- Treatment switching now requires Update/Add before leaving an uncommitted group, preserves the single-row legacy draft save, and resets `mSelectedGroupIndex` before loading a different treatment.
- The New action now blocks if visible group values have not been committed.

Added `test_grouped_editor_switch_resets_selection_and_blocks_uncommitted_changes` to `Tests/test_patient_program_form_vba.py`.

Code/test HEAD: `442bac2dd5bcd7645d566476126f5827a1055342`. CI for this exact HEAD is pending. The previous run `46421724036` at `9fd49327e098c76c34c3461650c3f5760dbcd250` remains valid only for the earlier code. No local pytest, native Excel compile/interaction, workbook save, or patient-data write is claimed. Grouped Save remains disabled; PC native gates remain those in Master Guide §4.276.

### 2026-11-30 — Grouped Patient Program current continuation
The current grouped transaction and UserForm draft-safety checkpoint is in Master Guide §4.278. Tested code/test HEAD `4d240dc8e7248780994f6daa0dee5887e8375e28`; branch tip `783f7bb242df27abb6733cdb76ef180af15764d4` is documentation-only after that head. Exact-HEAD CI run `46441830773`: 3,169 passed Windows, 3,169 passed Ubuntu, synthetic safety 233 each, 4/4 SUCCESS. Native MASTER renderer, transaction-module install/readback and seven-output synthetic Excel execution remain PC-only. Grouped Save is not wired.


### 2026-11-30 — Legacy-only PATIENT_PLANNER overlap validation added

The last exact-HEAD CI GREEN baseline remains code/test HEAD `4d240dc8e7248780994f6daa0dee5887e8375e28`, run `46441830773`: Windows 3,169 passed / 33 warnings; Ubuntu 3,169 passed / 30 warnings; synthetic safety 233 each. The current code/test snapshot at branch checkpoint `ba722d602b245523951e710c98ddd5e87b174ef1` is pending exact-HEAD CI verification. Do not treat the earlier run as covering the new changes.

A source review found that candidate overlap validation included incoming SLOTs and unchanged PROGRAM_WEEKLY_SLOTS rows, but omitted untouched treatment programmes stored only in PATIENT_PLANNER. This is a real representation: weekly slots supersede only the matching patient+treatment planner cell; all other legacy cells remain active.

Native VBA now adds every unchanged legacy-only treatment schedule to the candidate before validating overlaps. Blank day patterns and all Python-reader daily aliases (`Καθ/να`, `Καθημερινά`, `Καθημερινό`) expand Monday-Friday; legacy abbreviations include single-letter Δ and Π. The synthetic fixture also seeds non-overlapping `Καθημερινά`, `Καθημερινό` and `Δ-Τρ-Τε-Πε-Π` schedules to exercise those parser branches natively. Missing source headers, invalid time/day values and missing required ΦΘ/robotic therapist fail closed. The 45-minute standard / 30-minute Ανακλινόμενο overlap check remains before any write.

Focused source tests were added. The native synthetic harness now has eight outputs, including a new legacy-only case: a daily ΦΘ at 08:00 must reject a Tuesday Εργο at 08:30 before writes and preserve all three projections after read-only reopen. No native Excel run has occurred; no patient-care workbook was opened or modified. Grouped Save remains disabled and the transaction remains unwired.

See Master Guide §4.279 for exact commits and PC sequence.

## 2026-11-30 — Grouped Patient Program legacy-only overlap guard: exact-HEAD CI GREEN

The stale source-contract assertion in `Tests/test_patient_program_transaction_vba.py` was corrected without changing VBA implementation. It now checks the actual legacy loop (`For Each legacyTreatment In knownTreatments`) and dictionary key (`Not weeklyTreatments.Exists(treatment)`).

Exact code/test HEAD: `a3912e1c5f0acbf60fd1c6b547fa28050b65b3f3`. GitHub Actions run `46450118539`, 4/4 SUCCESS: Windows 3,176 passed / 30 warnings; Ubuntu 3,176 passed / 28 warnings; synthetic safety 233 passed on each OS.

Evidence is Python/source-contract CI only. Native Excel install/readback, native VBA execution, the eight-output synthetic native harness, and native UserForm interaction remain pending. Grouped Save remains disabled; no patient-care workbook or patient data was modified. PC-only next sequence: MASTER renderer disposable install/readback; isolated PatientProgramTransaction install/save/close/read-only-reopen; execute all eight synthetic-only harness outputs. Do not use H10 or a patient-care workbook. Local PC HEAD is not confirmed.

## 2026-11-30 — OPERATOR_RESOLUTION evidence artifact/reader (source CI GREEN)

Added `daily_input_operator_resolution.py` and focused tests. The artifact requires an explicit decision-record ID, resolution mode, and exact target-session set, and binds these to the exact pending inventory digest and operation identity. Added canonical decoder, exclusive evidence-root writer, readback, and `validate_operator_resolution_binding` to recheck a reopened artifact against the exact transition and inventory. The phase-verifier contract scope now names the pending inventory digest, resolution mode and exact target set.

Exact code/test HEAD `88ccdc819bf37a404691e8547bc6b7d9b5f26825`; run `46452119076`, 4/4 SUCCESS: Windows 3,193 passed / 31 warnings; Ubuntu 3,193 passed / 28 warnings; synthetic safety 233 passed on each OS.

Boundary: artifact hash/canonical readback proves integrity and binding only, not operator identity/authenticity or trusted attestation. `OPERATOR_RESOLUTION` remains NOT_IMPLEMENTED. The existing `REPLACEMENTS_REOPEN` adapter has not yet been changed to require/read this separate artifact; integration of both distinct evidence obligations is the next mobile-safe step. No journal append, Apply/Restore, Gate 2, native Excel, or production workbook mutation is authorized or claimed.

## 2026-11-30 — OPERATOR_RESOLUTION + REPLACEMENTS_REOPEN paired report adapter

The REPLACEMENTS_REOPEN adapter now requires and reads the separate operator-resolution artifact, revalidates its binding to the exact preceding operation and pending inventory, and rechecks its SHA-256 after native capture. It persists two distinct phase reports: the replacement report and an OPERATOR_RESOLUTION report explicitly marked `INDETERMINATE`. Report IDs must differ. Missing, forged, changed or colliding inputs fail closed.

Exact code/test HEAD `740875cd34d1ea8cebf9a0cf7dee426a9d4079a8`; run `46455405424`, 4/4 SUCCESS: Windows 3,197 passed / 29 warnings; Ubuntu 3,197 passed / 31 warnings; synthetic safety 233 per OS.

Boundary: source/synthetic CI only, native capture mocked. OPERATOR_RESOLUTION remains NOT_IMPLEMENTED and REPLACEMENTS_REOPEN remains REPORT_ADAPTER_ONLY; neither report is accepted as positive phase authorization. No journal append, Apply/Restore, Gate 2 or production workbook mutation.

## 2026-11-30 — Receipt codec rejects INDETERMINATE operator evidence

Added a regression proving that an OPERATOR_RESOLUTION evidence item marked `INDETERMINATE` cannot be encoded as a successful transaction receipt. The receipt schema remains success-only (`VERIFIED`). This prevents the report-only operator artifact from being promoted into phase authorization.

Exact code/test HEAD `f890a0d312c1686beb24e36da5edc0b76fba3982`; run `46456086835`, 4/4 SUCCESS: Windows 3,198 passed / 29 warnings; Ubuntu 3,198 passed / 31 warnings; synthetic safety 233 per OS.

Next: inspect receipt-chain orchestration and trusted verifier-registry provenance without changing receipt authorization rules.

## 2026-11-30 — Multi-evidence receipt bundle validation

The transaction receipt module now has `validate_transition_receipt_bundle()`. It derives the complete required evidence sequence from the legal operation transition, requires exactly one receipt per evidence kind in canonical order, enforces unique receipt IDs/artifact locators, validates the predecessor hash chain across the bundle, and verifies each artifact's exact bytes under the evidence root.

The PENDING_OPERATOR_DECISION -> REPLACEMENTS_RESOLVED transition is explicitly ordered OPERATOR_RESOLUTION then REPLACEMENTS_REOPEN. Missing/extra/reordered/duplicate receipts, chain breaks and changed artifacts fail closed.

Exact code/test HEAD `b57d36f04e30579cc7464d3490eea7a56f10e7af`; run `46461929505`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety 233 per OS.

This is non-authorizing structural validation only. Trusted registry provenance, cryptographic attestation, phase receipt persistence and journal integration remain unresolved. No workbook or real patient data touched.

## 2026-11-30 — Attestation trust boundary review

The attestation claim decoder validates syntax/identity only. `require_trusted_verifier_attestation()` remains unconditional fail-closed. Registry status is 5 REPORT_ADAPTER_ONLY / 5 NOT_IMPLEMENTED / 0 IMPLEMENTED. The multi-evidence receipt bundle validator checks structural coverage and hash chaining, not authenticity.

Production trust decisions still need administrator input: trust root/key custody, signed verifier release/build pinning, separation of duties, trusted time/revocation/replay/offline policy, and Windows deployment/retention controls. No key or signer was created.

Next: read-only audit of journal-to-receipt linkage and crash recovery. Current journal row payload has no receipt-bundle digest; no schema/write change has been made.

## 2026-11-30 — Journal/receipt persistence gap confirmed

The read-only audit of journal codec, sheet adapter, VBA bridge and transition proposal tool confirms no durable journal-to-receipt linkage. The journal's five-column row/payload contains no receipt bundle digest; the native appender stages only and does not save; VBA only persists PREPARED; transition tooling remains proposal-only. No receipt orchestrator or crash recovery executor exists in the inspected path.

Do not treat the standalone receipt bundle validator as journal-integrated proof. Next: design the exact journal-to-bundle pointer and crash recovery states without changing journal schema, VBA or write paths.

## 2026-11-30 — Receipt/journal linkage and crash recovery design proposal

Read-only audit confirmed that the multi-evidence receipt bundle validator exists, but the five-column journal payload still contains no receipt-bundle locator/digest. The native worksheet appender stages one row without saving; VBA persists PREPARED only; the transition tool remains `TRANSITION_PROPOSAL_ONLY`. No durable receipt store, bundle pointer or recovery executor was found in the inspected code path.

Created `Documentation/DAILY_INPUT_RECEIPT_JOURNAL_LINKAGE_AND_RECOVERY_PROPOSAL_20261130.md`. It compares two storage/linkage choices, proposes an immutable ordered bundle manifest plus journal payload pointer (locator + SHA-256), explicitly handles PREPARED revision 0 and legacy history, defines persistence order and a crash-state recovery table. Option A is a recommendation for review only, not an approved schema choice.

No code, journal schema, VBA, workbook, receipt writer, trust root or Apply/Restore path changed. Exact branch HEAD before this documentation commit: `b15c5cc037005f365e791756eacaa688dac81e10`; run `46462910961` 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety both SUCCESS. New documentation-only HEAD CI must be checked separately.

### Proposal verification baseline

The proposal/documentation HEAD `6443c4d9e0c1f67cade14c1f567e8f006152bd8e` passed run `46463880279`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety both SUCCESS. No code/test changes were made by the proposal. Code/test baseline remains `b57d36f04e30579cc7464d3490eea7a56f10e7af`.

### Proposal review addendum — PREPARED genesis and receipt-v2 binding

The proposal was strengthened after inspecting `validate_phase_verifier_report()` and the current receipt dataclass:
- PREPARED revision 0 cannot use the ordinary multi-transition bundle validator; it needs a dedicated genesis bundle validator requiring exactly PREPARED_SNAPSHOT and no predecessor.
- Receipt v1 does not bind the exact phase-report or attestation claim files. A future receipt v2 must bind their locators and digests, then cross-check receipt -> report -> evidence and attestation -> report.
- The current phase report validator rejects REPORT_ADAPTER_ONLY/NOT_IMPLEMENTED contracts, and trusted attestation always denies. No positive receipt is currently possible.

Updated proposal commit: `2177337cd3874ff93039a8e7d3a311d2b5eae2a5`. Documentation only; no code/schema/VBA/workbook change.

### Proposal refinement CI

Exact proposal-refinement documentation HEAD `070ea2bc3206bed004aabb80618d9a3e8c68a052`; run `46464712652`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety both SUCCESS. Documentation-only; no code/test change.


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


## 2026-12-01 — Provider ownership source reconciliation and current remote checkpoint

Live branch HEAD `5776c3b75a26602379e8f23840135dafc33a4e64`. Executable code/test HEAD `6b6f6953c29fbb0fb3d764633f145f128a62cc27`; exact run `46692391925`, 4/4 SUCCESS. Documentation-only live HEAD run `46692575785`, 4/4 SUCCESS. The exact passed-test count was not extracted; the previous 3,216 count belongs to the pre-correction code and must not be reused.

Read-only source review reconciled the provider-role contracts: `automatic_patient_schedule.py` treats only ΦΘ as provider-owned; the persisted `PROGRAM_WEEKLY_SLOTS` contract and VBA grouped transaction require named providers for both ΦΘ and Ρομποτικό; Robot's persisted provider label reservation semantics remain unresolved. `patient_program_draft.py` maps Robot to the physiotherapist category but leaves its provider optional for automatic scheduling. Εργο/Λογο/Ψυχ names remain display metadata. `BaseScheduleEntry` has no explicit resource-role flag, and the interval helper accepts every nonblank provider passed by its caller. The full audit is `Documentation/PROVIDER_ROLE_CONTRACT_RECONCILIATION_20261201.md`; Master Guide §4.294 is authoritative.

No code, tests, VBA, workbook or patient data changed. Grouped Save remains disabled. Cross-patient conflict integration is blocked pending explicit Robot resource semantics and source-bound shared-slot authorization. The PC-only next action remains the guarded fast-forward in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`, followed by the eight-output synthetic native harness in a fresh folder with Excel closed. Preserve untracked files and all outputs. The harness does not prove cross-patient capacity policy or failed-Save crash durability. No Gate 2, Apply/Restore or patient-care transaction.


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


## 2026-12-01 — Diagnostic wrapper focused tests reported GREEN

Operator reported `59 passed in 3.46s` and `DIAGNOSTIC_WRAPPER_TESTS=GREEN`. The result is recorded in `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. The supplied console excerpt did not include local HEAD, exact command or test-file list; do not infer them. This is focused Python diagnostic-wrapper evidence only, not native eight-case transaction acceptance. Before the next native run, verify the wrapper source exists at the synchronized live code/test HEAD. Keep Grouped Save disabled.


## 2026-12-02 — Shared-slot approval event-history codec CI GREEN; PC gate next

Live code/test commit `645d46f4c3e23bc54de4abdb705bd628a85811ea`; exact CI run `46971616709`: **4/4 SUCCESS**. Full Python regression **3,325 passed / 31 warnings** on Windows and **3,325 passed / 31 warnings** on Ubuntu; both synthetic safety jobs SUCCESS. The second codec failure was the missing `time` import in the decoder and was fixed narrowly; no tests removed or relaxed. Documentation checkpoints follow at `59ec4eb558ad436c4a3183dfbbed031f7fd0a0d6` and `f8ed57093ba3f9a7b371229158b4bdded84fcbed`; current live branch HEAD is `f8ed57093ba3f9a7b371229158b4bdded84fcbed`.

**Next PC action:** use the collision-guarded fast-forward procedure in `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md` to sync to the live branch tip, then run only `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, and `Tests/test_recurring_conflicts.py`. Capture complete output and actual pytest exit code. The earlier 86-pass focused result predates the event-history codec. Keep all existing untracked artifacts; no clean/stash/reset/delete. Excel must be closed for sync. No Excel/VBA/workbook/worksheet/bridge/UserForm/Grouped Save integration is authorized by this checkpoint. Grouped Save remains disabled; trusted identity and durable approval storage remain unresolved.


## 2026-12-02 — Approval event-history codec operator-PC gate GREEN

Operator synced safely to the branch tip and ran the three focused test files: `Tests/test_shared_slot_approval_ledger.py`, `Tests/test_recurring_shared_slots.py`, `Tests/test_recurring_conflicts.py`. Result: **95 passed in 1.26s**, actual pytest exit code **0**, `SHARED_SLOT_APPROVAL_FINAL_TESTS=GREEN`. This closes the focused PC verification gate for the current pure-Python shared-slot approval model and canonical hash-chained event-history codec.

Next source-only step: specify trusted approver identity/authorization and durable append-only storage/recovery contracts before implementing adapters. Required boundaries include independent protection of the event-chain head, exclusive storage ownership, atomic append/commit, replay/idempotency, and fail-closed recovery from partial/corrupt writes. The existing SHA-256 chain alone is not authentication or secure persistence. No Excel/VBA/workbook/worksheet/bridge/UserForm/Grouped Save integration; no production workbook or patient data touched. Grouped Save remains disabled.


## 2026-12-02 — Approval codec PC GREEN; trust/persistence architecture proposal added

Operator PC focused verification: **95 passed in 1.26s**, actual pytest exit code 0, `SHARED_SLOT_APPROVAL_FINAL_TESTS=GREEN`, after safe sync. This verifies the current pure-Python approval ledger, recurring shared-slot validator/conflict tests, effective-schedule fingerprint and canonical event-history codec. Three focused files only; no full regression rerun.

Added source-only architecture proposal `Documentation/SHARED_SLOT_APPROVAL_TRUST_AND_PERSISTENCE_DESIGN_20261202.md`. It documents the current trust boundary (caller-supplied approver allowlist, plain SHA-256 chain), reviews existing workbook event-store and verifier-attestation patterns, and specifies candidate protected Windows identity + external durable store requirements, atomic append/recovery semantics and synthetic failure tests. No runtime identity or persistence adapter was implemented. The deployment choice remains unresolved: separate Windows accounts vs shared login, and single-PC vs multi-PC approval use.

Next step: obtain only those two deployment facts before selecting an identity/storage implementation. Until then, keep all current approval logic disconnected from Excel persistence and Grouped Save. No workbook/VBA/patient data changed; Grouped Save remains disabled.


## 2026-12-02 — Fail-closed approver trust contract CI GREEN; PC focused gate next

Added pure adapter contract `Python/rehab_core/shared_slot_approval_trust.py` and tests `Tests/test_shared_slot_approval_trust.py`. It models an immutable authenticated principal and provider-issued authorization decision bound to issuer, immutable subject ID and requested action; missing, malformed, mismatched, denied or unavailable trust fails closed. The default provider is deliberately unavailable. This is not a real identity adapter and is not connected to the approval ledger or workbook.

Exact-HEAD CI run `46975472193`, executable commit `d6e27db6f64734fe6a14960ed63b9a1a917390fe`: **4/4 SUCCESS**; full regression **3,339 passed / 31 warnings** on Windows and Ubuntu; both synthetic safety jobs **233 passed**. Documentation updates follow; latest branch tip must be read from GitHub before PC sync.

Next PC action: safely fast-forward to the latest branch tip using `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md` and run only `Tests/test_shared_slot_approval_trust.py`, preserving full output and actual exit code. The previous 95-pass ledger/codec tests are already verified and should not be repeated. Real OS identity acquisition, protected role registry, external key custody and durable storage remain unimplemented. No Excel/VBA/workbook/bridge/UserForm/Grouped Save integration. Grouped Save remains disabled.


## 2026-12-02 — Operator PC trust-contract verification GREEN

After collision-guarded safe fast-forward to `c51a3c87d10fb01f398562feffc79baf4bf5e91f`, operator ran only `Tests/test_shared_slot_approval_trust.py`: **14 passed in 0.71s**, actual exit code **0**, `SHARED_SLOT_TRUST_CONTRACT=GREEN`. This closes the focused PC verification gate for the fail-closed trust adapter contract. No need to repeat it absent a relevant code change.

The contract is not a real identity provider: no Windows SID acquisition, independently administered role registry, external IdP, key custody or persistence adapter exists. Default trust remains unavailable. The adapter is not connected to the approval ledger, workbook, VBA, bridge, UserForm or Grouped Save. Next safe work: specify and synthetically test a storage protocol for serialized atomic append, authenticated checkpoint/head, idempotent retry and crash recovery, without choosing a production backend before confirming separate-vs-shared Windows accounts and single-vs-multiple workstation deployment. No production workbook or patient data touched; Grouped Save remains disabled.


## 2026-12-02 — Backend-neutral approval append-store contract added; verification pending

Added `Python/rehab_core/shared_slot_approval_store_contract.py` and `Tests/test_shared_slot_approval_store_contract.py`. The protocol/reference model defines expected-head compare-and-append, sequence/head checkpoint, chained immutable records, unique event IDs, exact-payload idempotent retries, serialized writers, checkpoint-verification seam and uncertain-commit handling. Tests inject failure before insert, after staging, before head update, during rollback and after commit-before-response; they cover concurrency and corruption/recovery rejection.

This is an in-memory reference model, not durable persistence. No real database/filesystem adapter, production integrity-key custody, backup/restore, Windows identity provider, Excel/VBA/bridge/UserForm or Grouped Save integration exists. The new test suite is awaiting exact-head CI and operator-PC verification. Prior 95 ledger/codec tests and 14 trust-contract tests remain closed and should not be rerun absent relevant changes. Grouped Save remains disabled.


## 2026-12-02 — SQLite durable adapter prototype added; anti-rollback remains open

Added `Python/rehab_core/shared_slot_approval_sqlite_store.py` and `Tests/test_shared_slot_approval_sqlite_store.py`. Adapter uses SQLite WAL/FULL, BEGIN IMMEDIATE, expected sequence/head CAS, unique case-folded event IDs, hash-chained records, external checkpoint-provider interface, semantic readback before commit, rollback and uncertain-commit reconciliation. Tests cover close/reopen, concurrency, idempotency, tamper, truncation, key rotation and failures around commit.

**Not production-approved.** Current checkpoint provider is stateless: restoring a complete older valid database copy remains possible and is not detected. A separately protected monotonic anti-rollback anchor, production Windows key custody/ACLs, backup/restore and operational recovery are still required. Test HMAC is synthetic. No Excel/VBA/Grouped Save integration. New SQLite tests require fresh CI and operator-PC focused verification. Previous exact-head CI for commit `5da12bca273798a8e215e98b5d2ec5d318276c8d` passed 4/4 jobs; Windows and Ubuntu full suites each 3,367 passed; synthetic safety each 233 passed.


### Anti-rollback gap explicitly tested

Added a synthetic test that restores a complete older valid SQLite snapshot and demonstrates that the current stateless checkpoint provider cannot detect full-database rollback. This is a deliberately passing test documenting a production-blocking limitation. A protected monotonic anchor and crash-recovery protocol remain required. First SQLite CI exposed two classification issues, now corrected; rerun exact-head CI is pending.


## Anti-rollback architecture and integration blockers

New decision record: `Documentation/SHARED_SLOT_APPROVAL_ANTI_ROLLBACK_ARCHITECTURE_20261202.md`. It recommends evaluating a local Windows service as the authoritative approval writer, with remote service as stronger alternative. Before service composition, resolve schedule-fingerprint epoch transitions, persist historical issuer/subject/authentication/policy-version evidence, define encryption/ACL/backup/retention for patient identifiers, and semantically validate approval events before generic-store append. SQLite prototype remains non-production. Exact-head CI for code commit `114d628c729196c3b6dec0b7317e35d428320701` passed 4/4: 3,388 full-suite tests on Windows and Ubuntu; 233 synthetic safety tests on each OS. Documentation-only architecture follow-up is pending exact-head CI.


### Windows service feasibility preflight

Prepared read-only diagnostic `Python/tools/diagnose_shared_slot_service_prerequisites.py` with mocked tests in `Tests/test_diagnose_shared_slot_service_prerequisites.py`. At the next Windows-PC session run `python Python/tools/diagnose_shared_slot_service_prerequisites.py`. It performs no installation or modification and does not expose username, SID or local paths. Result informs whether local Windows service architecture is feasible; it does not itself approve or install the service.


## Latest verified checkpoint — 2026-12-02

Branch tip `8c8f85773b71debafadc3329e09b509aed74b832`, GitHub Actions run `46979394794`: **4/4 jobs SUCCESS**. Windows full regression 3,395 passed / 30 warnings; Ubuntu full regression 3,395 passed / 32 warnings; synthetic safety 233 passed on each OS. This includes the SQLite adapter prototype, explicit full-snapshot rollback limitation test, stricter SQLite schema/WAL/quick-check validation, and mocked read-only Windows service preflight. No operator-PC verification or production service integration has occurred. Next PC-only action is the read-only command `python Python/tools/diagnose_shared_slot_service_prerequisites.py`. Do not repeat the completed full CI suites without relevant code changes. Grouped Save remains disabled.


## Latest exact-head CI checkpoint — 2026-12-02

Commit `470c366da9403ca1a19e604e6ea5b6b875a7b41f`, run `46979777200`: **4/4 jobs SUCCESS**. Windows full regression including the native read-only Windows service preflight: 3,396 passed / 29 warnings. Ubuntu full regression: 3,395 passed / 1 Windows-only test skipped / 31 warnings. Synthetic safety: 233 passed on both OSes. The preflight was exercised on Windows CI but target-PC permissions are still unknown. Next PC-only step: run `python Python/tools/diagnose_shared_slot_service_prerequisites.py`. No service installed; no Excel/VBA integration; Grouped Save remains disabled.


### New design decision record

`Documentation/SHARED_SLOT_APPROVAL_EVENT_EPOCH_AND_PROVENANCE_20261202.md` specifies the unresolved schedule-fingerprint epoch lifecycle, historical issuer/subject/authentication/policy-version evidence, patient-payload encryption and safe legacy migration. Design only; no event schema or resolver behavior changed. Read this before implementing the trust/service coordinator.


## Current code checkpoint — 2026-12-02

Exact branch-tip commit `834bd0930d8125bdc8904984cd6110485b4dd85f`, GitHub Actions run `46980616723`: **4/4 jobs SUCCESS**. Windows full regression 3,397 passed / 29 warnings; Ubuntu full regression 3,396 passed / 1 Windows-only skip / 31 warnings; synthetic safety 233 passed on each OS. Includes SQLite metadata-row fail-closed validation and Windows-native read-only service preflight. Do not rerun full suites absent code changes. Next PC-only action: `python Python/tools/diagnose_shared_slot_service_prerequisites.py`. The preflight does not install or modify services. Production service, anti-rollback, epoch/provenance, patient-data encryption and event-domain composition remain open. No Excel/VBA integration; Grouped Save remains disabled.


## Operator-PC Windows service feasibility preflight — 2026-12-03

Operator executed `python Python/tools/diagnose_shared_slot_service_prerequisites.py` on the target Windows PC. Result: `PREFLIGHT_ONLY`, `read_only=true`, `is_windows=true`, `elevated_admin_token=false`, `service_create_access=false`, `program_data_available=true`, `service_control_executable_available=true`, `pywin32_service_module_available=true`, process exit code 0.

Interpretation: the diagnostic ran successfully, but the current process token cannot create a Windows service. This blocks installing the proposed local Windows service from the current non-elevated session. It does **not** show whether an administrator account/approved elevation is available, and it does not prove that all local-service approaches are impossible. Do not retry installation, change ACLs, install packages, or run elevated commands yet. The safe next decision is to establish whether the machine owner can provide approved administrator elevation for a reviewed installer. If not, revisit the trust architecture; do not silently replace the service with a user-writable process/database or weaken the threat model.

Other probes are positive: ProgramData exists, `sc.exe` is available, and pywin32 is importable. These do not grant service-creation rights. No service was installed or modified; no Excel/VBA/workbook/patient data was accessed. SQLite remains a prototype, Grouped Save remains disabled.


## Operator confirms administrator credentials available — 2026-12-03

Operator confirmed that an administrator account/password is available for a future approved Windows service installation. This resolves the availability question only; no elevation has been performed and no credentials were shared in chat. Continue to run ordinary diagnostics non-elevated. Do not request or transmit the password. When an installer has been reviewed and explicitly approved, elevation must occur locally through the Windows UAC / Run as administrator flow. Before preparing the installer/service composition, settle whether approvers use separate individual Windows accounts and whether approvals must work on one workstation or multiple workstations. The current service preflight remains valid: the current session is non-elevated and has no create-service access. No service installed; no ACL/key changes; SQLite remains prototype; Grouped Save disabled.


## Startup roles and workbook access requirements captured — 2026-12-03

Operator clarified that the target PC has a single Windows user (the operator) and specified seven application categories: 0 Superuser (operator, all sheets/actions); 1 Physiotherapists (edit only Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό πρόγραμμα); 2 Occupational therapists (only Εργοθεραπεία); 3 Speech therapists (only Λογοθεραπεία); 4 Psychologists (only Ψυχολογία); 5 Special PE instructor (only ΕΦΑ); 6 Observer (no edits, print-only). Non-Observer roles require four-digit PINs; Observer enters without PIN. Administrative Observer additionally needs access to a patient-progress sheet.

Full design and test requirements: `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`. Important security consequences: because staff share one Windows account, the app must identify individual staff with unique personal PINs; a shared profession PIN cannot attribute approvals. The administrative-progress sheet cannot be protected from passwordless Observers unless the administrator authenticates separately (dedicated PIN or separate Windows identity). Four-digit PINs are weak and require unique per-person enrollment, service-side salted slow hashing, throttling/lockout, session expiry and audit. All authorization must be enforced by the trusted service, not just hidden sheets/VBA. No implementation has started; no Excel/VBA/workbook data changed. Open decisions: unique PIN per staff member; separate administrator PIN; whether admin may print progress sheet; single-PC vs future multi-PC use. Grouped Save remains disabled.


### Clarified shared-PIN startup UX — 2026-12-03

Operator explicitly prefers **one shared four-digit PIN per specialty**, with the designated specialty lead responsible for controlling/distributing that PIN. Do not redesign this into one PIN per staff member unless the operator later changes the requirement. The UI should show seven category rows with a PIN box beside each PIN-protected category. Superuser has a separate private PIN. On the Observer row, an empty PIN + Enter opens ordinary Observer (read-only, print-only); entering the dedicated Administrator PIN in that same box + Enter opens Administrator Observer, which can view the patient-progress sheet. Administrator PIN is distinct from all specialty and Superuser PINs.

Security/audit consequence explicitly documented to operator: a shared specialty PIN authenticates the **role**, not the individual staff member. Audit must record the role/session and must not claim to identify which therapist typed it. Responsibility for the shared PIN is assigned to the specialty lead. Keep service-side verification, salted slow hashing, rate limiting/lockout, no plaintext PIN storage, expiry/lock, and fail-closed authorization. The admin-progress sheet remains isolated; whether Administrator Observer may print it is still open. Full requirements: `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`. Design only; no code or workbook changes.


### Printing permission clarified — 2026-12-03

Operator confirmed the rule: **everyone may print everything they are authorized to see**. Thus ordinary Observer may print its visible Observer content; Administrator Observer may view and print the patient-progress sheet; professional roles may print their permitted visible content; Superuser may print everything. Printing never expands viewing or editing rights. This is recorded in `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`. No code/workbook changes.


### IMPORTANT CORRECTION — visibility vs Master printing — 2026-12-03

Operator clarified that **everyone prints the common Master**. The earlier wording "everyone may print everything they can see" must not be used as the general print rule. Role differences concern what users may view and, especially, what they may write. Confirmed visibility: Superuser sees all sheets, including therapist statistics and patient statistics; Physiotherapists additionally see the therapy-replacement mechanism and Daily Therapist (daily therapist timetable); Administrator Observer sees the patient-progress sheets and the associated progress information/views needed for that function; all roles can print Master. The existing write-scope matrix remains unchanged. Ordinary Observer is passwordless and read-only. The visibility of OT, Speech, Psychology and Special PE beyond Master is not yet fully established; do not infer it from write scopes. Exact details: `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`.

**Cell locking/protection:** operator says detailed earlier instructions exist. Before implementing locked/unlocked cells or sheet protection, locate and review those original instructions and reconcile them against the actual workbook. Do not invent or simplify them. Operator will revisit this when implementation reaches that stage. No workbook/VBA change has been made.


### Specialty PIN change / forgotten-PIN recovery requirement — 2026-12-03

Operator requires a PIN-change workflow. Normal change: select the specialty and enter its current shared PIN, then enter and confirm the new four-digit PIN. Forgotten specialty PIN: allow the Superuser PIN to be entered in place of the old specialty PIN within this change/recovery workflow, then set and confirm a new PIN for that selected specialty. The Superuser PIN is a recovery override only in this workflow; it must not grant the specialty role or become a general login bypass. Scope: professional specialty roles 1–5. Superuser and Administrator PINs retain separate credential-change rules. Audit which specialty credential changed and whether old specialty PIN or Superuser recovery was used, without logging any PIN. Rate-limit recovery; invalidate active sessions using the old specialty PIN. PIN changes must not change permissions or existing approval/history records. Full design: `Documentation/DIOMIL_ROLE_BASED_ACCESS_AND_WORKBOOK_VISIBILITY_20261203.md`. Not implemented yet.


### Pure role-access policy contract added — 2026-12-03

Added `Python/rehab_core/application_access_policy.py` and `Tests/test_application_access_policy.py`. This is a pure, deny-by-default policy model only; it does not authenticate PINs, create sessions, install/use Windows Service, map logical scopes to actual workbook cells, protect sheets, or authorize any current Excel/VBA write. It encodes confirmed logical write scopes: Superuser all declared; Physio Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό; OT Εργοθεραπεία; Speech Λογοθεραπεία; Psychology Ψυχολογία; Special PE ΕΦΑ; Observer and Administrator Observer none. Read scope: everyone Master; Physio also therapy replacement and Daily Therapist; Administrator Observer also patient progress; Superuser all declared resources. OT/Speech/Psychology/Special PE visibility beyond Master remains explicitly unspecified and fails closed in this policy. Printing is Master-only for all roles. Exact workbook mapping and role enforcement remain open. The policy contract must pass exact-head CI before being called verified. It is not connected to any production flow.

Protection source recovery: reviewed `BACKLOG_FINAL_WORKSHEET_PROTECTION_2026-11-03.md` and `WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`. These contain the earlier detailed plan, 23-sheet audit, 18 unprotected/5 protected baseline, known sanctioned write paths, unresolved VBA ownership, and explicit rules not to blanket-protect sheets or alter frozen BF/production. Continue from that evidence; do not repeat the read-only BF audit or implement broad protection until workbook/module ownership and edit zones are resolved.

### Role access policy contract — exact-head CI GREEN — 2026-12-03

Pure deny-by-default role policy `Python/rehab_core/application_access_policy.py` and tests `Tests/test_application_access_policy.py` are verified at commit `944833a526a8890a5f9b40aaffc07177a85a6c74`, Actions run `47202409928`, 4/4 SUCCESS: Windows **3,415 passed / 30 warnings**; Ubuntu **3,414 passed / 1 skipped / 30 warnings**; synthetic safety **233 passed** on each OS. Policy encodes exact logical write scopes; confirmed read scopes; common Master print for all; unrestricted Superuser view/write; unknown/unspecified non-Superuser permissions fail closed. This is a pure policy contract only, not PIN authentication, Windows service, real workbook mapping, cell protection, or Excel/VBA integration. Do not repeat full suite absent relevant code change.

Historical protection audit was recovered: `BACKLOG_FINAL_WORKSHEET_PROTECTION_2026-11-03.md` and `WORKSHEET_PROTECTION_WRITE_PATH_MAP_2026-11-04.md`. These record the 23-sheet BF inventory (18 unprotected, 5 protected), sanctioned write paths, unresolved VBA ownership and strict no-blanket-protection rules. Continue from that map; no need to rerun frozen BF audit. Next source-only engineering should map actual workbook sheets, macros and form entry points to the logical role resources/scopes, while preserving all unresolved visibility as deny-by-default. Do not change workbook/VBA until the old protection map and exact source writers are reconciled.

### Manual replacement path transaction-gate hardening — CI pending — 2026-12-03

Source review found that automatic replacement was already guarded by `DailyInputJournalApplyEnabled()`, but manual replacement mutation entry points did not visibly share the same gate. Added fail-closed checks to `ConfirmReplacementOperatorChoice`, `PostponeReplacementOperatorTarget`, `UndoPreviousReplacementOperatorDecision`, and private `PersistValidatedOperatorReplacement` / `ApplyOperatorProjectionRefresh` before external work, writes, unprotect, projection application or save. Added focused regression tests in `Tests/test_replacement_operator_recovery.py` requiring those checks. This deliberately keeps manual persistent actions blocked while `DailyInputJournalApplyEnabled()` remains False. No replacement was enabled and no workbook was changed. Exact-head CI for commit `1b550d5b2610511310b911e51dbe8ee427781182`, run `47203024835`, is still running; do not claim GREEN until all 4 jobs complete.

Added source-derived access/surface map `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md`. It maps confirmed role read/write scopes to Master toolbar, Daily Therapist, Daily Input, replacement UI, hidden replacement facts and known report/statistics sheets, while marking unresolved visibility and source ownership. It also lists remaining role-enforcement gates. No Excel/VBA/workbook data touched.


### Manual replacement gate hardening — exact-head CI GREEN — 2026-12-03

Exact code/test commit `1b550d5b2610511310b911e51dbe8ee427781182`, Actions run `47203024835`: **4/4 SUCCESS**. Windows full regression **3,417 passed / 29 warnings**; Ubuntu **3,416 passed / 1 skipped / 31 warnings**; synthetic safety **233 passed** on both OSes. Manual replacement confirm/postpone/undo, private fact persistence and projection refresh now all require the same closed `DailyInputJournalApplyEnabled()` gate before writes/unprotect/save. This prevents manual UI paths from bypassing the transaction gate. It does not enable replacement: the switch remains False. No positive native Excel replacement transaction is claimed. No workbook changed.

See `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md` for current source-derived mapping and unresolved authorization work.


### Report navigation visibility conflict mapped — 2026-12-03

Further source review of `patient_history_report_vba.py` and `therapist_history_report_vba.py` found both report buttons are installed on `THERAPIST_DAILY`: `Στατιστικά ασθενών` opens `PATIENT_HISTORY_REPORT` (daily/weekly/monthly/overall + selected-patient chart); `Στατιστικά θεραπευτών` opens `THERAPIST_HISTORY_REPORT` (daily/weekly/monthly/yearly/overall and management summary/export). Operator requires Physiotherapists to see `THERAPIST_DAILY`, but only Superuser to see therapist statistics. Therefore hiding the whole THERAPIST_DAILY sheet is not acceptable; the report buttons and direct public report macros must be role-gated independently. The Administrator Observer's "patient progress sheets" may or may not mean `PATIENT_HISTORY_REPORT`; confirm exact mapping before granting. Superuser sees all. Administrator Observer's ability to print the patient-progress report remains unspecified; Master print for all is confirmed. Details in `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md`. No UI/VBA authorization has been implemented.


### Report sheet and direct-macro access registry — CI pending — 2026-12-03

Added `Python/rehab_core/workbook_access_surfaces.py` and `Tests/test_workbook_access_surfaces.py`. Exact known report sheets are mapped to logical read resources; patient and therapist statistics/management report macros are individually mapped, including direct public VBA entry points and export. The two statistics buttons sit together on `THERAPIST_DAILY`, so future enforcement must gate both buttons and every public macro while still allowing Physiotherapists to see Daily Therapist. `PATIENT_HISTORY_REPORT` is treated as patient statistics (Superuser only) pending confirmation whether it is also the Administrator Observer's patient-progress view; no assumption is made. Administrator Observer's abstract `PATIENT_PROGRESS` is not mapped yet. `DAILY_INPUT` and Registry Management are Superuser-only pending explicit visibility scope. This registry is static only; no VBA or workbook enforcement has been added. Exact-head CI run pending. Full detail: `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md`.


### Patient-program treatment/write-scope mapping added — CI pending — 2026-12-03

Added `Python/rehab_core/patient_program_write_scope_map.py` and `Tests/test_patient_program_write_scope_map.py`. It maps canonical PatientProgramTransaction treatment tokens to the exact operator write scopes and native Master columns: ΦΘ D/4, Ρομποτικό E/5, Πισίνα F/6, Ανακλινόμενο G/7, Εργο H/8, Λογο I/9, ΕΦΑ J/10, Ψυχ K/11; afternoon programme is separate L/12. The test cross-checks the native `TxMasterColumn` VBA source. This is not active authorization. Current patient-program form still has one shared treatment editor and grouped transaction remains unwired; before specialty access, each included treatment and clear must be independently authorized at UI and authoritative transaction boundary across PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and Master projection. Afternoon programme has a separate path. Full mapping in `Documentation/ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md`.


### Report/sheet registry + patient-program write-scope map — exact-head CI GREEN — 2026-12-03

Verified code commit `420cc4e7ef81713b1a466ee9a91c4f305f344b6e`, Actions run `47205944207`, **4/4 SUCCESS**: Windows full regression **3,438 passed / 29 warnings**; Ubuntu **3,437 passed / 1 skipped / 31 warnings**; synthetic safety **233 passed** on each OS. This includes `workbook_access_surfaces.py` and tests for report sheets/direct public macros, plus `patient_program_write_scope_map.py` and tests cross-checking treatment-to-Master-column mappings against native VBA. The completeness test caught two omitted public therapist report macros; both were added and retained in the test. The pure registries are not wired into authentication, VBA, service or Excel. No role enforcement is active. The newer write-entrypoint inventory is `Documentation/ROLE_ACCESS_WRITE_ENTRYPOINT_INVENTORY_20261203.md`; it lists clinical, registry, outpatient, daily-finalization, restore and replacement writers and gives fail-closed implementation order. Latest documentation commit is newer than the verified code commit and has its own CI queued/running.

### 2026-12-06 — THERAPIST_DAILY ledger-control native ownership GREEN (scoped)

Operator PC ran `Python/tools/diagnose_therapist_daily_ledger_controls_native.py`: `THERAPIST_DAILY_LEDGER_NATIVE=GREEN`, exit 0, `LEDGER_SOURCE_MATCH=YES`, `EMPTY_LEDGER_NOOP=YES`, `FOREIGN_CONTROLS_PRESERVED=YES`, `PROGRAM_CELLS_PRESERVED=YES`, `SAVE_CLOSE_REOPEN=YES`; no existing workbook opened and no Restore/Apply invoked. Synthetic evidence: `Excel/previews/DIOMIL_THERAPIST_LEDGER_ACCEPTANCE_20261206_174437_538`. It verifies the modern in-place ledger renderer's empty-ledger no-op, selective control refresh, foreign controls/OnAction and schedule sentinel preservation, plus Save/Close/ReadOnly-Reopen persistence. It does not identify the ledger schema/module in the current demo, prove the legacy A:S bridge path, verify five-sheet Restore copy ownership, or authorize operational Restore/Apply. Supporting D01.1 evidence only; D01.1 remains IN_PROGRESS and the tracker remains 8/72 accepted.

### 2026-12-06 — MASTER projection writer bounded to detected schema (PC verification pending)

Source review found the general `Win32ComMasterProjectionBackend` still used an A:P row clear and counted N:P when calculating the last row, despite the separate bulk Restore writer having been bounded to K/M. Updated `Python/rehab_excel/master_projection_writer.py`: `_last_value_row` now scans only columns 1..11 or 1..13 according to the detected MASTER schema; the writer clears only A:K or A:M; preview verification no longer requires out-of-schema N:P cells to be blank. Added focused regression coverage for both schemas and no A:P clear. Implementation commit `78aa276d47a9b4700a60c5f57d6581bbc163ff82`; test commit `967ac2678501e95f27937b6b33ec787bdc192d88`. **Awaiting operator PC focused tests and a synthetic native diagnostic.** No workbook opened or modified by this source-only change. D01.1 remains IN_PROGRESS; do not invoke Restore/Apply.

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


### 2026-12-13 — Five-adapter diagnostic harness sequencing fix; exact-head CI GREEN

The latest native attempt had stopped before adapter execution because the diagnostic instrumented the synthetic renderer before the transaction's actual production preflight. This was a test-harness sequencing defect, not evidence of a production renderer failure.

The harness now runs all five actual adapter preflights first, instruments only the disposable writable target VBA (never the read-only preview/source workbook), temporarily avoids only duplicate preflight calls while the transaction runs, and restores all original preflight methods in finally. The same ordering applies to the success path and all five injected post-commit rollback cases.

Commits: 7e61525b9e656029c38d1b99ff4a0fe87c52263f and 74a54e6910edd3b441ed34839010872f6c297da3.

Exact-head Actions run 49123967411 for 74a54e6910edd3b441ed34839010872f6c297da3: 4/4 SUCCESS.
- Windows regression: 3,767 passed, 28 warnings.
- Ubuntu regression: 3,766 passed, 1 skipped, 28 warnings.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

This is source/CI validation only. Native five-adapter Excel COM acceptance remains pending. Preserve every prior diagnostic output. Next PC step: inspect local branch/HEAD/status/diffs/untracked files, preserve all local artifacts, fast-forward only if safe, then run one new timestamped native diagnostic. Do not invoke production Restore/Apply; VBA Restore gate remains closed.


## 2026-12-13 — Latest Restore native harness status

A new harness sequencing defect was corrected: production adapter preflight must finish for all five adapters before synthetic renderer instrumentation. The current diagnostic does this, modifies only the disposable writable target VBA, leaves the read-only preview/source untouched, restores original preflight methods in finally, and applies the same sequence to the success path and five rollback injection cases.

Exact-head CI run 49123967411 for code/test head 74a54e6910edd3b441ed34839010872f6c297da3 is 4/4 SUCCESS: Windows full suite 3,767 passed; Ubuntu full suite 3,766 passed, 1 skipped; both platform synthetic safety suites 233 passed. Each full suite reported 28 warnings.

This does not constitute native Excel COM acceptance. Native five-adapter test remains pending; production Restore/Apply remains prohibited and the VBA Restore gate remains closed. Next PC step: use the guarded instructions in DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md. Inspect all local state and untracked files, preserve everything, fast-forward only if safe, and execute one fresh timestamped native diagnostic. Do not repeat previous isolated checks.


### 2026-12-13 — THERAPIST_DAILY native preflight failure

Latest PC run: Git sync GREEN; ledger source match YES, 820 lines, SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7. Native preflight stopped with `THERAPIST_DAILY owned ledger controls do not match active ledger rows`, before transaction execution. No basis yet to blame production adapter logic.

Added forensic failure output and contract coverage in commits ccde08c258f57e3420996ecf1bf6addf5e7b8f9a and a5ab40c9a92431cd693908b05255e319db24b908. The next failure output will report expected/actual owned control names, ledger row statuses/types/DisplayRows, and full control shape signatures. Keep the preflight strict; do not bypass it. Prior output folder remains preserved. Next PC step: safe sync, run focused contract tests, then one fresh native diagnostic. Native acceptance pending; production Restore gate closed.


### 2026-12-13 — Forensic diagnostic CI result

Actions run 49125223724 for test commit a5ab40c9a92431cd693908b05255e319db24b908 is 4/4 SUCCESS: Windows full suite 3,768 passed (30 warnings); Ubuntu full suite 3,767 passed, 1 skipped (28 warnings); Windows synthetic safety 233 passed; Ubuntu synthetic safety 233 passed. The added forensic reporting and contract test are CI-validated, but native Excel COM acceptance remains pending.

Remote branch HEAD is ca1784e3038123b29fa79702a27daa57e717395f. Next PC step: safe dynamic sync, focused contract pytest, one native diagnostic. On repeat of THERAPIST_DAILY owned-control mismatch, capture the complete THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC JSON output. Do not relax preflight or invoke production Restore/Apply.


## 2026-12-13 — Excel OnAction qualification fix

Candidate cause for the THERAPIST_DAILY owned-control mismatch: Excel may return workbook-qualified macro actions, but the production adapter compared raw OnAction against unqualified procedure names. Added normalization for ownership and expected row/bulk action comparisons in commit `68cdb3a280b0ba3e3f38ae958a4bd22f141d3854`; retained raw OnAction in snapshots and strict control identity/type/row checks. Added unit tests in `f43e73f12cdf0db68bf07bcc9f23332ceca9582e`.

Exact-head Actions run 49125823268 is 4/4 SUCCESS: Ubuntu 3,769 passed, 1 skipped; Windows 3,770 passed; synthetic safety 233 passed on each platform. Native Excel confirmation remains pending. Next PC step: guarded sync, focused tests, one fresh native diagnostic. Preserve old outputs and keep production Restore/Apply closed until native acceptance.


### Native COM error follow-up

Latest native run passed 30 focused tests and verified ledger source integrity (820 lines, SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7), then stopped with a generic Excel COM error (-2146827284). Preserve output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_171117_900`.

Added exact native stage and COM exception diagnostics (commit a23a77762aa4db1cc0f84d42da2fe0299abe848e), with contract test (commit a5a8102b728a99697b76fce28fb3d376693a3595). Next PC run: guarded sync, focused tests, one native diagnostic. Native acceptance pending; production Restore/Apply remains closed.


### 2026-12-13 — Success wrapper NameError correction

Native run at d64270eb3b9c0a12dd3c87ad14a0fd1da65e4926 passed 31 focused tests and progressed through fixture/preview creation and success workbook opening. It failed in diagnostic instrumentation because success wrapper referenced rollback-loop variable `failure_sheet`. Fixed in 6347cd47bccfdbb9fc25bb11d8c643c282fc974c and covered by test in 4dcc4a4b687f43fb7cb78b1abaf2d238373f6960. No production transaction/VBA change. Next PC action: safe sync, focused tests, one native run. Native acceptance pending; production Restore/Apply closed.


### Exact-head CI result, 2026-12-13

Commit `3cd088da2edc17dd160d1c789ef5c25796e16828` corrected the over-specific assertion in the diagnostic instrumentation contract test. Exact-head workflow run `49126750459`: 4/4 jobs SUCCESS. Windows full regression 3,772 passed; Ubuntu 3,771 passed, 1 skipped; Windows and Ubuntu synthetic safety 233 passed each. Native rerun can proceed after guarded PC sync and focused tests. Native acceptance pending; production Restore/Apply remains closed.


### 2026-12-13 — Per-adapter preflight tracing

Latest native output: `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_172836_329`. 32 focused tests passed, ledger exact match, fixture and preview creation and workbook opening succeeded; COM error -2146827284 occurred inside success adapter preflight. Added exact per-adapter tracing in c6e2af1b462b69d714c6262feda3733240ed0e0f and contract coverage in 171b97a41f48864b2636c93642896d97d7940498. Await exact-head CI before next PC run. Preserve prior outputs; production Restore/Apply remains closed.


### 2026-12-13 — Per-adapter preflight CI completed

Workflow run 49128038702: 4/4 success. Windows full suite 3,773 passed; Ubuntu full suite 3,772 passed, 1 skipped; Windows and Ubuntu synthetic safety 233 passed each. Native Excel test remains pending. Next: guarded PC sync, focused tests, one native run to identify the failing adapter. Production Restore/Apply stays closed.


### DAILY_STATISTICS native preflight tracing CI result

Exact HEAD `b2bd4ae0b5ca7665ac0020561f229f3e3ba4369c`, workflow `49128679881`: 4/4 green. Windows regression 3,774 passed; Ubuntu 3,773 passed, 1 skipped; synthetic safety 233 each platform. Next PC run should collect `NATIVE_PREFLIGHT_FAILURE_OPERATION` within DAILY_STATISTICS. Native acceptance pending; production Restore/Apply closed.


### 2026-12-13 — Title merge granular tracing CI result

Exact HEAD `47d878a0950ec00b9a8f0880da78966abd71cb0e`, Actions run `49129671690`: 4/4 green. Windows regression 3,775 passed; Ubuntu 3,774 passed, 1 skipped; synthetic safety 233 each platform. Static helper API compatibility restored with optional callback. Next PC run: guarded sync, focused tests, native diagnostic for exact DAILY_STATISTICS title merge operation. Native acceptance pending; production Restore/Apply closed.


### DAILY_STATISTICS MergeArea fix, 2026-12-13

Native failure isolated to requesting MergeArea from multi-cell `A1:C1`. Fixed to resolve from `A1` while asserting the merged area is exactly `A1:C1`. Exact-head CI run `49130727512` for commit `9c5cfe64c1f27f4d647903ef11ac529016b6b4f3`: 4/4 success (Windows 3,775 passed; Ubuntu 3,774 passed, 1 skipped; synthetic safety 233 each OS). Next PC action: guarded sync, focused tests, one native rerun. Production Restore/Apply closed.


### 2026-12-13 — Reopen mismatch diagnostic CI result

All five adapters passed preflight in the latest native run. Reopen check then found immutable DAILY_REPLACEMENT_FACTS A:I mismatch. Detailed per-cell diagnostics added and tested. Exact HEAD `f73f69942bea44a7ba5c28b3d4439bf1561fb433`, run `49131537907`: 4/4 green (Windows 3,776 passed; Ubuntu 3,775 passed, 1 skipped; synthetic safety 233 each OS). Next PC action: guarded sync, focused tests, native rerun to identify exact differing cell. Production Restore/Apply closed.


### Excel-native date/time fixture and format check — 2026-12-13

Prior native mismatch at facts F2/G2 was because synthetic fixture expected date/time strings, but Excel correctly reopened numeric Value2 serials `46369.0` and `0.375`. Established rule reaffirmed: Value2 numeric serials; NumberFormat controls display; Text is display-only; IsDate is unreliable for numeric time serials. Updated synthetic fixture only; added reopen NumberFormat assertions and Text in mismatch diagnostics. No production adapter behavior changed.

Exact HEAD `0115ddd240a6ea3690f55238d82aee8a7c73257d`, Actions run `49132616499`: 4/4 green (Windows 3,778 passed; Ubuntu 3,777 passed, 1 skipped; synthetic safety 233 each OS). Next PC action: guarded sync, focused tests, native rerun. Production Restore/Apply closed.


### Ledger A:I mismatch after reopen — 2026-12-13

Native rerun at `5119f3c2894978ce1adc99ac4151d8af48c674b5`: 38 focused tests passed; five adapter preflights and transaction completed; read-only reopen failed immutable `DAILY_CHANGE_LEDGER` A:I comparison. Preserve output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_181537_524`. Exact differing field not yet identified.

Diagnostic now reports exact cell/header, expected/actual values and types, NumberFormat, Text and Formula. Contract test added. Exact HEAD `3e514aee437c3023869d50b21540790943de17a7`, CI 4/4 green (Windows 3,779; Ubuntu 3,778 + 1 skipped; synthetic safety 233 each). Next: sync on PC, focused tests, rerun native diagnostic and inspect detailed mismatch. Production Restore/Apply remains closed.


### DAILY_CHANGE_LEDGER Date fixture correction — 2026-12-13

Native diagnostic isolated mismatch to B2 Date: Excel Value2 correctly reopened numeric serial `46369.0`; fixture expected string. The Greek date NumberFormat existed, but B column was too narrow (`########`). Synthetic fixture updated to Excel serial, date NumberFormat and width 14.0, with post-reopen checks and regression contract test. No production adapter behavior changed.

Exact HEAD `f7004024a6984ce179ac5939b98e4e5f5d4308da`, Actions run `49133722401`: 4/4 green (Windows 3,780 passed; Ubuntu 3,779 passed, 1 skipped; synthetic safety 233 each OS). Next PC action: guarded sync, focused tests, native rerun. Production Restore/Apply closed.


### DisplayRow diagnostic correction — 2026-12-13

Native failure after 40 focused tests and all five adapter preflights/transaction was caused by a diagnostic expecting ledger column L DisplayRow to remain 17. The VBA renderer rewrites this renderer-owned field to the actual patient-panel row. Diagnostic now checks positive numeric pointer, confirms it points to the synthetic patient, and validates panel content at dynamically derived rows. No production adapter change or weakened immutable check.

Exact HEAD `bf857e12e7924f2f5dd2ac0039ca50f398b7f9d2`; Actions run `49135288442`, 4/4 success: Windows regression 3,781 passed; Ubuntu 3,780 passed, 1 skipped; synthetic safety 233 per OS. Next PC: guarded sync, focused tests, native rerun in new output directory. Production Restore/Apply closed.


## DIOMIL checkpoint — 2026-12-13 latest native Restore result

Latest branch update after the previous PC test: native diagnostic and regression contract were corrected for the renderer's established reason localization. The fixture ledger reason is `temporary replacement`; production `GreekLedgerReason` correctly renders it as `Απουσία θεραπευτή`. The previous post-reopen failure was a diagnostic expected-value error, not a production adapter/VBA defect. Five adapter preflights and the success transaction had completed before the mismatch.

Diagnostic commit: `846d31f6a30435ab3fadf34279e84096b992ee9c`.
Regression test commit: `0ff54c42cfd89a911887175e18e55c4407495318`.
Checkpoint documentation commit: see current branch HEAD.

Next PC step: safe preservation-first fast-forward, focused tests, then one new native five-adapter run. Exact detailed instructions and safety constraints are in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`. The latest code/test commits have not yet been confirmed CI-GREEN. Native acceptance remains pending; production Restore/Apply remains closed.


Follow-up test hardening: commit `312fbeaee8b2b10614d0bf625165a1a5125d40a0` now also asserts the effective in-session VBA source contains the exact `temporary replacement` to `Απουσία θεραπευτή` mapping. CI confirmation for this follow-up commit is pending.


## Latest native Restore diagnostic checkpoint — 2026-12-13

The latest PC run passed 42 focused tests, all five adapter preflights, and the five-adapter success transaction, then stopped at read-only reopen of DAILY_STATISTICS. Read-only inspection of all four generated XLSM files showed the expected values: baseline target C4:C13=1, preview C4:C13=2, SUCCESS_TARGET C4:C13=2, with formula and data-only reads agreeing.

The diagnostic had string-coerced Excel COM numeric values before comparison, potentially rejecting numeric 2.0 versus expected 2. It now uses strict non-boolean int/float numeric equality and emits exact cell/type/format diagnostics. A behavioral regression test covers int/float equivalence and rejects booleans, strings, and unequal values.

Code commit: `2247eca2f2dd25ae8983e52f7ca98e0bb5ef5b06`.
Regression test commit: `45441bea3a40b754bd3c81b96d40fb5fcd9ec907`.
Detailed record: `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`.

Wait for CI confirmation on code/test commits, then next PC action is preservation-first fast-forward and focused tests, followed by one new native run in a new timestamped folder. Do not delete/reuse previous synthetic outputs, open existing workbooks, or invoke production Restore/Apply. Native acceptance remains pending; production gate remains closed.


## Latest native Restore checkpoint — bulk control row diagnosis (2026-12-13)

The latest PC run passed 43 focused tests, five adapter preflights, the five-adapter success transaction, and read-only reopen up to the bulk Restore control position check. Inspection of preserved SUCCESS_TARGET confirmed the bulk controls are correctly present at A25 and D25 with the expected actions. The restored success workbook correctly has no active row-specific Restore/Select controls; foreign controls remain.

Root cause: native diagnostic hardcoded bulk controls to row 19, while the production adapter positions them at `max(display_rows) + 2`. The reopened fixture's renderer-owned DisplayRow is 23, so the correct bulk row is 25. This is a stale diagnostic assertion, not a production renderer defect.

Fixed native assertion to derive `display_row + 2` and report expected/actual/address; added a regression test tied to the production adapter rule.

Code: `0ffc152405cc5296dd751e8cd39c246a99525c1c`.
Regression test: `9420e6513fc8cd408df621d403f5fb487d487874`.
Detailed record: `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`.

Wait for CI, then preservation-first fast-forward, focused tests, and one fresh native run in a new timestamped output directory. Never delete or reuse existing outputs. Production Restore/Apply remains closed.


### CI confirmation — dynamic bulk Restore control row

GitHub Actions run `49138799862` for `fb264fdd2f3a60e0b5170041e45436165bc5225d` is GREEN, all four jobs:
- Ubuntu full regression: 3,783 passed, 1 skipped.
- Windows full regression: 3,784 passed.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.

Next PC step: safe fast-forward to the branch HEAD, focused native-contract and adapter tests, then one native run in a new timestamped output folder. Preserve all existing outputs. Native acceptance remains pending; production Restore/Apply remains closed.


## Latest native Restore checkpoint — rollback fixture macro security

PC run passed 44 focused tests, all five success-path adapter preflights, successful transaction, and read-only success reopen. First rollback pair stopped because DailyChangeLedgerSchemaVersion could not be read. The diagnostic had left Excel AutomationSecurity=3 after read-only reopen and failed to restore it before opening synthetic rollback fixtures. The ledger preflight reads this marker by executing embedded VBA. This is a native diagnostic setup defect, not production schema or adapter failure.

Fixed by restoring AutomationSecurity=1 immediately before the synthetic rollback loop. Added regression test for the ordering. Code `fe9dec211b129c5bb7d6cc235f45e6713c185b92`; test `cbe9c52d85dda910751241b7787d3844b776f062`. Wait for Windows/Ubuntu CI before next PC run. Preserve all synthetic outputs; production Restore/Apply remains closed.


### CI GREEN — rollback fixture macro-security correction

GitHub Actions run `49139429851` completed all four jobs successfully:
- Windows full regression: 3,785 passed.
- Ubuntu full regression: 3,784 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

The correction restoring Excel `AutomationSecurity=1` before synthetic rollback fixtures, plus its regression guard, is green on both OSes.

Next PC step: fast-forward to the latest branch HEAD; rerun focused native-contract/adapter tests; then run the native five-adapter diagnostic once in a fresh timestamped output folder. Preserve every existing output. Production Restore/Apply remains closed until native acceptance is complete.


## Latest native Restore checkpoint — first rollback snapshot verification

PC run passed 45 focused tests, all five success-path preflights, five-adapter commit and read-only reopen. First injected failure after DAILY_REPLACEMENT_FACTS commit triggered rollback, but verification did NOT pass: THERAPIST_DAILY B2, MASTER_SCHEDULE A1, DAILY_STATISTICS A1 snapshot mismatches. Output preserved: `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_235113_762`.

The three checks share TherapistDailyRestoreAdapter._cell_matches. Snapshot stores both Font.Color and Font.ColorIndex; restore writes resolved Font.Color, and Excel may normalize the redundant palette index. Narrow comparator correction now ignores palette-index drift only when resolved Font.Color remains equal; changed RGB remains a failure. Regression test added. Code commits: `9fef86a0dcc819f4e665265741a37ac465ff7038`, `411dd7796ceb7874c3df5b0d648e49787c34d68d`, import correction `0a15e9bfb0d6f0c0cdbee7f096cf67eed7ef8827`.

CI run 49168969804 is in progress. Wait for all four jobs before another PC native run. If it still fails, add field-level mismatch diagnostics before further behavioral changes. Preserve all outputs. Production Restore/Apply remains closed.


## Confirmed rollback issue — Excel Interior.Pattern

Read-only inspection of preserved output pair `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_235113_762` confirmed the three reported cells (THERAPIST_DAILY!B2, MASTER_SCHEDULE!A1, DAILY_STATISTICS!A1) match in value/formula, number format, alignment, protection, font, and colors. The sole difference: baseline `Interior.Pattern=-4142` (xlNone/no fill), rollback `Interior.Pattern=1` (xlSolid).

Cause: shared _restore_cell assigned Interior.Pattern before Interior.Color and PatternColor; Excel changed no-fill to solid during subsequent color writes. Corrected order: colors first, Pattern last. Regression test asserts COM write order. Commits: `ebce57f129345b201bc0a8535a30e3019af6a735` code; `4b54c41c0c45c00e5b3f61dbe54efa48bd38604f` test.

Workflow lookup currently returned no runs for these commits, so CI is not confirmed yet. Do not run native acceptance until CI green. Then use focused tests and targeted native rollback verification, avoiding an unnecessary broad rerun. Preserve outputs; production Restore/Apply remains closed.


### CI GREEN — Excel Interior.Pattern rollback fix

GitHub Actions run `49169462543` passed all four jobs:
- Windows full regression: 3,787 passed.
- Ubuntu full regression: 3,786 passed, 1 skipped.
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.

Current branch source confirms _restore_cell writes Interior.Color, then Interior.PatternColor, then Interior.Pattern last. The regression test asserting this COM property order is present.

Next PC step: fast-forward to current branch HEAD, run focused adapter tests, then one native five-adapter diagnostic in a fresh timestamped output folder. Confirm rollback no longer changes Interior.Pattern from -4142 to 1 in the three previously affected cells. If first rollback succeeds, allow remaining rollback cases to run. Preserve all outputs; production Restore/Apply remains closed.


## Confirmed second rollback issue — Excel border LineStyle

Read-only inspection of preserved output `DIOMIL_RESTORE_PATTERN_FIX_NATIVE_20261214_000608_266` confirmed the remaining mismatch. In THERAPIST_DAILY!B2 and MASTER_SCHEDULE!A1, border edges 7/8/9/10 changed from LineStyle=-4142 (xlLineStyleNone) to 1 (xlContinuous). DAILY_STATISTICS!A1 edges 7/8/9 changed similarly; edge 10 remained -4142. Border Weight and Color matched. Interior.Pattern now matches at -4142 in baseline and rollback.

Cause: shared _restore_cell assigned Border.LineStyle before Weight and Color; Excel changed no-line borders to continuous after later writes. Corrected order to Weight, Color, LineStyle last for each edge. Added regression test asserting order across all four edges.

Commits: `45c171ea2c8f249e3ce78678464f23fee553722a` code; `66852d558d47f0959e22ca2b6b7efa9cfcaa3098` test. CI for this fix is not yet confirmed. Wait for green CI before next native run. Then focused tests plus one native acceptance execution. Preserve all outputs; production Restore/Apply remains closed.


## Third native rollback checkpoint — THERAPIST_DAILY panel snapshot mismatch

Preserved output: `Excel/previews/DIOMIL_RESTORE_BORDER_FIX_NATIVE_20261214_002902_332`.

Synthetic template/ledger integrity passed (820 lines, SHA-256 match). Five-adapter success transaction, read-only reopen, and all five preflights passed. First injected rollback reached verification. Previous Interior.Pattern and border LineStyle cell mismatches no longer appeared. Rollback still refused acceptance due to `THERAPIST_DAILY panel cells rollback mismatch`.

The failing comparison is the full A:G panel `CellVisualSnapshot` tuple, which includes cell content/formula, formats, alignment, protection, font, interior, four borders and per-character fonts. Current error does not identify the differing cell/field. Do not weaken or guess. Next action: read-only, macros-disabled comparison of `FICTIONAL_RESTORE_TEMPLATE.xlsm` vs `ROLLBACK_DAILY_REPLACEMENT_FACTS_TARGET.xlsm` in the preserved output folder; locate panel title, derive end from max ledger DisplayRow + 2, and report exact per-cell/per-field differences. No native rerun until cause is established. Preserve all outputs; production Restore/Apply remains closed.


## Latest rollback checkpoint — 29 THERAPIST_DAILY panel FontColorIndex differences

Read-only comparison of `DIOMIL_RESTORE_BORDER_FIX_NATIVE_20261214_002902_332` baseline versus `ROLLBACK_DAILY_REPLACEMENT_FACTS_TARGET.xlsm` showed identical panel bounds (rows 21–25) and 29 field differences, exclusively FontColorIndex 1 vs -4105. Values, actual Font.Color, borders, interior and character-font properties matched.

The panel verification previously compared raw CellVisualSnapshot tuples, unlike the already-safe patch-cell comparison which normalizes a palette index only when resolved Font.Color matches. Shared the strict `_snapshots_match` rule and applied it per panel cell, with exact cell coordinate reporting. Any real visual or content mismatch remains a hard failure. Behavioral regression added.

Code commit `e1331370529d8dbe439d2031e6ad80067fc40516`; test `cbac2ad6dbee38ab9df8b6c4af7927afe9accfd4`. Check CI before next native test. Rollback acceptance still pending. Preserve all outputs, do not enable production Restore/Apply.


## Latest 2026-12-14 checkpoint — First rollback verified, reopened control-row diagnostic fixed

Native output `Excel/previews/DIOMIL_RESTORE_PANEL_FIX_NATIVE_20261214_231759_723` preserved. Focused Python tests 49 passed. Five-adapter success transaction and reopen passed. First injected rollback `ROLLBACK_DAILY_REPLACEMENT_FACTS` now passed in-transaction rollback verification for the first time, but the read-only reopened target failed `Reopened THERAPIST_DAILY row Restore control position mismatch`.

Audited `Python/tools/diagnose_daily_restore_production_adapters_native.py`: row Restore and checkbox control assertions used stale hardcoded row 17 despite dynamic ledger DisplayRow and correctly dynamic bulk button checks. Changed both assertions to compare TopLeftCell.Row to `display_row`, reporting expected/actual row and control address on failure. Commits `2654afb90e3415202b30dae65f6818f12090a098` code; `368423fb9057e54b8524ebdf1830171419a26de8` test.

Next: confirm CI for this change, then run focused unit tests and the five-adapter native synthetic diagnostic once. The first rollback read-only reopen and remaining four rollbacks remain unaccepted; do not claim full native green. Preserve all outputs, real patient data never opened, production Restore/Apply stays closed.


## AUTHORITATIVE NEW CHECKPOINT — 2026-12-14 five-adapter synthetic native acceptance COMPLETE

Operator PC run `DIOMIL_RESTORE_ROW_CONTROL_NATIVE_20261214_232358_368` reported `GIT_SYNC=GREEN`, `NATIVE_EXIT_CODE=0`, `DAILY_RESTORE_PRODUCTION_ADAPTERS_NATIVE=GREEN`, `SUCCESS_CASE=YES`, and **all five independently fault-injected rollback cases GREEN**: DAILY_REPLACEMENT_FACTS, DAILY_CHANGE_LEDGER, THERAPIST_DAILY, MASTER_SCHEDULE, DAILY_STATISTICS. Each was saved and verified upon read-only reopen. Ledger source 820 lines, SHA-256 match. Preview workbooks unchanged; only synthetic fixtures used; production Restore/Apply not invoked; VBA Restore gate remains closed.

**This synthetic native gate is now CLOSED AS PASSED. Do not rerun it to reconfirm.** This does not imply operational demo, clinical real-data acceptance, Grouped Save or production Restore/Apply is ready. Shift effort toward finishing the end-to-end demo and its outstanding separate acceptance blockers. More detailed evidence in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`. Preserve all native output folders and private/frozen XLSM.


## Latest 2026-12-14 demo blocker — private V5 ledger module mismatch

Operator's macro-disabled/read-only identity diagnostic on private `DIOMIL_H10_CLEAN_SHELL_V5.xlsm`: modern A:L headers YES, `modDailyChangeLedger` present, but code mismatch (459 logical lines vs 577 pre-transform template expected; first divergence line 10, schema marker function absent from expected position). Exit 3; saved NO, macros executed NO, private V5 unchanged. V5 cannot be treated as approved demo shell based on headers.

Source audit also identified comparator drift: actual canonical `install_daily_change_ledger` installs transformed `build_in_session_modern_ledger_vba(VBA_CODE)`, not raw `VBA_CODE`. Updated read-only diagnostic to compare exact installed payload; added regression (`69472406044133ee76ef80f0ce982498735fbada`, `1ba55dd9bf948947e532a3df15b685cbe9805770`). CI of this change pending confirmation. Do not rerun mismatch test on untouched V5 merely for confirmation. Instead design/validate a new disposable private candidate with strict source hash/ledger headers/installer version preflight, install reviewed module into new file only, Save/Close/Reopen and identity-verify; do not modify V5 or import real patient data yet. Restore synthetic five-adapter gate remains accepted; production Restore/Apply closed. Full notes in `Documentation/DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md`.


## Latest 2026-12-14 demo integration task — V5 daily-input VBA patchability gate

Private V5 ledger module mismatch established read-only; real canonical installer payload comparator corrected and CI GREEN. Source audit confirms canonical modern A:L installer also patches `modDailyInputAction` at four exact source anchors. No evidence yet that private V5 contains those anchors. Prepared `Python/tools/diagnose_h10_v5_daily_input_ledger_patch_readonly.py` and focused tests, source commits `ac76ac59`/`55d68063`, test `81649d91`. This is a separate, read-only, macro-disabled preflight that checks the V5's `modDailyInputAction` against `patch_daily_input_for_ledger` only IN MEMORY and prints only bounded status. Do not construct/modify private V5 until this dependency passes; production Restore/Apply stays closed, accepted five-adapter synthetic gate remains GREEN. Check current CI before requesting PC execution. No new shell created.


## Latest 2026-12-14 V5 DailyInput patchability — MISMATCH (read-only, private unchanged)

Operator PC reported GREEN git sync, modern A:L headers present, modDailyInputAction present, but `DAILY_INPUT_PATCH_MARKERS_COMPATIBLE=NO`, `DAILY_INPUT_PATCH_WOULD_CHANGE_MODULE=NO`, `H10_V5_DAILY_INPUT_PATCH_PREFLIGHT=MISMATCH`, exit 3. ReadOnly YES, macros disabled YES, workbook saved NO, macros executed NO. No installation was attempted.

The production installer requires exact old preflight/apply/rollback/refresh anchors, but current result does not identify which anchors differ. Enhanced the *same* read-only diagnostic to print five source-free classified anchor states (OLD/PATCHED/BOTH/ABSENT) by deriving exact marker strings from the canonical patcher. Code `d40e3aa2f2e3cd384233c7a730b9749a86763671`, tests `4e5e45aeadbd8966df4f1bbe52a54d37143278b7`; check CI first. Do not patch V5, create a new private candidate, or rerun native Restore. After CI green, one targeted read-only V5 classification is permitted to identify the actual incompatible stage. Private shell identity remains NOT APPROVED. See `Documentation/DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md`.


## V5 marker classifier CRLF correction — 2026-12-14

Read-only PC classifier output returned all five marker stages ABSENT, with full production patchability NO, exact modern A:L headers YES and private workbook unchanged. Source review then found the classifier alone was wrongly normalizing literal escaped backslash sequences instead of actual CRLF/CR. **Its all-ABSENT conclusions are unreliable until corrected diagnostic rerun.** Production installer patcher independently normalizes real CRLF correctly and its incompatibility result remains valid. Classifier fix `bb5b45220b506569f9f5422db18c7203eef39289`; regression tests `d8d97920e11683cee09d527764eb5c375c6d4b9d`. Verify CI first, then one read-only/private V5 scan, do NOT install/overwrite modules or rerun accepted five-adapter rollback gates. Keep V5 as an unapproved private shell candidate.


## AUTHORITATIVE 2026-12-14 V5 DAILY_INPUT compatibility conclusion — ALREADY PATCHED

After fixing real CRLF normalization, the operator ran the read-only, macro-disabled V5 classifier: `GIT_SYNC=GREEN`; modern A:L headers YES; `modDailyInputAction` present; all FIVE marker stages `PATCHED` (PREFLIGHT, APPLY, ROLLBACK_FILTER, ROLLBACK_RECOVERY, REFRESH). The installer remains `MISMATCH` exit 3 because its `patch_daily_input_for_ledger` is a first-time transformation expecting OLD snippets, not because integration snippets are missing. Private V5 unchanged, no macro run, no save.

Do not rerun this diagnostic or patch the daily-input module. Keep `modDailyInputAction` unchanged. The separate `modDailyChangeLedger` in V5 remains older/different from the canonical modern in-session installer payload. The next practical integration task is a strictly guarded **NEW private candidate** update path to install only the intended ledger VBA in the disposable copy, preserve the already-patched daily-input module and all other original VBA, and independently verify source identity/readback and runtime boundaries. Not yet operationally authorized; do not invoke existing installer blindly on V5. Real-data demo and privacy acceptance remain pending, Restore production gate closed. See latest `Documentation/DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md`.


## Latest 2026-12-14 implementation — new private V5 ledger-only candidate builder prepared

Operator V5 `modDailyInputAction` read-only evidence: all five exact integration anchors PATCHED. The first-time installer must not re-patch it. Prepared `Python/tools/build_h10_v5_ledger_private_candidate.py` (code commit `be1e1bde712200f2aff00c98ef0595a0382812d0`, tests `72206aa5e9c3792fade3bcfb31af89dd9ff0f8b0`). New tool only accepts verified SHA-pinned V5 in DIOMIL_PRIVATE and a new exclusive sibling output, passes existing clean-shell preflight, enforces exact old ledger hash and five pre-patched anchor signatures, opens source read-only/macros disabled, snapshots all VBA components, replaces only ledger module in disposable output, saves/read-only-reopens new output and verifies all other modules unchanged. Source SHA verified again, failures preserve created output, no Restore/Apply/macro execution. Tool NOT RUN; no new candidate and no operator approval yet. CI pending. Do not ask for accepted Restore native rerun. Next: verify CI, review limits, then guarded fresh private build only on PC. Do not modify V5 in place.


## Latest 2026-12-14 private candidate builder CI and safety enhancement

New ledger-only private-copy builder already prepared (see `Python/tools/build_h10_v5_ledger_private_candidate.py`): source SHA and old ledger module pinned; existing five patched DailyInput anchors required; new `DIOMIL_PRIVATE` sibling `.xlsm` created exclusively; source read-only/macros disabled; all non-ledger VBA source hashes preserved; target ledger replaced then saved/reopened read-only and compared exactly. Initial CI `49402431907` four jobs passed (Win 3,807 / Ubuntu 3,806+1 skipped, synthetic safety both 233). Safety hardening `2c7872ac` + tests `2aa2bd35` additionally checks post-save output is still a clean empty shell and accounts for partially created outputs. Check final CI before operator execution. New tool not yet used; no private candidate built. Preserve V5 and previous frozen outputs. No clinical or operational Restore acceptance.


## FINAL 2026-12-14 source CI GREEN — guarded new private V5 ledger-only candidate builder

GitHub Actions `49402808992` passed 4/4 after safety hardening: Windows 3,807 passed; Ubuntu 3,806 passed, 1 skipped; safety suites 233 passed each OS. Code `Python/tools/build_h10_v5_ledger_private_candidate.py` requires existing clean SHA-pinned V5 source in `DIOMIL_PRIVATE` plus a brand-new exclusive sibling XLSM output. Source opens read-only, macros forced disabled; already-patched modDailyInputAction and all other VBA components preserved; old ledger module hash strictly pinned; only modDailyChangeLedger updated in the NEW output to the reviewed modern in-session code; new output saved and re-opened read-only with exact component readback and empty-shell revalidation. Source SHA verified unchanged. Any failure is SAFETY STOP; preserve generated private output, no auto retry. This is CODE/CI GREEN only, no PC native builder execution yet, no candidate created, no operational demo/clinical privacy acceptance. Native five-adapter synthetic Restore was previously GREEN and must not be rerun. Detailed prerequisite and evidence `Documentation/DIOMIL_H10_PRIVATE_SHELL_V5_CHECKPOINT_20261209.md`.


## Latest 2026-12-15 00:03 private candidate builder SAFETY_STOP, preserved

Operator synced git GREEN, ran the SHA-pinned ledger-only candidate builder once; result `V5_LEDGER_NEW_PRIVATE_CANDIDATE=SAFETY_STOP`, `ERROR_CLASS=RuntimeError`, `PRESERVE_CREATED_OUTPUT=YES`, `PRIVATE_CANDIDATE_BUILD_EXIT_CODE=2`. Original V5 stays untouched. Private candidate artifact preserved at `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_000305_116.xlsm`. Created output does NOT prove module edit or save; no stage was emitted by builder. Do not rerun or overwrite candidate.

Added `Python/tools/inspect_h10_v5_failed_ledger_candidate_readonly.py`, code commit `507e90f5a63c8aee2bdf8f3877e298bb5cf5e8a7`, tests `ef5411eacdb20fbdbf72b407fa6a4c9dc6e182cd`, CI pending. This uses read-only macro-disabled native Excel on the **existing** V5 and failed output only, reports whether candidate is clean and its VBA snapshot identities, new versus old ledger source and unchanged non-ledger modules, no Save, no logging private VBA/values. Verify CI, run only forensic check, then decide specific blocker based on actual evidence. Never reopen/enable macros, delete or rebuild output and do not rerun five-adapter Restore tests. No operational acceptance.


## 2026-12-15 00:06 — Preserved failed candidate read-only forensic source CI 4/4 GREEN

Code `Python/tools/inspect_h10_v5_failed_ledger_candidate_readonly.py` and tests `Tests/test_inspect_h10_v5_failed_ledger_candidate_readonly.py` are now CI green: GitHub Actions `49404414122` for `ef5411eacdb20fbdbf72b407fa6a4c9dc6e182cd`, Windows full 3,813 passed, Ubuntu full 3,812 passed + 1 skipped, synthetic safety 233 passed on both. This is code/test validation ONLY. The private file `DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_000305_116.xlsm` remains preserved after builder RuntimeError; do not rebuild or overwrite. Next PC operator action is ONLY a single macro-disabled/read-only native forensic of existing private V5 and preserved failed candidate, with source hash pinned to `dbe6faafc87548502afa58a0d095b419f7a209f3c1e69e75d66ed04921eef958`. Diagnostic prints independent candidate clean-shell, header, component, original/new ledger SHA-equality flags and non-ledger preservation. No new workbook, no writes, no Restore or Apply. Evaluate that evidence before deciding next candidate remediation.


## Latest 2026-12-15 preserved private candidate forensic MISMATCH

Native read-only forensic `DIOMIL_H10_LEDGER_PRIVATE_CANDIDATE_20261215_000305_116.xlsm` completed: original V5 hash unchanged, candidate clean empty shell YES, modern A:L headers YES, all VBA identities and non-ledger VBA hashes unchanged YES. Candidate ledger module is standard type but matches neither original ledger nor expected modern transformed source. No Excel Save or macros executed, result MISMATCH exit 3. Do not retry builder or touch either file.

Extended the same read-only forensic inspector to print bounded actual/expected VBA line count, changed line/literal count, casefold equality and first difference LINE NUMBER ONLY (never VBA or clinical contents). Code `e005165b9bb1cf87694437ad5003d50f1e2644cb`; test `28582852c15f1a39b39de6d06c049f42deca0458`; CI confirmation required before one read-only rerun on preserved files. Preserve strict SHA evidence and do not infer equivalence from similar casefold text. Production Restore/Apply and operational demo acceptance remain CLOSED.


## 2026-12-15 00:14 — Enhanced private ledger-readback forensic CI GREEN

Exact test commit `28582852c15f1a39b39de6d06c049f42deca0458`; GitHub Actions `49406000035`, all 4 jobs SUCCESS: Windows full regression 3,815 passed; Ubuntu 3,814 passed + 1 skipped; Windows synthetic safety 233 passed; Ubuntu synthetic safety 233 passed. The forensic `Python/tools/inspect_h10_v5_failed_ledger_candidate_readonly.py` now prints bounded ledger source mismatch metadata (casefold line equality, counts of actual/expected lines, modified lines/quoted literals and first difference LINE NUMBER) without disclosing any VBA or patient content. The original source SHA check, all non-ledger component readbacks, macro-disabled/read-only and no-save guarantees remain in place. Next only one PC read-only inspection of the SAME preserved candidate. No new builder run, no modifying either XLSM, no demo acceptance.

<!-- DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216 -->
## Νεότερο checkpoint: Ημερήσια συναλλαγή / Journal / Apply / Rollback

Η αναλυτική κατάσταση, τα επιβεβαιωμένα ευρήματα, οι safety κανόνες και το ακριβές επόμενο βήμα βρίσκονται στο:

`Documentation/DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`

**Σημείο συνέχειας:** local HEAD `518725e4664865967ac78b5d76fde6f8c9081355` (τελευταία επιβεβαίωση χρήστη, όχι απόδειξη remote sync). Το `DailyInputJournalApplyEnabled()` παραμένει `False`. Υπάρχουν 407 untracked αρχεία που πρέπει να διατηρηθούν. Δεν έχει επιτευχθεί operational acceptance.

**Επόμενη εργασία:** εντοπισμός definitions και όλων των callers των `RestoreReplacementTransaction`, `ApplyValidatedDailyInputPayload` και `RenderTherapistWorkloadStrip` σε όλο το repository, συμπεριλαμβανομένων embedded/exported VBA components. Κατόπιν call graph, ενιαίο transaction design και synthetic success/failure acceptance. Δεν επαναλαμβάνονται GREEN tests χωρίς αιτία.
