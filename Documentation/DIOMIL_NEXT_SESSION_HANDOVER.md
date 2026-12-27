> **27/12/2026 — ΝΕΟ CHECKPOINT: ενοποίηση registration + patient scheduling (PR #17, draft / NOT MERGED).** Branch: `integration/unified-registration-scheduling-20261227`, commit `a1654625bb9093ae4d79a39fcbaf6a7d9fe2c25e`, base `work/afternoon-medical-scope-20261115` at `e91a87ac8812a9cb6d72336399e8c9c9db439cca`. Το PR είναι ανοικτό ως draft, ahead 1 / behind 0. Δεν έχει αναφερθεί CI run και δεν έχουν εκτελεστεί οι νέες δοκιμές ή Windows Excel native test. **Μην το χαρακτηρίσεις λειτουργικά αποδεκτό και μην κάνεις merge πριν περάσουν οι έλεγχοι.** Προστέθηκε `Python/tools/build_unified_registration_application.py`, που συνθέτει με τη σειρά `create_registration_menu_preview()` → `create_patient_registration_bridge_preview()` → `_refresh_application_shell()`, μαζί με focused tests και runbook. Σημαντικό: το patient scheduling installer αντικαθιστά τη placeholder patient form με την wired form, γι' αυτό αυτή η σειρά είναι υποχρεωτική. Οι υπάρχοντες engines δεν ξαναγράφτηκαν.
>
> **Αρχεία συνέχειας:** [UNIFIED_REGISTRATION_SCHEDULING_INTEGRATION_20261227.md](UNIFIED_REGISTRATION_SCHEDULING_INTEGRATION_20261227.md), [UNIFIED_REGISTRATION_HANDOVER_20261227.md](UNIFIED_REGISTRATION_HANDOVER_20261227.md), [UNIFIED_REGISTRATION_ACCEPTANCE_20261227.md](UNIFIED_REGISTRATION_ACCEPTANCE_20261227.md).
>
> **Επόμενη ενέργεια:** fast-forward/fetch τον branch και εκτέλεσε πρώτα `$env:PYTHONPATH="$PWD\Python"; python -m pytest -q Tests/test_unified_registration_application.py Tests/test_registration_menu_vba.py Tests/test_patient_registration_scheduling_slice.py Tests/test_patient_registration_bridge_vba.py Tests/test_application_shell_vba.py`. Κατέγραψε ακριβή counts και failures. Αν περάσουν, κάνε Windows Excel validation μόνο σε νέο, εγκεκριμένο, άδειο/disposable XLSM έξω από το repository, αφού ολοκληρωθούν οι ξεχωριστοί V5 read-only ledger identity και privacy checks. Απαιτούνται native UI click-through, Save/Close/Reopen, source SHA unchanged και read-back. Μη χρησιμοποιήσεις populated manual workbook ή V5 candidate όσο οι privacy/ledger gates μένουν unresolved. Μην ξανατρέξεις R08/R05D ή παλαιότερα accepted pilots χωρίς αλλαγή κώδικα που τα επηρεάζει.
>
> **Όρια:** Grouped multi-group programme Save παραμένει fail-closed· δεν έχει συνδεθεί με production UserForm. PIN/role authentication, patient progress, discharge, production Apply/Restore και day finalization δεν ενεργοποιούνται από αυτό το PR. Το MASTER/toolbar preview είναι μόνο για Superuser σε disposable αντίγραφο. Η αλλαγή είναι build-path integration, όχι ολοκληρωμένη εφαρμογή ούτε κλινική αποδοχή.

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

> **LATEST OPERATOR CHECKPOINT — 2026-12-01:** Before following the older handover tasks below, read `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. This captures the newer operator evidence for the grouped native transaction investigation and the current GitHub/local-PC SHA boundary. The handover body below contains historical workstreams and must not override the live SESSION START HERE or the checkpoint. Reconfirm the current branch tip and code/test HEAD before any PC sync. The latest live guide's Robot provider-contract reconciliation is the current blocker; the eight-case native transaction harness and grouped Save acceptance remain incomplete.

# DIOMIL — NEXT SESSION HANDOVER

**Repository:** diomil73/EKA-REHAB-TIMETABLE  
**Branch:** work/afternoon-medical-scope-20261115  
**Last operator-confirmed local HEAD:** `a60b6540522f07eedd8ecf0a0e868061e54b49cd` (operator pulled this branch tip before the two native gates; documentation commits followed)  
**Last checked GitHub branch HEAD before this documentation refresh:** `126d600b7a10756d8668a0437a6ed630f034f817`  
**Date:** 2026-11-30

## Read first, in this order

0. **Documentation/DIOMIL_SESSION_START_HERE.md** — read this first in every new conversation. It defines the startup protocol, source hierarchy, mobile/PC split, safety boundaries and the 2026-11-30 current grouped Patient Program checkpoint.
1. Documentation/DIOMIL_MASTER_CONTINUITY_GUIDE.md — authoritative full continuity and operator instructions; continue from latest §4.288.
2. Documentation/POWERSHELL_OPERATOR_EXECUTION_STANDARD.md — mandatory safe execution method; read before giving any Windows command.
3. This file — exact current location and next action.
4. Documentation/CURRENT_HANDOFF.md — detailed technical state of daily-input verifiers and projection work.
5. Documentation/PROJECT_DELIVERY_MASTER_REPORT_20261115.md — delivery history and evidence boundaries.
6. Documentation/INTEGRATED_TEST_BASELINE_MATRIX_20261115.md — exact test/CI evidence and non-authorizing boundaries.
7. For projection details: Documentation/DAILY_INPUT_PROJECTIONS_NATIVE_READBACK_DESIGN_20261125.md.
8. For the eventual real-data DEMO: Documentation/REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md and Documentation/REAL_DATA_DEMO_OPERATOR_CLI_20261116.md.

## What is already GREEN locally

- Safe Git fast-forward completed; local and origin branch were equal at b2be9373. Tracked working tree was clean. Untracked logs/backups/previews were preserved.
- PREPARED_SNAPSHOT focused test: 1 passed, exit 0.
- Targeted Python 3.14 warning diagnostic across five files: 109 passed, 1 skipped (Windows symlinks unavailable), exit 0. No ZipFile warnings appeared in the supplied output.

Do not rerun these without a specific technical reason.

## Current unresolved PC task

Identify which of the three frozen files, if any, has the required expanded MASTER K/L/M and PATIENT_PLANNER psychology headers, using read-only OOXML only:

- Excel/previews/UNIFIED_H10_CC_NATIVE_READONLY_PROBE_20261112_A.xlsm
- Excel/previews/UNIFIED_H10_DEMO_NATIVE_WRITE_20261112_A.xlsm
- Excel/previews/UNIFIED_H10_DEMO_RECURRING_IDS_20261112_A.xlsm

The earlier schema comparison attempt on 2026-11-28 did not complete. The operator transcript shows split PowerShell execution: finally is not recognized, transcript remained open, and moving the active transcript failed. The printed FINAL_STATUS=B is invalid. None of the three candidates has been classified BAD by that attempt.

The earlier source Excel/previews/UNIFIED_H10_DEMO_THERAPIST_20261110_CC.xlsm is not suitable for the new K preview: the actual preflight correctly stopped because PATIENT_PLANNER lacks Ψυχ_Ώρα. Do not rerun its preview tool.

## Next action

Perform only the read-only schema comparison of the three frozen candidates, with baseline hash checks and exact header positions. Use the saved-script or one-paste block method in POWERSHELL_OPERATOR_EXECUTION_STANDARD.md. Do not repeat the structural auditor unless a concrete issue requires it. Do not open or modify any frozen workbook.

Only after a candidate is identified should its provenance/role be checked against the existing guide and matrix before creating a new uniquely named disposable native preview.

## Naming and status rules

New evidence filenames use descriptive purpose + timestamp + status suffix:
- _G = diagnostic completed and GOOD.
- _B = diagnostic completed and BAD.
- _P = pending/unreviewed.
- _S = wrapper failure or safety stop.

A wrapper failure is never a candidate _B.

## Guardrails

- No production workbook changes.
- No frozen candidate overwrite, repair, deletion or retry.
- No Gate 2 opening or positive operational transaction.
- Separate Python GREEN, native Excel GREEN and operational acceptance.
- Do not repeat already-green local tests without technical cause.
- Update this handover, master guide, delivery report, matrix and current handoff after every meaningful checkpoint.


## Latest engineering checkpoint — 2026-11-28

The mobile-safe DAILY_INPUT evidence work has advanced beyond the previous PROJECTIONS_REOPEN report adapter. Added:
- \`Python/rehab_excel/daily_input_pending_decision_inventory.py\`
- \`Tests/test_daily_input_pending_decision_inventory.py\`

It creates a deterministic, operation-bound snapshot of every unresolved therapist-absence target from the existing projection preflight state model, validates exact session/state identity, counts all five statuses, distinguishes original operation source hash from current evidence-workbook hash, and writes a new exclusive evidence artifact. It does not include provider options or decisions and is not a native verifier/report adapter.

Final synthetic full CI: run **46161976361**, exact code/test HEAD \`bf8c6e34c71c45208f8312ff857aafe698cff07c\`: Windows 2958 passed / 28 warnings; Ubuntu 2958 passed / 27 warnings; both safety jobs passed.

**Next mobile engineering task:** implement the separate PENDING_DECISION_INVENTORY native-readback phase-report adapter using the existing composite native source-capture diagnostic. Keep it REPORT_ADAPTER_ONLY and non-authorizing. Then continue to REPLACEMENTS_REOPEN. Do not repeat the already-green full regression absent another code change.

**PC task remains separate:** read-only schema comparison of the three frozen H10 candidates; previous split PowerShell wrapper result is invalid and no candidate was classified BAD. No frozen workbook changed.


## Latest engineering checkpoint — 2026-11-28

The PENDING_DECISION_INVENTORY phase-report adapter is now implemented:
- \`Python/rehab_excel/daily_input_pending_decision_phase_adapter.py\`
- \`Tests/test_daily_input_pending_decision_phase_adapter.py\`
- Strict canonical inventory decode/readback functions in \`daily_input_pending_decision_inventory.py\`.
- Registry status for this evidence kind is **REPORT_ADAPTER_ONLY**.

The adapter reopens the exact inventory artifact, checks canonical bytes/digest, rebuilds the expected inventory from preflight and compares it, binds operation/source/date/workbook digest, reuses the existing composite native read-only Excel verifier, checks source/projection counts and native Excel version, then publishes and reopens a canonical phase report exclusively. It does not authorize the phase, write workbook/VBA, append a journal or receipt, or enable Apply.

Final synthetic CI run **46162899470**, exact code/test HEAD \`1b90e3dab9e5dc3d4bd9166e5c321ab665495cde\`: Windows **2964 passed / 30 warnings**, Ubuntu **2964 passed / 28 warnings**; both synthetic safety jobs passed. An earlier run found one outdated registry-test expectation; it was corrected before final GREEN. CI native readback is injected/fake, not actual Excel COM.

**Next mobile engineering task:** implement REPLACEMENTS_REOPEN report adapter using the existing replacement facts and suspension readers, with exact operation/date/workbook binding and synthetic negative tests. Do not implement replacement choices/operator decisions yet.

**PC-only task:** read-only schema comparison of the three frozen H10 candidates remains pending. Previous split PowerShell wrapper's FINAL_STATUS=B is invalid. No frozen workbook was modified. Local PC HEAD after latest GitHub commits is not yet operator-confirmed.


## Latest engineering checkpoint — 2026-11-28

REPLACEMENTS_REOPEN report adapter is implemented:
- \`Python/rehab_excel/daily_input_replacements_reopen.py\`
- \`Python/rehab_excel/daily_input_replacements_reopen_phase_adapter.py\`
- \`Tests/test_daily_input_replacements_reopen_phase_adapter.py\`
- Contract registry status: **REPORT_ADAPTER_ONLY**.

It reopens the prior pending inventory and verifies that every pending target resolves exactly once to an active replacement fact or explicit treatment-suspension cancellation. It checks the immutable session/patient/original therapist/date join, replacement provider/time against final state, suspension ID/kind/date against final cancellation state, and reuses native source capture for DAILY_INPUT and DAILY_REPLACEMENT_FACTS. Evidence and phase report are canonical, exclusive and read back.

Final synthetic CI run **46165623512**, exact code/test HEAD \`ad18f3305bd3d5f3a3caa7c1f6b55df575940f5a\`: Windows **2972 passed / 29 warnings**, Ubuntu **2972 passed / 28 warnings**; both safety jobs passed. CI injects fake native capture; no actual Excel COM run is claimed. OPERATOR_RESOLUTION remains a separate proof obligation; this report is not trusted attestation or authorization.

**Next mobile engineering task:** implement OPERATOR_RESOLUTION evidence artifact/reader bound to the exact operation ID, pending inventory digest, resolution mode and target set. Then integrate OPERATOR_RESOLUTION and REPLACEMENTS_REOPEN together in the phase evidence flow. Do not infer operator approval from the lifecycle enum alone.

**PC-only task:** read-only schema comparison of the three frozen H10 candidates remains pending. Prior split PowerShell wrapper's FINAL_STATUS=B is invalid. No frozen workbook was modified. Local PC HEAD after latest GitHub commits is not yet operator-confirmed.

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


## 2026-11-29 — Current next-session handover

Current authoritative branch remains `work/afternoon-medical-scope-20261115`. The universal time/day group rule is implemented in the shared parser for all treatments and full CI run `46272048297` passed 3,009 tests on Windows and Ubuntu (warnings remain). The source rule is positional: equal counts of slash-separated time groups and weekday groups, paired left-to-right; one ungrouped day list with one clock remains valid. The interactive `frmPatientScheduling` UI still has one time and one day-pattern control per treatment, so multi-group UI authoring is not yet implemented.

The uploaded manual `ΠΡΟΓΡΑΜΜΑΤΑ  ΘΕΡΑΠΕΙΩΝ ΑΣΘΕΝΩΝ 10-11-26 .xlsx` was read-only checked: F=5, U=19, V=0, unchanged. It is a historical snapshot; do not build a real-data DEMO from it by bypassing the F/U/V hard stop.

A new privacy-safe read-only inspector `Python/tools/inspect_disposable_treatment_catalogue.py` and tests `Tests/test_inspect_disposable_treatment_catalogue.py` were staged. CI run `46272846380` pending at handover time. Once green, the operator should close the target workbook without saving, fast-forward the local branch, and run the inspector against `Excel/previews/H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm`. It emits treatment catalogue labels, planner headers and aggregate counts only; it does not emit patient/provider names or IDs, execute macros or save. Do not use `inspect_patient_planner_schema.py`, which prints patient IDs/names. Do not add/finalize a synthetic day until the target workbook's patient-data context is confirmed. Preserve quarantined workbooks and all frozen H2-H10 originals; Gate 2 remains CLOSED.


**CI completion update (29/11/2026):** GitHub Actions run `46272846380`, exact code/test HEAD `68f2fd8beb00ddc2f97e836d85b9adccf2c1e2d7`, completed **4/4 jobs SUCCESS**. Full regression: Windows **3,012 passed, 34 warnings**; Ubuntu **3,012 passed, 30 warnings**. The new privacy-safe disposable treatment catalogue inspector and its synthetic tests are included in this GREEN run. The later parser docstring-only correction is commit `70cd06c19993ab0b459ad601fb4a14449edb6f80` and changes no behavior. Actual local workbook inspection is still PENDING.

## 2026-11-29 — Current handover after catalogue inspector CI completion

**Live branch:** `work/afternoon-medical-scope-20261115`  
**Branch HEAD at this handover:** `79282aef1d93bd74c20ea7bf712bd7229629ab2c` (the handover update itself will create a newer documentation commit).  
**Code/test CI:** run `46272846380`, code/test HEAD `68f2fd8beb00ddc2f97e836d85b9adccf2c1e2d7`, 4/4 SUCCESS; Windows 3,012 passed / 34 warnings; Ubuntu 3,012 passed / 30 warnings.

### Next PC action

Close Excel. Confirm local branch is the exact active branch and tracked tree clean. Fast-forward only. Run only:

```powershell
python Python\tools\inspect_disposable_treatment_catalogue.py --source "$PWD\Excel\previews\H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm"
```

Use the full guarded one-paste block in the final section of `DIOMIL_MASTER_CONTINUITY_GUIDE.md` for local synchronization and existence checks. Return the complete output. This is a privacy-safe read-only inventory, not a write or functional acceptance. Do not run `inspect_patient_planner_schema.py`, do not open the workbook for editing, and do not create/finalize a test day during this step.

### Why / what follows

The inventory answers whether the selected workbook actually contains all required specialty catalogue entries, the corresponding PATIENT_PLANNER fields, psychology dropdown catalogue, and granular PROGRAM_WEEKLY_SLOTS sheet. The result decides whether a new schema-ready disposable derivative is required before patient workflow.

After the inventory: establish a controlled private disposable working copy; test patient registration/edit, treatment assignment, later add/change/remove, MASTER and weekly-slot readback, Save/Close/Reopen; then verify ΦΘ replacement conflict reading against all other specialties. Explicit removal/effective-dated programme history and multi-group UI authoring are open work. The historical 10/11/2026 manual F/U/V blockers remain unresolved. Do not bypass them.

The operator clarified that the target workbook may contain former or current patient names and is used for the project. Treat it as private/potentially real, never call it fictional-only and never put patient-level details in public logs. The inventory emits only schema/catalogue labels and aggregate counts. No patient edits or day finalization yet.

Gate 2, Apply/Restore and positive operational transactions remain closed. Afternoon UI remains deferred. See master guide for all locked rules and the complete functional sequence.


## 2026-11-29 — Updated handover: grouped-programme form safety

Current branch: `work/afternoon-medical-scope-20261115`.

Latest PC-confirmed tests:
- `Tests/test_patient_program_groups.py` + `Tests/test_weekly_slots_writer.py` + `Tests/test_weekly_slots_source.py`: **26 passed**.
- `Tests/test_patient_program_bridge.py` after actual-tab delimiter correction: **15 passed**.
- `Tests/test_patient_program_current.py` after correcting literal-backslash-t test fixtures: **5 passed**.

New VBA form source work (not yet PC-tested): `mCurrentGroups` retains every repeated CURRENT record in order; multi-row summaries are shown without collapsing; the single-row legacy editor path is retained; selection of a multi-row treatment does not load the one-row editor; automatic completion and legacy save are blocked for multi-row state; atomic save also fails closed rather than writing one clock/day over multiple appointments.

**Immediate PC action:** fast-forward the active branch and run:
```powershell
$env:PYTHONPATH = "$PWD\Python"
python -m pytest -q Tests/test_patient_program_form_vba.py
```
Do not repeat the three already-green suites above unless affected code changes.

**Still open:** a real multi-row VBA editor, grouped bridge invocation from the form, source-cell resolution, coordinated native VBA transaction across PATIENT_PLANNER + PROGRAM_WEEKLY_SLOTS, rollback/readback, and disposable Excel save-close-reopen proof. Do not claim multi-group authoring or persistence is operational. Do not use the current form to edit/save multiple-row programmes until the new transaction is complete. Frozen and production workbooks remain protected.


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

## 2026-11-29 — Authoritative continuation superseding the older H10 schema task

The older H10 K schema comparison task is closed: all three pinned frozen candidates were read-only inspected and none had the expanded PATIENT_PLANNER psychology headers. Do not repeat that comparison. The later psychology disposable and MASTER navigation checkpoints are also recorded above; the restored navigation preview's direct MASTER button was manually clicked successfully. This does not establish patient-program workflow acceptance.

The Master Continuity Guide was restored after branch comparison showed the active branch 77 commits ahead of `27e856e23cb95cfdeee01bf4525384f1e269f9ec`, while the guide had been truncated to §4.267. It now contains the full prior 4,445-line history, current §4.267 and new §4.268. Restoration commit: `19d314e00bf0540d235898b9a7c5afcb876ec1dc`.

**Current patient-program source state:** the form has ordered repeated-CURRENT collections and a draft-only grouped editor; `expand-editor-vba` validates and emits SLOT records. `patient_program_transaction.py` is in-memory only and is not called by VBA. The legacy form save blocks grouped state. No coordinated native two-sheet transaction or Save/Close/Reopen proof exists. Latest native diagnostic stopped on strict runtime-source P/p mismatch; the lowercase-path correction and Auto_Open regex fix are present in source, but exact-current-HEAD CI is not yet confirmed.

**Next PC action only after exact-current-HEAD CI is GREEN:** use a single saved PowerShell script or one complete `& { ... }` block, following `POWERSHELL_OPERATOR_EXECUTION_STANDARD.md`. Fast-forward only, then rerun `Python/tools/diagnose_patient_program_form_native.py` with the existing disposable `$source` and new `$output` variables. Capture the exit code immediately. Do not run a follow-on command after a failed gate. The diagnostic must remain on a disposable copy and does not enable macros or write patient data.

**Next cloud/mobile engineering:** integrate the existing grouped contract into a VBA-native two-sheet transaction with exact header/source-cell resolution, snapshots, collision checks, independent readback and rollback. Do not call the openpyxl in-memory writer against a workbook open in Excel. Keep grouped Save disabled until native verification.

Historical manual F/U/V remains 5/19/0 and blocks full real-data seed; outpatient source and clinical approvals remain separate. Gate 2, Apply/Restore and positive operational transactions remain closed. Afternoon UI remains deferred for PC visual review.

## 2026-11-29 — Latest grouped programme / MASTER renderer checkpoint

The full Master Continuity Guide is restored and now ends with §4.270. The current grouped patient-program UI remains draft-only; its Python two-sheet coordinator is in-memory and not called by VBA. Grouped Save remains fail-closed.

A further integration gap was found: the in-memory transaction clears legacy PATIENT_PLANNER cells, while the original MASTER renderer read only those cells. The renderer source has now been updated to read canonical PROGRAM_WEEKLY_SLOTS rows first and render grouped clock/day/provider blocks, retaining repeated weekdays at different times. It falls back to legacy display only if there are no matching granular rows; malformed matching granular data stops rendering. Four source-contract tests were added.

- Renderer code commit: `c1956ea38c5b719fe02e0246a2e9c569e019bc10`
- Renderer tests commit: `21671a349c184f49ddc3634f0b496497ab5f62fe`
- Latest documentation commit at this update: `29e1f927a4f121d3118e71df86f6d3cf03718d12`

**Not yet verified:** no pytest/CI execution for the renderer additions and no native Excel installation, readback or visual inspection. Do not treat the renderer as GREEN.

### Next PC work, after exact branch CI completes

1. Fast-forward only to the current branch HEAD and run the focused `Tests/test_patient_program_master_render_vba.py`; run dependent transaction/form tests only if CI indicates a relevant failure or the changed code affects them.
2. Run the patient-program native form diagnostic after the Auto_Open/lowercase-path CI gate is green.
3. Prepare a distinct approved disposable XLSM for installing the updated MASTER renderer, then verify the exact VBA source readback and display of one-group and multi-group schedules, including repeated weekday at different clocks. Check wrapping and row height. Do not use the currently inspected workbook, frozen files or production source.
4. Only after this can the VBA-native two-sheet save transaction be integrated and tested. It must verify PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER together and roll back all affected state on failure.

Use the mandatory one-paste/saved-script PowerShell procedure. Preserve all logs and disposable outputs. No workbook was opened or changed by the cloud source edits.

## 2026-11-30 — Exact-HEAD CI is GREEN; next is native transaction engineering

Run `46315266378` was fetched from GitHub and matches exact branch HEAD `3b54f13fa13dff111a667b329236676db8cd39d8`. All four jobs passed: Windows full suite 3,095 passed (31 warnings); Ubuntu full suite 3,095 passed (28 warnings); synthetic safety 233 passed on each OS. New grouped MASTER renderer tests are included. This is not native Excel acceptance.

The form currently sends editor groups to `expand-editor-vba`; `cmdValidateGroups_Click` counts SLOT records but does not persist them. `SavePatientProgramAtomic` still blocks multiple groups. The Python transaction helper is in-memory/openpyxl only and is not called from VBA.

Next engineering task: create a native VBA transaction that consumes the existing SLOT response, validates patient/treatment/source-cell/weekday/time/provider, snapshots affected PROGRAM_WEEKLY_SLOTS rows and PATIENT_PLANNER cells, writes/reuses/appends rows, independently reads back, refreshes MASTER and independently verifies the displayed grouped blocks, then saves once. Any failure before commit must restore all three in-memory surfaces and retain the fail-closed state. Add focused source/mock tests. Do not enable grouped Save until disposable native Excel Save/Close/Reopen proof passes.

## 2026-11-30 — Latest MASTER renderer gate

Exact branch HEAD: `f1ab4ffbe8a1b07d40351f69e1ec797ba35f22b9`. GitHub Actions run `46316572070` is GREEN 4/4: Windows 3,103 passed / 34 warnings; Ubuntu 3,103 passed / 30 warnings; synthetic safety 233 passed on each OS.

Renderer source now checks every matching PROGRAM_WEEKLY_SLOTS SourceCell against the exact PATIENT_PLANNER treatment time-cell address. Missing time header fails closed. New isolated installer changes only PatientProgramMasterRender. New `Python/tools/diagnose_patient_program_master_render_native.py` performs disposable native Excel install/save/close/read-only-reopen and exact source readback with macros disabled. It does NOT invoke renderer or write patient data.

**Next PC action:** fast-forward only; run the new diagnostic using existing approved disposable `$source` and a distinct `$masterOutput` under Excel/previews. Do not enable macros. If GREEN, next create a separate synthetic native render smoke test to verify grouped time/day/provider display and visual row height/wrapping. Then run the separate patient-program form native diagnostic after its strict P/p source correction is CI-confirmed. Grouped Save remains disabled until a complete VBA-native transaction verifies PROGRAM_WEEKLY_SLOTS, PATIENT_PLANNER and MASTER together, rolls all three back on failure, saves once and passes Save/Close/Reopen.

Current branch HEAD after the six documentation-only checkpoint updates is `8c22bc77548b807abc7866a90508283c652f3c99`. Compared with tested code HEAD `f1ab4ffbe8a1b07d40351f69e1ec797ba35f22b9`, only documentation files changed; no executable source or tests changed after GREEN run `46316572070`. Fast-forward to the current HEAD above.

## 2026-11-30 — Native MASTER install stopped; rerun with component-name delta

The user's PC run of `diagnose_patient_program_master_render_native.py` stopped at `Unrelated VBA component inventory/source changed`, exit 2. The diagnostic deletes the disposable output on failure. Excel operates on the disposable copy; source is not the Excel-open target, but final source hash verification was not reached, so don't overclaim it.

The diagnostic now reports only component-name deltas: added, missing and changed component names. No VBA source or cell content is logged. Exact-HEAD CI run `46317178297` at code/test HEAD `cfe48548230fa1aa474bc229fe0e0a08d9a87e06`: Windows and Ubuntu full suites 3,104 passed each (31 warnings each), synthetic safety 233 passed each; all four jobs GREEN.

Next: sync current branch HEAD, rerun on same approved disposable source with a fresh output filename. Do not manually change component names. Interpret the name-only delta first. If a pre-existing component is missing/changed, stop and investigate on a separate disposable copy. Native renderer acceptance, visual cell rendering and grouped save remain blocked.

## 2026-11-30 — Latest grouped transaction handover

**Tested code/test HEAD:** `0b5e2fa115234ce59d02d6b352401c18700b7ba5`. A direct compare of the live branch tip against this tested code HEAD showed only documentation-file changes after the tested code; no executable source or tests changed. On the next PC session, fast-forward to the live branch tip with `git pull --ff-only` and verify `git status` before running diagnostics; do not use an old pinned SHA.

Exact-HEAD CI run `46413466606`: 4/4 jobs SUCCESS. Windows full regression 3,128 passed / 30 warnings; Ubuntu 3,128 passed / 32 warnings; synthetic safety 233 passed on each OS.

### Cloud/mobile source work now staged
- New isolated VBA standard module source: `Python/rehab_excel/patient_program_transaction_vba.py`, module name `PatientProgramTransaction`.
- New isolated installer: `install_patient_program_transaction_module`.
- New disposable source-only native installer/readback diagnostic: `Python/tools/diagnose_patient_program_transaction_native.py`.
- New tests: `Tests/test_patient_program_transaction_vba.py`, `Tests/test_diagnose_patient_program_transaction_native.py`.
- Grouped bridge now rejects interval overlaps using 45-minute standard treatment duration and 30-minute Ανακλινόμενο duration; adjacent boundaries remain allowed.
- Transaction mirrors one unique clock/provider group back into PATIENT_PLANNER only when lossless; otherwise it clears the legacy single-value cells and leaves PROGRAM_WEEKLY_SLOTS authoritative.
- It snapshots/verifies PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER, saves once, and restores in-memory snapshots/events on pre-commit failure.

### Do not overclaim / do not wire yet
The module has not been installed, compiled or executed in native Excel. The new diagnostic only installs exact source into a disposable XLSM, checks unrelated VBA components, saves/closes and reopens read-only for exact source readback; it does not invoke the transaction or write patient data. No native grouped Save/Close/Reopen or durable rollback proof exists. The module is not wired to frmPatientScheduling; multi-group Save remains disabled. Explicit remove-all-groups semantics and separate therapist-capacity/cross-patient overlap checks remain unresolved. Current shared parser allows repeated weekday at distinct clocks only for ΕΦΑ; preserve this existing source contract until explicitly resolved.

### Next PC sequence
1. Close Excel and fast-forward only to the latest branch HEAD recorded after this handover commit.
2. Rerun `Python/tools/diagnose_patient_program_master_render_native.py` on the approved disposable source, using a fresh distinct output. If it stops, inspect only the added/missing/changed component-name delta; do not bypass or rename components.
3. Run `Python/tools/diagnose_patient_program_transaction_native.py` on the same approved disposable source with a different fresh output path. It must report exact module source readback and unrelated components unchanged.
4. Build/use a separate clearly synthetic native workbook fixture to invoke the transaction. Test one-group mirror, multi-group clear, row reuse/append, MASTER display, exact weekly readback, forced failure restoring all three surfaces, and Save/Close/Reopen. Do not invoke it on the private H10 workbook.
5. Only after these gates pass may the form Save button be wired to the new module. Keep grouped Save disabled until then.

See Master Guide §4.274 for the full source and acceptance boundary.

## 2026-11-30 — Synthetic native transaction harness is ready

**Tested executable/test HEAD:** `90ba39ad596568ef2e1a0c43bdc75a121faf6dab`. Exact-HEAD GitHub Actions run `46416168595`: Windows full regression 3,142 passed / 32 warnings; Ubuntu 3,142 passed / 32 warnings; synthetic safety 233 passed on both OS; 4/4 jobs GREEN. Subsequent changes in this handover are documentation-only.

New script: `Python/tools/diagnose_patient_program_transaction_synthetic_native.py`; tests: `Tests/test_diagnose_patient_program_transaction_synthetic_native.py`. It creates fresh synthetic-only workbooks from scratch and exercises:
- one group across multiple weekdays, preserving a faithful PATIENT_PLANNER legacy mirror;
- multiple clock groups, clearing the legacy single-value cells and rendering separate MASTER blocks;
- the canonical ΕΦΑ same-weekday/different-clock case;
- a forced post-write renderer failure with a partial MASTER write, then verifies rollback of PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER, prior event state, no appended weekly row, and unchanged disk after read-only reopen;
- exact VBA source readback and preservation of a second synthetic patient.

It does not accept a source workbook and never opens a patient-care workbook. It creates four synthetic XLSM outputs under the chosen output directory. Macro security is set low only in a separate DispatchEx Excel instance for the newly generated macro-enabled synthetic workbook; source-only installation diagnostics keep macros disabled.

### Next PC-only sequence

1. Fast-forward only to the live branch tip with `git pull --ff-only origin work/afternoon-medical-scope-20261115`; close existing Excel instances first.
2. Rerun `Python/tools/diagnose_patient_program_master_render_native.py` against the approved disposable H10 preview and a fresh distinct output. If it stops, inspect the added/missing/source_changed component-name delta; do not bypass or rename components.
3. Run `Python/tools/diagnose_patient_program_transaction_native.py` against the approved disposable source with another distinct output. It installs only the transaction module and performs source readback after Save/Close/ReadOnly-Reopen; it does not invoke the transaction.
4. Run the synthetic execution harness (the only diagnostic in this sequence that intentionally executes macros, and only in newly created synthetic workbooks):

```powershell
python Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir (Join-Path "$PWD\\Excel\\previews" "SYNTHETIC_GROUPED_TRANSACTION")
$syntheticExit = $LASTEXITCODE
"SYNTHETIC_GROUPED_TRANSACTION_EXIT_CODE=$syntheticExit"
```

Preserve all four synthetic XLSM outputs and the complete log. Stop on any SAFETY_STOP or missing readback. Do not run this script against the H10 workbook; it has no `--source` argument by design.

**Still not accepted:** no native run of the new harness yet; no form wiring; grouped Save remains disabled. The transaction's rollback is in-memory on pre-save failure, not failed-Save crash durability. Explicit all-group removal and therapist-capacity/cross-patient therapist conflicts remain separate. Current parser permits same weekday at distinct clocks only for ΕΦΑ; preserve this source rule unless the shared parser/reader contract is deliberately revised.

## 2026-11-30 — Explicit treatment CLEAR protocol added; native proof still required

Exact tested code/test HEAD: `fcac94ce2fb4b7b00a54d649b2c6886d8fe9c6a9`. GitHub Actions run `46419692577` SUCCESS 4/4: Windows full suite 3,155 passed / 31 warnings; Ubuntu full suite 3,155 passed / 31 warnings; synthetic safety 233 passed on each OS.

The prior gap was that the in-memory coordinator supported explicit `clear_treatments`, but native VBA/bridge/form had no lossless representation for removing every group of a treatment. Now:
- bridge accepts `--clear-treatment "Treatment|SourceCell"` and emits `CLEAR\tPatientID\tTreatment\tSourceCell`;
- form tracks `mHadCurrentGroups` from CURRENT rows and emits CLEAR only after explicit group-edit/removal of all previously existing groups; new empty treatment drafts remain blocked;
- validation counts CLEAR and SLOT separately and still does not save;
- native VBA transaction strictly parses mixed SLOT+CLEAR responses and blocks CLEAR-only all-program-empty requests, verifies PatientID/treatment/SourceCell, includes the selected treatment partition in row clearing and snapshots, clears the corresponding legacy planner cells, and verifies zero weekly rows plus blank MASTER display before Save.

Intermediate CI failures were stale test expectations/tab escaping in new tests and were corrected; final exact-HEAD CI is GREEN. No native Excel run has occurred for these changes.

**Next PC sequence:** (1) rerun the MASTER renderer disposable diagnostic using the added/missing/source_changed component-name delta; (2) run the transaction-module disposable install/save/close/read-only-reopen diagnostic; (3) build a separate synthetic native workbook and invoke transaction tests for one/multiple groups, explicit clear-only, mixed SLOT+CLEAR, row reuse/append, MASTER rendering, forced failure rollback of planner+weekly+MASTER, then Save/Close/Reopen. Do not use the private H10 workbook for transaction execution. Do not wire Save or enable grouped persistence until all native gates pass. Cross-patient therapist capacity and all-program-empty policy remain separate unresolved issues. See Master Guide §4.276.

### 2026-11-30 — CLEAR safety refinement; all-program-empty remains blocked

The explicit CLEAR protocol is now deliberately restricted to a mixed SLOT+CLEAR response. The form builder, Python bridge and native VBA parser all reject CLEAR-only responses with zero SLOT records until the all-program-empty policy is explicitly approved. The form also tracks prior CURRENT groups and enters group-edit mode before removing a final single legacy group, preventing stale draft values from re-creating it. The native transaction rejects CLEAR when that patient+treatment has neither existing weekly rows nor a nonblank legacy planner schedule.

The synthetic native harness now covers mixed SLOT+CLEAR (clear synthetic ΦΘ while replacing with Εργο), in addition to single-group mirror, multi-group clear, ΕΦΑ repeated weekday/distinct clock and forced rollback. It retains five synthetic XLSM outputs and does not open a patient-care workbook.

Exact-HEAD CI run `46421724036` at code/test HEAD `9fd49327e098c76c34c3461650c3f5760dbcd250`: Windows full regression 3,159 passed / 32 warnings; Ubuntu 3,159 passed / 28 warnings; synthetic safety 233 passed on each OS; 4/4 SUCCESS. Native Excel execution remains pending.

The full Master Continuity Guide was restored from the intact prior version and re-verified at 4,772 lines after adding §4.276. The complete historical chapters and §4.275 synthetic-harness checkpoint remain present.

Next PC gates: rerun MASTER renderer diagnostic using component-name delta; run isolated transaction-module install/readback; then run the five-output synthetic native harness. Only after all native gates pass may the Save button be wired. Grouped Save remains disabled. See Master Guide §4.276.


## 2026-11-30 — Grouped editor draft-selection safety correction

**Code/test HEAD:** `442bac2dd5bcd7645d566476126f5827a1055342`. The current branch's latest documentation checkpoint is `4cb0e493b7df65c7b6e943be542f432633a44fe1`. Exact-HEAD CI for the new code/test HEAD is **PENDING**; do not reuse the previous run `46421724036` as evidence for these changes.

Source review found that the form's module-level `mSelectedGroupIndex` was not reset when switching treatments. This could carry a selection from one treatment into another and allow a subsequent Update to address the wrong group position. It also allowed uncommitted group-control values to be discarded when switching treatments or pressing New.

Implemented in `Python/rehab_excel/patient_program_form_vba.py`:
- `GroupEditorHasUncommittedChanges()` detects edits to a selected group and unadded values.
- `RestoreTreatmentSelection()` returns the list selection to the current treatment when switching is blocked.
- `lstTreatments_Click` now blocks switching until Update/Add, preserves the single-row legacy draft save, and resets `mSelectedGroupIndex` before loading a different treatment.
- `cmdGroupNew_Click` blocks starting a new group while visible values remain uncommitted.

Added a source-contract regression test in `Tests/test_patient_program_form_vba.py` covering the comparison, selection restoration, index-reset ordering and New-action guard.

Commits:
- `7f593cdc874f8af3829dbb226fdb78ff25685738` — source guard and selection reset.
- `1e4236a58e6f08e9d768657bf5468c84c8a829b8` — Greek prompt correction.
- `63efbd2c8baf99990183c6c650f1f3495fad0723` — New-action guard.
- `442bac2dd5bcd7645d566476126f5827a1055342` — regression test.

This is source-level engineering only. No local pytest, new GitHub Actions result, native VBA compile, native UserForm interaction, workbook save, or patient-data write is claimed. The grouped transaction is still unwired and grouped Save remains disabled.

**Next mobile/cloud action:** verify exact-HEAD CI for `442bac2dd5bcd7645d566476126f5827a1055342`; then continue the transaction source review without repeating unrelated green tests.

**PC-only sequence remains unchanged:** after syncing the latest branch, (1) rerun the MASTER renderer disposable diagnostic using component-name delta; (2) run the isolated transaction-module install/save/close/read-only-reopen diagnostic; (3) run the five-output synthetic native transaction harness. Do not run the synthetic harness against H10. Only after all native gates pass may the form Save button be wired.

### 2026-11-30 — Grouped transaction and editor draft-safety hardening; exact-HEAD CI GREEN

Exact code/test HEAD: `4d240dc8e7248780994f6daa0dee5887e8375e28`. The branch tip is `783f7bb242df27abb6733cdb76ef180af15764d4`, one documentation-only commit after the tested code/test HEAD.

GitHub Actions run `46441830773` matches the exact code/test HEAD and completed SUCCESS, 4/4 jobs:
- Windows complete regression: **3,169 passed, 33 warnings**.
- Ubuntu complete regression: **3,169 passed, 30 warnings**.
- Windows synthetic safety: **233 passed**.
- Ubuntu synthetic safety: **233 passed**.

This supersedes the older 3,159 and 3,166 totals. The 233-test safety jobs are separate; they do not mean the native PatientProgramTransaction harness ran in Excel.

#### PatientProgramTransaction source hardening
The isolated module remains unwired. Before any mutation it now validates the resulting patient schedule by combining incoming SLOT rows with existing weekly rows in treatment partitions not being replaced, applying the 45-minute standard / 30-minute Ανακλινόμενο overlap rules. The parser rejects SLOT+CLEAR for the same treatment regardless of order. Multi-group legacy mirror readback also verifies the provider/name cell is blank.

Pre-commit rollback now restores and reads back formulas/values and formatting for all three affected projections: PATIENT_PLANNER, PROGRAM_WEEKLY_SLOTS and MASTER. It reports verified rollback only when all three readbacks succeed. After successful Save, it never claims rollback; if event-state cleanup still fails, the error says the workbook was saved and **do not retry**. Failed-Save crash durability remains unproven.

The synthetic native harness now defines seven separate XLSM outputs: single-group mirror, multi-group clear, ΕΦΑ repeated weekday/distinct clock, mixed SLOT+CLEAR, reversed CLEAR-then-SLOT rejection, incoming-vs-unchanged-partition overlap rejection, and forced post-write rollback. The harness is CI/source-contract covered but **has not been executed in native Excel**.

#### UserForm draft-state protection
The grouped editor now detects uncommitted selected-group changes and unadded values. It blocks treatment switching and New until Update/Add, restores the prior selection, and resets the shared group index. It also blocks switching the group-list selection while values differ from the stored group; when entering group mode from a single legacy row, it transfers the current draft before loading the group. Remove is blocked until visible edits/new values are committed.

The focused source-contract tests for group-list selection and Remove are included in the 3,169-test exact-HEAD regression. This is not native UserForm interaction evidence.

#### Remaining boundaries / next PC sequence
No native MASTER renderer diagnostic, transaction-module install/readback, VBA compile/execute, or seven-output native harness run has passed yet. Grouped Save remains disabled. Cross-patient therapist capacity/overlap, all-program-empty policy and failed-Save crash durability remain unresolved. DAILY_INPUT OPERATOR_RESOLUTION is a separate workstream.

Next PC sequence: (1) rerun MASTER renderer disposable install/readback diagnostic and inspect the component-name delta; (2) install the isolated transaction module to a separate fresh disposable output and verify Save/Close/ReadOnly-Reopen; (3) run the seven-output from-scratch synthetic native harness. Stop on any SAFETY_STOP. Only after these native gates pass may the form Save button be connected. See Master Guide §4.278.



## 2026-11-30 — Legacy-only PATIENT_PLANNER overlap guard added; CI pending

**Current code/test HEAD:** `ba722d602b245523951e710c98ddd5e87b174ef1` before this documentation refresh. The last exact-HEAD CI GREEN baseline is `4d240dc8e7248780994f6daa0dee5887e8375e28`, run `46441830773` (Windows 3,169 passed / 33 warnings; Ubuntu 3,169 passed / 30 warnings; synthetic safety 233 each). The newer code/test tree has not yet been confirmed GREEN; do not reuse that older run as evidence.

A source review found that native candidate overlap validation covered unchanged PROGRAM_WEEKLY_SLOTS rows but could omit an unchanged treatment represented only in legacy PATIENT_PLANNER cells. This matters because the production reader overlays weekly data per patient+treatment pair; other legacy treatment cells remain active.

Implemented:
- Native VBA candidate validation now combines incoming slots, unchanged weekly partitions, and legacy-only PATIENT_PLANNER schedules for treatments with no weekly rows.
- Blank day pattern and all Python-reader daily aliases (`Καθ/να`, `Καθημερινά`, `Καθημερινό`) expand Monday-Friday; legacy weekday aliases are normalized, including single-letter Δ and Π. The synthetic legacy-only fixture also seeds non-overlapping `Καθημερινά`, `Καθημερινό` and `Δ-Τρ-Τε-Πε-Π` schedules to exercise those parser branches natively.
- Missing source headers, invalid time/day values and missing required ΦΘ/robotic therapist fail closed.
- The combined 45/30-minute interval check still runs before the first workbook mutation.
- Added focused source-contract tests and a new native synthetic rejection case: a legacy-only daily ΦΘ at 08:00 must reject an incoming Tuesday Εργο at 08:30 before writes.

The synthetic native harness now defines **eight** exclusive XLSM outputs (the prior seven plus legacy-only overlap rejection). It has not been run in native Excel. No patient-care workbook was opened or modified. Grouped Save remains disabled and the transaction remains unwired.

Commits:
- `fc2c7fc5448b667ec51d14deb9a008e7f72e90c9` — native guard.
- `f88d4a7d1f2b29ff1d92897e262b700237c7350c` — transaction tests.
- `d5b71b8108a571b691c6a1c5300816f1d8e37e46` — synthetic native scenario.
- `54fc9743ff589d0b74fb0304155c2877cb42cb05` — fixture delimiters.
- `4fc7bd76145aa0340d2ea60fd942322d69389961` — daily-pattern fixture.
- `755cd8aeb9958e768ad565494ba62e5d45346e12` — harness source-contract test.
- `0964cacb26e3536bad70ce9e0854cf4e49a3a487` — assertion correction.
- `8723c2e08c13e23ea34f3e570933e1aeca27922e` — align all accepted daily aliases.
- `344e796b97821a5b4441cdc1655b25eb98e73a91` — extend the focused daily-alias source test.
- `dfaf439f05314609e1c958e0c56db5e65e4fa0dc` — expand native synthetic fixture to exercise all daily aliases and weekday tokens.
- `ba722d602b245523951e710c98ddd5e87b174ef1` — assert the expanded fixture contract.

**Next cloud/mobile action:** verify exact-HEAD CI for `ba722d...`. If it fails, fix only affected tests and do not rerun unrelated green suites.

**Next PC sequence:** unchanged in substance, but the synthetic native transaction harness now has eight outputs: (1) MASTER renderer disposable install/readback; (2) transaction-module install/readback on a separate fresh disposable; (3) run the eight-output synthetic harness from scratch. Preserve all outputs/logs and stop on SAFETY_STOP. Never run the synthetic harness against H10 or a patient-care workbook.

Cross-patient therapist capacity/overlap, all-program-empty policy, failed-Save crash durability and native UserForm interaction remain open. See Master Guide §4.279.

## 2026-11-30 — Legacy-only overlap test contract corrected; exact-HEAD CI GREEN

The first exact-HEAD run for the eight-output legacy-only overlap addition exposed one stale source-contract assertion in `Tests/test_patient_program_transaction_vba.py`: it expected `weeklyTreatments.Exists(legacyTreatment)`, while the VBA loop intentionally normalizes the loop item into `treatment` and keys the dictionary by `treatment`. The native VBA implementation itself was not changed in this correction. The test now asserts the actual loop (`For Each legacyTreatment In knownTreatments`) and the dictionary lookup (`Not weeklyTreatments.Exists(treatment)`).

Correction commit / exact code-test HEAD: `a3912e1c5f0acbf60fd1c6b547fa28050b65b3f3`.
GitHub Actions run `46450118539`: **4/4 SUCCESS**. Windows full regression: **3,176 passed / 30 warnings**. Ubuntu full regression: **3,176 passed / 28 warnings**. Synthetic safety: **233 passed** on Windows and **233 passed** on Ubuntu.

This GREEN result covers source/Python contracts and synthetic safety only. It does NOT run the eight-output native Excel harness, compile/execute the VBA transaction in native Excel, test native UserForm interaction, or authorize grouped Save. Grouped Save remains disabled and `PatientProgramTransaction` remains unwired. No patient-care workbook or patient data was opened or modified by this CI run.

The branch HEAD at this checkpoint is `a3912e1c5f0acbf60fd1c6b547fa28050b65b3f3`. Local PC HEAD remains unconfirmed. The next mobile-safe action is a focused source review of the transaction/parser and native harness contracts without rerunning the full GREEN suite. The next PC sequence remains: MASTER renderer disposable install/readback; isolated transaction-module install/save/close/read-only-reopen; then all eight synthetic-only native XLSM scenarios. Preserve outputs and stop on SAFETY_STOP. See Master Guide §4.279.

## 2026-11-30 — OPERATOR_RESOLUTION evidence artifact/reader added (source CI GREEN; non-authorizing)

Added `Python/rehab_excel/daily_input_operator_resolution.py` and `Tests/test_daily_input_operator_resolution.py`. The builder requires an explicit decision-record ID, explicit resolution mode (`automatic_accepted` or `manual_completed`), and the complete target-session set; it does not infer a decision from `DailyInputOperation.operator_resolution` alone. It binds the record to the exact operation ID/source digest/service date and pending inventory digest, validates the exact pending target set, and provides canonical JSON decode, exclusive evidence-root writer, and readback. A separate binding validator rechecks the reopened record against the exact prior operation, resolved operation and pending inventory.

The `OPERATOR_RESOLUTION` verifier contract scope now explicitly includes operation linkage, pending inventory digest, resolution mode and exact target set. Its implementation status remains **NOT_IMPLEMENTED**: the artifact self-digest proves integrity, not actor identity/authenticity or trusted verifier attestation. It does not authorize journal append, Apply/Restore or Gate 2. `REPLACEMENTS_REOPEN` has not yet been integrated to require/read this artifact; that is the next mobile-safe engineering step.

Exact code/test checkpoint: `88ccdc819bf37a404691e8547bc6b7d9b5f26825`. GitHub Actions run `46452119076`, 4/4 SUCCESS: Windows **3,193 passed / 31 warnings**, Ubuntu **3,193 passed / 28 warnings**, synthetic safety **233 passed** on each OS. Earlier intermediate commits in this implementation sequence had failing CI due test expectation and a literal escaped newline in the verifier contract; both were corrected before this exact-HEAD GREEN run. Do not treat those intermediate failures as the current status.

No native Excel or production workbook was opened or modified. No VBA or Gate 2 behavior changed. Grouped Patient Program remains separate: grouped Save disabled; eight-output native Excel harness still PC-only. Current next mobile action: integrate the operator-resolution artifact/reader into the `REPLACEMENTS_REOPEN` phase evidence flow and ensure both distinct evidence obligations are represented; do not mark OPERATOR_RESOLUTION as trusted or implemented. PC-only grouped Patient Program gates remain unchanged.

## 2026-11-30 — OPERATOR_RESOLUTION integrated into REPLACEMENTS_REOPEN adapter (source CI GREEN; report-only)

Updated `Python/rehab_excel/daily_input_replacements_reopen_phase_adapter.py` to require an existing `operator_resolution_path` inside the evidence root. Before native capture, it reads the canonical operator-resolution artifact and calls `validate_operator_resolution_binding` against the exact prior `PENDING_OPERATOR_DECISION` operation, resolved operation and exact pending inventory. After native capture it rechecks the operator artifact SHA-256, in addition to the existing workbook and inventory checks.

The adapter now persists a separate `OPERATOR_RESOLUTION` phase report alongside the `REPLACEMENTS_REOPEN` report. The operator report is deliberately `INDETERMINATE`, because actor authentication/trusted attestation is not implemented. Both reports are report-only and non-authorizing. The existing phase validator must continue rejecting these reports as positive phase obligations: OPERATOR_RESOLUTION is `NOT_IMPLEMENTED`, and REPLACEMENTS_REOPEN is `REPORT_ADAPTER_ONLY`. The paired report IDs must be distinct; output paths are checked for root containment/collisions; failure cleanup removes only newly created reports/evidence, never the input operator-resolution artifact.

Focused tests now cover the valid paired artifact/report flow, INDETERMINATE non-authorization, missing operator artifact before native capture, forged inventory binding, artifact mutation during native capture, and duplicate report IDs.

Exact code/test HEAD `740875cd34d1ea8cebf9a0cf7dee426a9d4079a8`; GitHub Actions run `46455405424`, 4/4 SUCCESS: Windows **3,197 passed / 29 warnings**, Ubuntu **3,197 passed / 31 warnings**, synthetic safety **233 passed** on each OS.

Acceptance boundary: this is Python/source CI with native-capture mocked by synthetic tests. It is not native Excel execution, trusted operator authentication, phase receipt/journal integration, or permission to append a phase, Apply/Restore, or open Gate 2. No patient-care workbook or production data was opened or modified. Grouped Patient Program remains separate: grouped Save disabled and its eight-output native Excel harness remains PC-only.

Next mobile-safe review: inspect the full phase receipt/lifecycle handoff to confirm both separate reports are carried forward without collapsing INDETERMINATE into VERIFIED. PC-only work remains unchanged: MASTER renderer disposable readback, isolated PatientProgramTransaction install/save/close/read-only-reopen, then all eight synthetic-only native XLSM scenarios. Local PC HEAD is unconfirmed.

## 2026-11-30 — Receipt guard: INDETERMINATE cannot become a success receipt

Added a focused regression in `Tests/test_daily_input_transaction_receipt.py`: an OPERATOR_RESOLUTION evidence item marked `INDETERMINATE` is rejected by `create_transaction_receipt` with `Only VERIFIED evidence can have a success receipt`. This preserves the existing receipt invariant. Do not loosen the receipt codec or translate an INDETERMINATE operator report into VERIFIED merely to satisfy the two-obligation transition.

Exact code/test HEAD `f890a0d312c1686beb24e36da5edc0b76fba3982`; GitHub Actions run `46456086835`, 4/4 SUCCESS: Windows **3,198 passed / 29 warnings**, Ubuntu **3,198 passed / 31 warnings**, synthetic safety **233 passed** on each OS.

The next mobile-safe step is a read-only review of the transaction receipt/lifecycle handoff: establish how multiple evidence receipts for the same transition are chained and where the trusted verifier registry/attestation is sourced. Keep OPERATOR_RESOLUTION non-authorizing until a real trusted verifier exists. No receipt is being minted for the current INDETERMINATE report. No journal append, Apply/Restore, Gate 2 or production workbook changes.

## 2026-11-30 — Complete multi-evidence receipt bundle structural validator GREEN

Added `validate_transition_receipt_bundle()` in `daily_input_transaction_receipt.py`. It derives the full evidence obligation tuple from the lifecycle transition and requires exactly one receipt per obligation, in canonical policy order. It enforces unique receipt IDs and artifact locators, binds each receipt to the exact operation/revision and verifier label, chains each receipt to the previous receipt digest, and hashes every exact evidence artifact under the evidence root.

For `PENDING_OPERATOR_DECISION -> REPLACEMENTS_RESOLVED`, the chain order is OPERATOR_RESOLUTION then REPLACEMENTS_REOPEN. Synthetic tests reject missing/extra, reordered/duplicate, broken predecessor and changed evidence bytes.

Exact code/test HEAD `b57d36f04e30579cc7464d3490eea7a56f10e7af`; CI run `46461929505`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety 233 passed per OS.

Boundary: structural receipt-bundle integrity only, not verifier authenticity or journal/Apply authorization. The passed verifier registry must still originate from a future independently trusted build manifest. OPERATOR_RESOLUTION is still INDETERMINATE / NOT_IMPLEMENTED; REPLACEMENTS_REOPEN is REPORT_ADAPTER_ONLY. No production workbook touched.

Next mobile-safe review: inspect the trust-boundary design and determine which trust-provider deployment facts are already fixed versus which require an explicit administrator decision. Do not select key custody, create keys or implement a self-trusting signer without that decision. PC-only native Excel tasks remain unchanged.

## 2026-11-30 — Trusted verifier deployment decision boundary reviewed

Read `DAILY_INPUT_TRUSTED_VERIFIER_ATTESTATION_DESIGN_20261125.md` and the current attestation parser/tests. The attestation parser is only a strict untrusted-claim decoder; `require_trusted_verifier_attestation()` deliberately always denies, including a syntactically valid claim matching the report. Current registry is 5 REPORT_ADAPTER_ONLY and 5 NOT_IMPLEMENTED; none is IMPLEMENTED.

The structural multi-evidence receipt bundle validator does not authenticate the supplied verifier registry, report producer or receipt creator. It does not close the trust boundary.

Administrator decisions still required before production signing: (1) trust-root/key custody, (2) verifier release approval and externally pinned build provenance, (3) separation of operator/verifier/signer duties, (4) trusted clock, expiry, revocation/rotation, replay/offline/recovery policy, and (5) Windows deployment permissions, audit and evidence retention. No keys generated, no custody option selected, no signer implementation started.

Safe next mobile step: audit journal-to-receipt persistence/recovery and identify exactly how a journal revision would reference its complete receipt bundle, without changing the journal schema or introducing a write path. This is a separate structural gap: current journal rows contain operation state and checksum but no receipt-bundle digest/link. Any schema change needs its own design and tests. PC-only native Excel tasks remain unchanged.

## 2026-11-30 — Journal-to-receipt linkage gap confirmed (read-only audit)

Inspected `daily_input_journal.py`, `daily_input_journal_sheet.py`, `daily_input_journal_vba.py` and `prepare_daily_input_journal_transition.py`.

Confirmed: journal schema remains five columns (OperationID, Revision, Phase, PayloadSHA256, Payload); its payload has no receipt ID/digest/bundle digest. `append_native_operation_revision()` only stages one row without saving and expects a larger rollback-aware transaction. VBA currently implements only PREPARED persistence/readback, and `DailyInputJournalApplyEnabled()` remains False. The transition tool emits `TRANSITION_PROPOSAL_ONLY` with required evidence kinds, not receipts or a write. No receipt orchestrator, durable receipt store, journal pointer or crash-recovery executor was found in the inspected path.

A receipt bundle can now be structurally validated against the candidate operation, but the journal cannot identify the exact bundle committed for that revision. Do not call this journal-integrated or operationally durable proof.

Future design must choose either a journal payload/schema extension containing the receipt-bundle digest, or a separately protected append-only receipt index with an equally strong binding from each journal revision to one exact bundle. A sidecar with only matching operation ID/revision is insufficient. Crash windows (evidence/no receipt; receipt/no journal; journal/no completed readback; journal phase/evidence missing or changed) remain design-only and must fail closed. No schema, VBA, workbook, writer or Apply gate change was made.

Next mobile-safe step: draft the non-mutating linkage proposal and crash-state transition table, then review the consequences before any schema change. Production trust/key decisions remain separate administrator gates.

## 2026-11-30 — Receipt-to-journal linkage and crash recovery proposal completed (design only)

Created `Documentation/DAILY_INPUT_RECEIPT_JOURNAL_LINKAGE_AND_RECOVERY_PROPOSAL_20261130.md`. It records the inspected current architecture, compares journal-payload pointer vs separate receipt-index options, proposes a bundle manifest and journal pointer fields, defines legacy-history/migration boundaries, gives the persistence order, and enumerates crash states with fail-closed recovery actions.

No journal schema, VBA, receipt writer/store, signer, workbook or Apply/Restore path was changed. The document recommends Option A (journal payload containing bundle locator + digest) for design review only; it is NOT approved or implemented. PREPARED revision 0 must also be covered before any future business mutation.

Exact code/test baseline before the proposal: `b57d36f04e30579cc7464d3490eea7a56f10e7af`; exact CI run `46461929505`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety 233 per OS. Current documentation/code branch HEAD before this proposal was `b15c5cc037005f365e791756eacaa688dac81e10`, run `46462910961`, 4/4 SUCCESS: Windows 3,203 passed / 30 warnings; Ubuntu 3,203 passed / 28 warnings; synthetic safety jobs both SUCCESS. The proposal itself is documentation-only; verify its exact HEAD workflow before using it as current CI evidence.

Next mobile-safe step: review the proposal's bundle manifest and journal payload v2 fields for completeness, especially PREPARED revision 0, legacy history and competing/orphan bundles. Do not implement the schema or select a production trust root without the explicit design/deployment decisions listed in the proposal. PC-only native Excel tasks remain unchanged.

### Documentation proposal verification

Proposal/documentation branch HEAD `6443c4d9e0c1f67cade14c1f567e8f006152bd8e`; GitHub Actions run `46463880279`, 4/4 SUCCESS: Windows **3,203 passed / 30 warnings**, Ubuntu **3,203 passed / 28 warnings**, synthetic safety jobs both SUCCESS. The code/test baseline remains `b57d36f04e30579cc7464d3490eea7a56f10e7af`; the proposal added documentation only.

### 2026-11-30 proposal review addendum

A second source review identified two required design details now incorporated into the proposal:
- PREPARED revision 0 is a genesis case. The ordinary transition bundle validator requires a previous operation and cannot validate PREPARED; a dedicated PREPARED_SNAPSHOT-only bundle validator is required, with null prior receipt/bundle links.
- Current receipt v1 does not bind the phase-report digest/locator or attestation claim digest/locator. Future receipt v2 must bind both and cross-check receipt -> report -> evidence and attestation -> exact report. The current bundle validator is intentionally structural and does not call the phase-report positive validator or trusted-attestation boundary.

The proposal was updated at commit `2177337cd3874ff93039a8e7d3a311d2b5eae2a5`. This remains documentation-only. No schema, code, tests, VBA, workbook or write path changed. Next mobile step: review these new requirements and confirm the genesis/receipt-v2 design before any implementation. All trust-provider and administrator decisions remain open.

### Proposal refinement CI confirmation

Proposal-refinement exact HEAD `070ea2bc3206bed004aabb80618d9a3e8c68a052`; GitHub Actions run `46464712652`, 4/4 SUCCESS: Windows **3,203 passed / 30 warnings**, Ubuntu **3,203 passed / 28 warnings**, synthetic safety jobs both SUCCESS. The refinement changed documentation only; code/test baseline remains `b57d36f04e30579cc7464d3490eea7a56f10e7af`.


## 2026-11-30 — Patient Program native module gates GREEN; eight-output synthetic harness next

Both independent native module installation/readback gates have passed on the operator's PC. MASTER renderer output: `H10_MASTER_FINAL_NATIVE_20261130_230549.xlsm` (66 unrelated VBA components preserved; 67 after reopen). PatientProgramTransaction output: `H10_TRANSACTION_NATIVE_RETRY_20261130_231752.xlsm` (67 unrelated components preserved; 68 after reopen). Both source workbooks remained unchanged, macros were disabled during provisioning, and no patient data or grouped transaction execution occurred.

Exact executable code/test HEAD `bca66cd6bcf54b0154f6c7d6a638f10d8b481e49`, Actions run `46514246217`: 4/4 SUCCESS; Windows 3,207 passed / 29 warnings; Ubuntu 3,207 passed / 31 warnings; synthetic safety 233 per OS.

**Next PC action:** after closing all Excel windows and syncing the latest branch, run only `Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`. The harness builds eight synthetic XLSM candidates from scratch using fictional IDs and does not accept/open any source workbook. It executes transactions only in those isolated synthetic files, then saves/closes/reopens read-only and verifies all scenarios. Preserve all eight outputs and the complete log. Stop on any SAFETY_STOP.

Grouped Save remains unwired/disabled. Do not repeat the two module install/readback gates or the full regression. No patient-care workbook transaction is authorized; UserForm interaction, cross-patient therapist capacity, all-program-empty policy and failed-Save crash durability remain open.


## 2026-11-30 — Numeric Excel time serial correction; exact HEAD CI GREEN; synthetic native harness next

Current branch HEAD: `d4ef34ee7ae889c547e7f41eedc12c39631ca244`. GitHub Actions run `46522096891` completed **4/4 SUCCESS**. Full regression: Windows 3,208 passed / 30 warnings; Ubuntu 3,208 passed / 28 warnings. Synthetic safety passed on both operating systems.

The runtime investigation began after Excel exposed `PROGRAM_WEEKLY_SLOTS` time 08:00 as a numeric `Double` (`0.333333333333333`) while VBA `IsDate` returned False. `PatientProgramTransaction` already accepted numeric serials for weekly-row validation and coercion; the remaining legacy `PATIENT_PLANNER` mirror readback still used `IsDate` and raw formatting. It now uses `TxIsValidTimeValue` and `TxCoerceTimeValue`. A source-contract assertion initially failed because it matched `TimeValue(rawTime)` as a substring inside `TxIsValidTimeValue(rawTime)`; the test now uses a token-boundary regex and asserts the exact continued `Or _` condition. No patient-care workbook was opened or modified for this correction.

Both native module install/readback gates remain GREEN and must not be repeated. The next PC action is the eight-output from-scratch native synthetic transaction harness:

`python Python/tools/diagnose_patient_program_transaction_synthetic_native.py --output-dir <fresh Excel/previews folder>`

Close every Excel window first. Use a new timestamped output folder, preserve all eight synthetic XLSM outputs and the complete log, and stop on any `SAFETY STOP` or nonzero exit. The harness creates all workbooks from scratch with fictional IDs, accepts no source workbook, and executes the transaction only in those synthetic files. It performs Save/Close/ReadOnly-Reopen verification for the success, rejection and rollback cases. Do not repeat module install/readback or full regression. Grouped Save remains unwired/disabled; no patient-care transaction, UserForm operational acceptance, Gate 2 or Apply/Restore is authorized.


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


## 2026-12-01 — Capacity semantics clarification (source-backed)

H10/H9 source review confirms that a therapist's clock-slot capacity is not the same metric as sessions or unique patients. Legal shared slots can produce multiple sessions/patients in one occupied time. The typical six-slot ceiling is not a universal configured capacity; missing capacity is unverified. Historical aggregate approved-exception counts do not authorize a new recurring shared slot. Any recurring exception needs exact source-bound authorization. See Master Guide §4.290-A. No code or workbook changes were made.


## 2026-12-01 — Failed-Save durability and all-program-empty gates clarified

Source review confirms the VBA transaction restores three projections only in memory on a caught pre-commit error; it does not persist the restored snapshot after a failed Save and cannot handle process termination. This is not crash-durable rollback. Master Guide §4.290-B records the minimum preimage, commit verification, recovery and fault-injection requirements. CLEAR-only / zero-SLOT remains deliberately rejected; removing all treatment assignments, ending a programme, and deleting/archiving a patient are distinct business actions and must not be conflated. No implementation or workbook change was made.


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


## 2026-12-01 — Live HEAD and provider ownership reconciliation

Live branch HEAD `5776c3b75a26602379e8f23840135dafc33a4e64`. Executable code/test HEAD `6b6f6953c29fbb0fb3d764633f145f128a62cc27`, exact run `46692391925` 4/4 SUCCESS. Documentation-only live HEAD run `46692575785` 4/4 SUCCESS. Test count for corrected HEAD was not extracted; do not reuse the pre-correction 3,216 figure.

Read-only review identified a source-contract split: automatic solver ownership is ΦΘ only; persisted grouped weekly storage requires provider for ΦΘ and Robot; Robot's persisted provider reservation meaning remains unresolved. Optional Εργο/Λογο/Ψυχ names are display metadata. The generic interval helper does not filter resource roles or construct the effective schedule. See Master Guide §4.294 and `PROVIDER_ROLE_CONTRACT_RECONCILIATION_20261201.md`.

No code, tests, VBA, workbook or patient data changed. Do not wire cross-patient validation or enable Grouped Save until Robot resource semantics and exact shared-slot authorization are decided. PC next: safe tracked-only fast-forward with untracked path-collision check, then only the eight-output synthetic native harness in a fresh directory with Excel closed. Preserve all outputs/logs. No crash-durable rollback claim, Gate 2, Apply/Restore or patient-care transaction.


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


## 2026-12-01 — Diagnostic wrapper focused tests reported GREEN

Operator reported `59 passed in 3.46s` and `DIAGNOSTIC_WRAPPER_TESTS=GREEN`. The result is recorded in `Documentation/DIOMIL_OPERATOR_CHECKPOINT_GROUPED_NATIVE_20261201.md`. The supplied console excerpt did not include local HEAD, exact command or test-file list; do not infer them. This is focused Python diagnostic-wrapper evidence only, not native eight-case transaction acceptance. Before the next native run, verify the wrapper source exists at the synchronized live code/test HEAD. Keep Grouped Save disabled.

### 2026-12-06 — THERAPIST_DAILY ledger-control native ownership GREEN (scoped)

Operator PC ran `Python/tools/diagnose_therapist_daily_ledger_controls_native.py`: `THERAPIST_DAILY_LEDGER_NATIVE=GREEN`, exit 0, `LEDGER_SOURCE_MATCH=YES`, `EMPTY_LEDGER_NOOP=YES`, `FOREIGN_CONTROLS_PRESERVED=YES`, `PROGRAM_CELLS_PRESERVED=YES`, `SAVE_CLOSE_REOPEN=YES`; no existing workbook opened and no Restore/Apply invoked. Synthetic evidence: `Excel/previews/DIOMIL_THERAPIST_LEDGER_ACCEPTANCE_20261206_174437_538`. It verifies the modern in-place ledger renderer's empty-ledger no-op, selective control refresh, foreign controls/OnAction and schedule sentinel preservation, plus Save/Close/ReadOnly-Reopen persistence. It does not identify the ledger schema/module in the current demo, prove the legacy A:S bridge path, verify five-sheet Restore copy ownership, or authorize operational Restore/Apply. Supporting D01.1 evidence only; D01.1 remains IN_PROGRESS and the tracker remains 8/72 accepted.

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


## 2026-12-09 — V5 preflight GREEN and GitHub connector write restored

**Operator-PC acceptance evidence after the earlier V5 checkpoint:** The private candidate `%USERPROFILE%\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm` passed the production `assert_clean_native_demo_shell` read-only intake gate: `H10_V5_DEMO_SHELL_PREFLIGHT=GREEN`, `PREFLIGHT_EXIT_CODE=0`. The false-positive handling of 549 formula-only PATIENTS template rows was corrected in the intake inventory and demo-shell guard. Focused Python suites passed 3/3 for each correction; the PATIENTS header contract uses the operator-approved **Μολυσματικός** (not Λοιμώδης). Operator committed and pushed the changes to branch `work/afternoon-medical-scope-20261115`, HEAD `456a37ec` (includes earlier `2d95519b`).

**ChatGPT GitHub connector access:** Following operator-initiated **Reconnect** and email verification, repository permissions queried from the connected GitHub app changed from read-only (`pull=true,push=false`) to `pull=true,push=true,admin=true` on `diomil73/EKA-REHAB-TIMETABLE`. This authorizes attempting direct GitHub documentation/code updates from ChatGPT during mobile sessions; the first successful connector write should be verified with its resulting commit SHA, not inferred from permission flags alone. Avoid disconnect/uninstall while the connection works. Use the actual operator-PC Git synchronization only when needed for native Excel or Windows tests.

**Still open:** Candidate privacy acceptance **NO**, operational acceptance **NO**, D01.1 **IN_PROGRESS**, accepted count **8/72**. Next technical proof: controlled read-only VBA component/modern A:L ledger **module identity** check on the V5 candidate, with macros disabled. The private demo seed inherits the ledger; do not activate legacy A:S Restore or live Apply/Restore. Keep private XLSM and patient records outside GitHub. Do not rerun prior GREEN V5 build, independent audit, or intake preflight absent changes.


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


### 2026-12-10 — Mobile continuation: V5 deep privacy audit contract committed

- Source-only contract created and read back: `Documentation/DIOMIL_H10_V5_DEEP_PRIVACY_AUDIT_CONTRACT_20261210.md`; commit `84fcaf570f8d5b07ca9c2e19b932342265e0d635`. It defines package-wide inventory, fail-closed handling of binary/unknown/unsafe members, no-clinical-content diagnostic output, fictional synthetic negative tests, and explicit privacy-review boundary.
- **No new private-workbook test was executed.** The existing V5 module identity diagnostic remains the **first PC-only pending gate**. Source CI at `0548df3b` remains the last documented 4/4 SUCCESS for that diagnostic; today's documentation commit is not a new CI verification of implementation.
- Next MOBILE-safe work: inspect existing privacy tools and implement/review only an independent fictional-tested scanner within the contract. Do not copy real source/private V5 into GitHub. Next PC action stays the one already prescribed `diagnose_h10_v5_ledger_module_readonly.py` read-only/no-macro run.
- Acceptance unchanged: **8/72**, `D01.1=IN_PROGRESS / NOT PASSED`, `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO`. No Restore/Apply/Grouped Save/clinical writes; do not repeat already GREEN controls.


### 2026-12-10 — Mobile source implementation: V5 deep-package structural inventory STAGED

- Created `Python/tools/inspect_h10_v5_deep_package_readonly.py` and `Tests/test_h10_v5_deep_package_readonly.py` through the GitHub connector, commits `33510701574b9f99031679f31c805d7e24c32abc` and `bd75d33e736e1ffa43424980255597ee1bea64d4`. Follow-up handle-lifetime fix `794ebcf8e6bd1640f79cf02c3a192432f30b6f1d`.
- The current implementation is a **read-only OPC/ZIP structural inventory prototype**, not a comprehensive personal-data scanner: it enumerates parts by risk category, parses XML, checks ZIP integrity, disallows path traversal/duplicate names/unsafe sizes, checks input hash stability and returns `REVIEW_REQUIRED` (never `PRIVACY_ACCEPTANCE=YES`). The source/test code uses fictional fixture content only. Unsupported binary/opaque data remain private-review blockers.
- **VERIFICATION STATUS: STAGED, NOT GREEN**. New focused synthetic tests have not been operator-run and no final exact-HEAD full CI green has been observed. GitHub Actions run `48571751713` was seen in progress for test commit `bd75d33e`, preceding the handle-lifetime fix. Inspect latest exact-HEAD CI, fix failures without weakening safety, and run only focused tests if needed. Do not call this a passed V5 privacy audit.
- **First PC gate remains unchanged**: read-only macro-disabled native module identity diagnostic on the private V5, after guarded sync. The new structural inventory must not be used as evidence of clearance and should be expanded/reviewed against `DIOMIL_H10_V5_DEEP_PRIVACY_AUDIT_CONTRACT_20261210.md` before any private candidate invocation.
- Accepted count remains **8/72**, `D01.1=IN_PROGRESS / NOT PASSED`, `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO`. No source H10/private V5 workbook uploaded, opened, edited, or saved. Grouped Save/Restore/Apply/clinical writes stay disabled.


### 2026-12-10 — Windows-only synthetic ZIP fixture failure corrected; latest CI pending

- Original deep-package inventory synthetic test commit `bd75d33e`, run `48571751713`: Ubuntu full regression and both synthetic safety jobs SUCCESS, Windows full regression **1 failed / 3511 passed**. Failure was `test_unsafe_member_rejected[xl\\private.xml]`: Python ZIP fixture writing normalizes backslashes on Windows, so the resulting archive no longer contains the intentionally unsafe member. This is a **test-fixture portability error**, not evidence that the actual `_safe_member` rule accepts backslashes.
- Next source commit `794ebcf8` closed the SHA pre-scan file handle deterministically. Its run `48571834217` also had Windows full regression FAILURE and the other 3 jobs SUCCESS: it predates the test correction.
- Corrected only `Tests/test_h10_v5_deep_package_readonly.py` at commit `510cf4249e1c17e50b7448716b23eb873bc24e82`. Integration tests still cover actual ZIP archive member traversal, while the Windows-normalized backslash case is now tested against `_safe_member` directly. No production guard was weakened, no XLSM touched. Exact-head run **48572172986 was IN_PROGRESS when last inspected**. Require all four jobs SUCCESS before declaring this source delta CI GREEN; retain full failure details if red.
- Current tool remains an **inventory** with `REVIEW_REQUIRED`, not a content sanitizer, not exhaustive private-data detection and not privacy acceptance. Keep the first native PC step as the existing read-only `modDailyChangeLedger` identity diagnostic. Accepted **8/72**, D01.1 IN_PROGRESS, privacy/operational acceptance NO. Do not rerun previous already-green V5 audits or the ledger native worker suites.


### 2026-12-10 — V5 deep-package CI 4/4 SUCCESS, private-root confinement STAGED

- Exact executable commit `510cf4249e1c17e50b7448716b23eb873bc24e82`, GitHub Actions run `48572172986`, **all four jobs SUCCESS** (full regression Windows/Ubuntu; synthetic safety Windows/Ubuntu). This closes the Windows synthetic backslash ZIP-fixture portability correction at its exact scope. The structural OPC package inventory is source/CI GREEN for that commit, **not** private-workbook privacy clearance.
- Subsequent **new scope** added private-root input confinement at code commit `5f9349652460976c8944c9f79c81a3375b042124`, with synthetic CLI tests at `f448abf93a5ddd9f580b230a2afc4c1f2dd905b0`. The `inspect_h10_v5_deep_package_readonly.py` CLI now requires both `--workbook` and `--private-root`; it rejects out-of-root files, invalid roots and repository-root input, reporting sanitized reason codes. Existing module identity diagnostic is unchanged. **This newer private-root delta is STAGED, pending exact-head CI verification**; do not inherit prior GREEN status.
- Safety: no actual private V5 executed or edited, no personal data uploaded. Scanner is still an OPC structural inventory only, returns `REVIEW_REQUIRED` and `PRIVACY_ACCEPTANCE=NO`, not a content sanitizer or full privacy approval. Before ever running it locally, complete the source review of remaining binary/relationship and sensitive-content risks. First PC diagnostic remains the prior approved read-only no-macro `modDailyChangeLedger` identity check, not this new inventory.
- Official tracker stays **8/72 accepted**, D01.1 IN_PROGRESS / NOT PASSED, privacy and operational acceptance NO. No Grouped Save/Restore/Apply/clinical writes; do not repeat already-green workbook checks.


### 2026-12-10 — Mobile continuation: private-root CI failure corrected; OPC relationship validation STAGED

- Previous run `48572511076` finished **RED**, with both Windows/Ubuntu full regressions failing while both synthetic safety jobs succeeded. Ubuntu failure was `test_invalid_xml_rejected_without_printing_contents` calling the CLI without newly required `--private-root`. This was a stale synthetic caller, not justification to remove the private-root restriction.
- Updated the exact synthetic call at `Tests/test_h10_v5_deep_package_readonly.py`, commit `4dfb0bbeec93743ac0d635a72f4abeb174a26105`. No production workbook or CLI security restriction relaxed.
- Added first-pass internal OPC relationship target validation at `Python/tools/inspect_h10_v5_deep_package_readonly.py`, commit `c1603a2aecf889fad6956a38212dd09365a75cb8`. The scanner checks relationship source-part existence, unique relationship IDs, resolves internal relative/absolute package targets with traversal guards and detects missing targets; external links remain review items, not privacy clearance. Added synthetic valid, missing, escaping, external and orphan-source cases at `Tests/test_h10_v5_deep_package_readonly.py`, commit `c43ef6233e506e94832f84ef79ea608f9d70dd32`.
- **LATEST VERIFICATION STATUS: STAGED, NOT GREEN**. Exact-code/test GitHub Actions run `48572851515` was queued at inspection. Check all four jobs and fix any failure without removing fail-closed behavior; do not infer acceptance from the older 4/4 GREEN run `48572172986`, which predates these changes.
- This is still a structural inventory, not a fully validated OPC parser or personal-data scanner. Before private V5 usage, review complete relationship semantics, nonstandard/opaque content handling and output redaction, and separately establish strong clinical privacy clearance. `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO`.
- PC-first action is unchanged: read-only, macro-disabled embedded `modDailyChangeLedger` module identity diagnostic on the private V5; not the new inventory. Official acceptance **8/72**, D01.1 IN_PROGRESS / NOT PASSED. No Restore/Apply/Grouped Save/clinical writes; keep all private XLSM outside public GitHub.


### 2026-12-10 — OPC relationship validator exact-head 4/4 CI GREEN (mobile)

- GitHub Actions run `48572851515` for executable source/test checkpoint `c43ef6233e506e94832f84ef79ea608f9d70dd32` completed **4/4 SUCCESS**: Windows and Ubuntu full Python regression and both OS synthetic safety jobs. This closes the isolated source-CI verification of mandatory `--private-root` and initial internal OPC relationship source/target checks. No need to rerun this unchanged CI/suite.
- Read-back and updated `Documentation/DIOMIL_H10_V5_DEEP_PRIVACY_AUDIT_CONTRACT_20261210.md` at commit `397de6fa36bb84210de0b5bbdb842bd70fcf66ba` with precise unclosed privacy coverage: XML text/attribute/caches are not screened for all identifiers, VBA/OLE/media opaque, orphan/complete relationship graph not proven, explicit private-root is not authenticated, and `REVIEW_REQUIRED` is not privacy acceptance.
- **Next mobile-safe source work**: build an isolated, synthetic-only textual surface findings layer reporting redacted counts; test it against fictional markers, malformed parts and non-disclosure. Separate this evidence from the already-GREEN structural inventory and from the PC-only embedded module identity diagnostic.
- **Next PC-only action unchanged and PENDING**: guarded Git sync then read-only macros-disabled `diagnose_h10_v5_ledger_module_readonly.py` against the V5 candidate under the private operator directory. Do not execute the incomplete package scanner as a privacy-release gate yet.
- Official acceptance stays **8/72**, D01.1 IN_PROGRESS / NOT PASSED, PRIVACY_ACCEPTANCE=NO, OPERATIONAL_ACCEPTANCE=NO; no Restore/Apply/Grouped Save/clinical writes; private source and V5 remain off GitHub.


### 2026-12-10 — Redacted XML contact-pattern scan added; exact-head CI pending

- Added XML text/attribute/tail scan for email and phone-like patterns, returning aggregate hit counts only; scans relationship XML as well. Added synthetic fictional-token, email, phone, attribute and relationship-target tests. Commits: `8303e7a8`, `0433017d`, `751382d5`, `4a8273b7`.
- This is a limited heuristic only: does not detect names, national identifiers, arbitrary clinical prose, OCR/image content, binary VBA/OLE, or obfuscated data; phone-like regex can false-positive. It cannot grant privacy clearance and output remains `REVIEW_REQUIRED`.
- CI run `48575065784` was started at an earlier test commit, not the latest combined source/test head. Last checked: Ubuntu full regression + Ubuntu synthetic safety SUCCESS; Windows full regression + Windows synthetic safety IN_PROGRESS. No confirmed exact-head CI for commits after `751382d5`; latest test commit `4a8273b7`. Check completion and ensure CI validates latest combined code before calling GREEN.
- Contract limitations and exact verification state recorded at `DIOMIL_H10_V5_DEEP_PRIVACY_AUDIT_CONTRACT_20261210.md`, commit `7e09faae6e6cc81be561767b6883ac1dcc18648a`.
- Official acceptance unchanged: **8/72**, D01.1 IN_PROGRESS / NOT PASSED, PRIVACY_ACCEPTANCE=NO, OPERATIONAL_ACCEPTANCE=NO. No private V5/source workbook in GitHub; no macro execution, workbook saves, Restore/Apply/Grouped Save or clinical writes. PC-first pending action remains read-only macro-disabled `modDailyChangeLedger` identity diagnostic.


### 2026-12-10 — XML contact scan verified; possible identifier-shape heuristic added

- Confirmed GitHub Actions run `48575185049` for test commit `4a8273b794cbb72f5f902e46363fd0774fc71cde`: **4/4 SUCCESS** (Windows/Ubuntu full regression and Windows/Ubuntu synthetic safety). This verifies XML text/attribute/tail scanning of email and phone-like patterns, including relationship XML, and the synthetic privacy non-disclosure assertions.
- New incremental heuristic flags possible 9-digit and 11-digit numeric identifier shapes in XML text/attributes/tails. Source commit `55ecd4473296f277f7dc7c57abcc67966ea5e148`; synthetic 9/11 digit tests commit `a5892ce3d84ef7cbd72bd43a5eafa96953a9e956`. These shapes are **not validated Greek AFM/AMKA checks**; they are broad candidate patterns with false positives. Do not label findings as confirmed identifiers.
- Latest change CI status: no workflow run was returned yet for exact test HEAD `a5892ce3...`. Must verify exact-head CI before GREEN.
- Coverage still excludes name recognition, arbitrary clinical language, OCR/image/media, opaque binary/VBA/OLE and obfuscation. Tool remains `REVIEW_REQUIRED`, never privacy clearance. PC-only first action remains the approved read-only, macros-disabled `modDailyChangeLedger` identity diagnostic. Acceptance remains **8/72**, D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


### 2026-12-10 — Numeric identifier heuristic CI failure diagnosed and corrected

- Run `48577698552` completed **RED**: Ubuntu full regression failed and Windows full regression also failed; both synthetic safety jobs SUCCESS. Ubuntu log pinpointed `NameError: IDENTIFIER_PATTERN is not defined` from the XML scanner, causing 18 focused scanner failures and cascading suite failures. This was an implementation omission; do not report the numeric identifier heuristic as passed.
- Added the missing compiled 9/11-digit candidate regex at code commit `11e0443aecd2dad5b2210a968f9ba1907e80152c`; added boundary tests ensuring longer 10/12-digit numbers do not match at test commit `96be2ee5ae9281a0478b089e0f09cfe869fcdb31`. No safety rule was weakened.
- **Latest exact test HEAD CI not yet visible/confirmed** at checkpoint. Must obtain a fresh workflow run and verify all four jobs. Prior email/phone XML scanner CI `48575185049` remains GREEN for its earlier source/test scope only.
- Numeric patterns are broad possible-shape candidates, not validated AFM/AMKA checks and can false-positive. Scanner remains `REVIEW_REQUIRED`, never privacy acceptance. Coverage still excludes names, arbitrary clinical language, OCR/images and opaque VBA/OLE. PC-first pending action unchanged: read-only macros-disabled `modDailyChangeLedger` identity diagnostic. Acceptance remains **8/72**, D01.1 IN_PROGRESS / NOT PASSED, privacy/operational acceptance NO.


### 2026-12-10 — Follow-up diagnosis: numeric heuristic overmatch; phone regex narrowed, CI pending

- Exact run `48578049510` for test HEAD `96be2ee5...` completed **RED**: both full regression jobs failed; both synthetic safety jobs SUCCESS. Ubuntu reported exactly two failures in the new boundary test: 10-digit and 12-digit continuous numbers were being matched by the broad phone heuristic, even though the 9/11-digit identifier boundaries themselves were correct.
- Narrowed `PHONE_PATTERN` to international-prefix numbers or visibly separated digit groups, so unseparated 10/12-digit values are no longer misclassified as phone-like. Code commits: `b1cf2aa660b4f55286316d445cf15a827d51deff` (initial restriction) and `6742f1c959007117bdca42fc639e2571e10daffb` (verified correct Python raw-regex escaping by reading source back).
- **No CI run yet visible** for exact code HEAD `6742f1c9...`; no claim of pass. The previous missing-pattern NameError was fixed at `11e0443a`, but that run still failed on the phone-pattern overmatch. Need CI to validate the current combined HEAD and both OSes.
- Numeric patterns are broad possible-shape candidates, not validated AFM/AMKA checks. Scanner remains `REVIEW_REQUIRED`, never privacy acceptance. No private V5 opened or uploaded. Acceptance remains **8/72**, D01.1 IN_PROGRESS / NOT PASSED, privacy/operational acceptance NO. PC-first action unchanged: read-only macros-disabled `modDailyChangeLedger` identity diagnostic.


### 2026-12-10 — Reprioritization to essential native-demo gates; V5 diagnostic redaction

- Operator explicitly deprioritized generic phone-number scanning: **no DIOMIL operational workflow has a documented phone-number dependency**. Keep the helper package/XML scanner as a bounded privacy research aid, not a blocking implementation stream. No new telephone workflow, fields or tests should be added merely to support the demo.
- Confirmed late exact source CI `48578855156` for `6742f1c959007117bdca42fc639e2571e10daffb`: **4/4 SUCCESS** (full regression Windows/Ubuntu; synthetic safety Windows/Ubuntu). This closes the isolated source-regression phase of the XML heuristic; it is **not** V5 privacy acceptance.
- Prioritize the already-prepared first operator-PC diagnostic `Python/tools/diagnose_h10_v5_ledger_module_readonly.py` against private V5, then only its true result-driven gates. Read-only, Excel events disabled, macros disabled before Open, no Save, no VBA patch. The private V5 **has not been probed** in this mobile step; this diagnostic remains PENDING.
- On mobile, inspected that exact diagnostic and fixed potential privacy leakage from `print(f"ERROR={exc}")`, which could include COM/file or workbook-sensitive strings. It now prints only `ERROR_CLASS`. Also rejects symlink candidate input and workbook files under the public repository. Source commit `d7c4ab91104c4cdce89a5eb19ca5915735221166`, synthetic tests `46696485719fbf879323ac931a4f8ab05b6983d4`. **This newer delta is STAGED pending exact-head CI**; the older diagnostic source CI remains historical, not proof of the new delta.
- Do not reopen already GREEN V5 build, cell audits, legacy A:S Restore or stable native tests without an implementation change. Operational acceptance stays **8/72**, `D01.1=IN_PROGRESS / NOT PASSED`, `PRIVACY_ACCEPTANCE=NO`, `OPERATIONAL_ACCEPTANCE=NO`. No Grouped Save/Restore/Apply/clinical writes; private candidate stays on operator PC.


### 2026-12-10 — Native V5 diagnostic redaction CI GREEN; mobile source work paused at PC gate

- Exact code/test commit `46696485719fbf879323ac931a4f8ab05b6983d4`, Actions run `48580913099`: **4/4 SUCCESS** (full regression Windows/Ubuntu and synthetic safety Windows/Ubuntu). The source/test delta for the V5 read-only ledger diagnostic is now CI-verified.
- Changes: `diagnose_h10_v5_ledger_module_readonly.py` no longer prints raw COM exception messages (only bounded `ERROR_CLASS`), and rejects symlink candidate paths and XLSM files located inside the public repository. Synthetic tests cover source-level no-leak and input guards. Commits: code `d7c4ab91104c4cdce89a5eb19ca5915735221166`, tests `46696485719fbf879323ac931a4f8ab05b6983d4`.
- **This does not run or prove the private V5 candidate.** Next real gate remains PC-only: sync branch to exact tested commit, then run `Python/tools/diagnose_h10_v5_ledger_module_readonly.py --workbook "$env:USERPROFILE\Documents\DIOMIL_PRIVATE\DIOMIL_H10_CLEAN_SHELL_V5.xlsm"`. Must be native Windows Excel with Trust access to VBA project object model. Expected checks: modern A:L exact headers and embedded `modDailyChangeLedger` source exact match; macros disabled before Open, events disabled, ReadOnly open, no Save, close SaveChanges=False. On mismatch/access denial, stop; no module installation/replacement, no workbook save, no macros. Do not paste private paths or workbook content in output beyond the required diagnostic's sanitized lines.
- Mobile-safe source work has reached the point where more changes would not close the next operational dependency. Keep the next step as PC-only rather than inventing further scanner work. User explicitly deprioritized generic phone detection; no phone feature is required by DIOMIL.
- Acceptance remains **8/72**, D01.1 IN_PROGRESS / NOT PASSED, privacy and operational acceptance NO. Do not repeat completed V5 build/cell audit, the prior 4/4 source CI, or scoped native ledger/statistics/therapist/replacement facts checks. No Restore/Apply/Grouped Save/clinical writes.


### 2026-12-10 — Actual private V5 procedure-level fingerprint comparison

Operator ran the read-only Excel COM procedure inventory and procedure-level SHA256 comparison against current repository reference `VBA_CODE`.

**Observed private V5 facts:**
- Preamble: exact match (8 canonical lines; SHA256 `0b6b2e91115523ba7c899ad22998221771c212d4c24b1def7fde0f834ad2db12`).
- Procedures: expected 21, actual 20; no extra procedures.
- Missing: `IsOwnedDailyChangeLedgerShape`.
- Exact procedure matches: `GreekLedgerReason`, `PayloadValue`, `QuoteArg`, `ReadUtf8Text`, `RestoreDailyChangeTransaction`, `ValidateDailyChangePayload`, `WriteRestoreDiagnostic`, `WriteUtf8Text`.
- Different bodies: `ActiveLedgerChangeExists`, `ApplyDailyChangeRestorePayload` (110 expected / 82 actual lines), `MarkLedgerChangeRestored`, `PersistDailyChangePayload` (27/25), `RefreshDailyChangeLedgerView` (120/116), `ResolveDailyChangeRestoreScript`, `RestoreAllDailyChanges`, `RestoreDailyChangeLedgerFromRollback` (5/3), `RestoreDailyChangeRow`, `RestoreOneSheetFromRollback`, `RestoreSelectedDailyChanges`, `RunDailyChangeRestore` (43/35).
- Earlier whole-module comparison: 546 expected / 459 actual; 397 matching lines; multiple delete/replace blocks.
- All inspections were ReadOnly; `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`.

**Interpretation:** This is not a one-procedure omission. V5 has a related but materially different module implementation. The exact creation/provenance date of the current reference and the private V5 embedded module is still UNRESOLVED. Do not patch or replace the V5 module based only on the current reference hash or the V16/V86/V92 recovery candidates.

**Next evidence needed:** operator to run Git history command for `Python/rehab_excel/daily_change_ledger_in_place_vba.py` using `git log --all --follow --diff-filter=A --format="%aI|%cI|%H|%s"`, plus full history. In parallel search prior ChatGPT conversations around the module's original creation/integration and successful real-Excel smoke test. Need establish which exact module revision was embedded in the private V5 and whether it was intentionally scoped. Then compare provenance and behavior before any recovery plan.

Private workbook stays untouched. No source lines, patient values, or raw VBA printed. Overall demo acceptance remains 8/72; privacy/operational acceptance NO.


### 2026-12-10 — Private V5 module does not exactly match any canonical Git-history revision

- Operator ran read-only historical fingerprint comparison against all 12 revisions reachable via `git log --all --follow` for `Python/rehab_excel/daily_change_ledger_in_place_vba.py`.
- Private V5 embedded module: 459 canonical lines, SHA256 `9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826`.
- Exact historical matches: **0/12**. Workbook remained ReadOnly; `WORKBOOK_SAVED=NO`, `MACROS_EXECUTED=NO`.
- Therefore the V5 embedded source is not byte/canonical-text identical to any revision of this one canonical Python source file in the examined Git history. Do not infer the V5 module's origin or approval status from the current source history. Possible origins still open: another source path/branch/repository, a manually edited or transformed VBA export, or an earlier workbook-embedded revision never represented by this canonical file's history.
- Historical source-file creation remains 2026-10-31 17:38:20 +02:00 (commit `63247d647ea39b2b412a1bd3c52b399f104ebafc`); restore recovery moved into canonical source on 2026-11-01 11:43:24 +02:00 (`96ecd6cc`). These are source-file history dates, not proven private V5 embed/approval timestamps.
- Operator is searching prior conversations around 2026-10-31 17:38 and 2026-11-01 11:43 for original module creation, actual Excel source readback, and successful smoke-test evidence. Continue source-provenance investigation; no V5 patch/replacement.
- Current V5 procedure-level comparison: preamble matches; 20 procedures present, 1 missing (`IsOwnedDailyChangeLedgerShape`); 8 procedure bodies exact matches, 12 bodies differ; no extra procedure. Full source 546 expected / 459 actual, matching-line report 397, multiple diff regions. This reinforces materially different implementation, not a one-line omission.
- Next technical comparison, if continuing before chat-history evidence: compute nearest historical canonical revision by normalized SequenceMatcher similarity and report only commit/date/score/line count/hash, no source text. Also inspect repository history for alternate module source paths only if grounded by repository search. Keep private workbook read-only and unmodified.
- Acceptance remains 8/72; privacy/operational acceptance NO. No Save/Apply/Restore/Grouped Save or VBA write.


### 2026-12-10 — Alternate daily-change ledger history identified; V5 provenance still unresolved

- Operator supplied the full `git log --all --follow` for `Python/rehab_excel/daily_change_ledger_vba.py`: seven commits from initial creation `c024aae72add0afcbd0d617fa449476e0de4d07d` (2026-10-17 15:55:30 +03:00) through `9f1b9449d4d4822c6e095ec2438405bc9e71f5c3` (2026-10-17 21:06:57 +03:00). The latter wires restore controls to an authoritative backend.
- Read-only GitHub source inspection found the alternate module's embedded VBA payload grew from 226 lines at creation, to 233 lines in an intermediate revision, to 441 lines / 14 procedures at the final listed revision. This is a separate, older preview-oriented implementation; its documented historical UX includes per-row, selected and all restore controls.
- The private V5 module remains 459 canonical lines with 20 actual procedures (21 expected against the newer in-place reference), one missing procedure and 12 differing procedure bodies. The alternate module's final 441-line / 14-procedure profile is not an exact structural match and cannot be identified as V5 provenance from line count/history alone. No direct source-to-source similarity comparison against the private V5 payload has yet been run.
- Repository tree inspection found the two tracked module source paths `daily_change_ledger_vba.py` and `daily_change_ledger_in_place_vba.py`, plus the V5 read-only diagnostic and recovery documentation. No third obvious ledger VBA source path was found in the current branch tree.
- Current local operator HEAD remains `ae718781aebde0773d12297d8a5d69442747ae27`; GitHub branch tip observed as `7deba796b03c843665622ab3a38dcc4bb1a044b9`, two commits ahead, with the comparison showing only `Documentation/DIOMIL_NEXT_SESSION_HANDOVER.md` changed. Local worktree has numerous untracked logs/backups/previews and must not be cleaned. No tracked local changes were shown.
- Next technical gate: add/run a strictly read-only, macro-disabled V5 source fingerprint comparison against both source families (including the alternate module's historical revisions), reporting only normalized similarity, procedure inventory/counts, commit/date, line count and SHA-256; do not print VBA source or patient data. Existing `diagnose_h10_v5_ledger_module_readonly.py` currently exact-compares only against the in-place reference, so it does not answer this alternate-source question.
- Private V5 remains untouched: no save, macro execution, VBA write, Restore, Apply or Grouped Save. Provenance/approval remains unresolved. Official acceptance remains 8/72; privacy and operational acceptance NO.


### 2026-12-11 — Mobile-safe V5 textual-surface probe path extended; VBA component history mapped

- Branch started from verified tip `40aad81748bfc8c969ee156cfda4e41e2039e739`; that exact HEAD's synthetic safety workflow run `48643961898` completed SUCCESS.
- Reviewed `inspect_h10_v5_deep_package_readonly.py` and its synthetic tests against the 2026-12-10 privacy audit contract. The XML scanner already counted email, phone-like and 9/11-digit identifier shapes and supported explicit probe tokens in the helper, but the end-to-end `inspect()` package path did not pass probe tokens through. Added an internal, non-CLI `probe_tokens` parameter to `inspect()`, strict tuple/non-empty-string/128-character validation, and forwarding to the XML scan. No probe values are emitted. Added synthetic package-level probes across workbook defined-name text, shared strings, worksheet cached values, chart cache, drawing attributes, comments, document properties, custom XML and an external relationship target; invalid token shapes reject with a controlled reason. Code commit `c99267e56c209b28e60c5f54ba73467fa95a31ac`; test commit `e97a1ed44eb59600428b6caf25377db15b21f0c3`.
- Exact combined-HEAD Actions run `48809349261` for `e97a1ed44eb59600428b6caf25377db15b21f0c3` was IN_PROGRESS when checked; Ubuntu full regression and Ubuntu synthetic safety were SUCCESS, Windows full regression and Windows synthetic safety were still running. Do not mark the change CI-GREEN until this exact HEAD run concludes SUCCESS (4/4 jobs). The preceding source-only commit run `48809299099` is not a substitute for the final test commit.
- Historical source-path mapping from GitHub history identifies four components present in V5 but absent from the S/X baseline: `modDayAmendmentAction` (source `day_amendment_action_vba.py`, introduced 2026-11-01; latest source revision 2026-11-24, fail-closed behind journal gate), `modUnifiedDaySave` (installer `install_unified_day_save_ui.py`, introduced 2026-11-03; latest 2026-11-19, future-service-date guard), `modPatientHistoryReport` (introduced 2026-11-03; latest 2026-11-12), and `modTherapistHistoryReport` (introduced 2026-11-02; latest 2026-11-28). These explain expected functional additions, not proof of their exact embedded V5 source identity or native acceptance.
- High-priority shared-module source histories changed after the 2026-11-01 S/X baseline: `daily_input_action_vba.py` (2026-11-24: direct public Apply payload executor fail-closed while journal gate locked), `global_replacement_action_vba.py` (2026-11-24: direct replacement macro/payload writer gated), `double_booking_review_vba.py` (2026-11-24: confirmed apply and legacy source commit gated), `close_day_action_vba.py` (2026-11-24: fail-closed finalization and no unverified rollback success), `replacement_operator_vba.py` (2026-12-03: manual replacement write paths gated), `registration_menu_vba.py` (2026-11-23: requires PREPARED journal bridge), and `daily_change_ledger_in_place_vba.py` (2026-12-06: ledger shape cleanup / sequential OnAction guards). This gives a prioritized source-review list; it does not prove which exact revisions are embedded in V5.
- Important correction to earlier comparative wording: the previously reported 36 common code components / 5 same-sized streams / 31 different-sized streams is only a binary-stream inventory. Stream size/hash differences are NOT source-level VBA differences; no source-level conclusion may be drawn from that count. The full source-level comparison of the other common VBA components is still NOT DONE.
- Also keep the earlier conversational assertion that the entire V5 ledger source was a 100% case-normalized match to S/X provisional, not an accepted provenance result. The repository's official V5 checkpoint still records the private candidate's 459-line ledger source as differing from the approved in-place reference and says the private candidate has not yet been run through the native read-only identity diagnostic. Do not install/replace the module. The first PC gate remains the documented macro-disabled, ReadOnly V5 ledger identity diagnostic; mismatch/access denial is a stop.
- No private workbook was modified, saved or macro-executed by this mobile work. No patient values, source VBA text or probe values were added to GitHub. Overall acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO. The deep package scanner still returns REVIEW_REQUIRED and cannot grant privacy acceptance for opaque VBA/OLE, ActiveX, images or other binary parts.
- Next: verify exact CI run `48809349261` to completion; then continue source-only review of the post-2026-11-01 shared-module revisions, starting with the five journal-gated write modules above. Do not ask for native Excel action while the operator is on mobile. Do not repeat already GREEN S/X or V5 build/preflight tests.


### 2026-12-11 CI closeout — synthetic XML probe integration GREEN

- Exact combined code/test HEAD `e97a1ed44eb59600428b6caf25377db15b21f0c3`, Actions run `48809349261`: **4/4 SUCCESS** — full Python regression Windows/Ubuntu and synthetic safety Windows/Ubuntu.
- The end-to-end synthetic probe path is now source/CI verified. It proves that explicit fictional probe values can be detected through supported XML package parts without emitting the values. It does not discover unknown patient names or certify privacy; the scanner still returns `REVIEW_REQUIRED` because opaque/binary surfaces remain, and `PRIVACY_ACCEPTANCE=NO`.
- Documentation checkpoint commit `fef10cf3ca03134e6b5a900fbdb791c4b4618904` records this work and the source-history map. Its own documentation-triggered CI run `48809636957` was QUEUED at the time of this note; do not treat that docs HEAD as CI-closed until its run finishes.
- Current branch head at this documentation checkpoint: `fef10cf3ca03134e6b5a900fbdb791c4b4618904`. No local PC sync is implied. Next mobile-safe source work: review the five journal-gated shared modules and compare their tracked source revisions/guard contracts with the H10 installer/build path. Next PC-only gate remains the macro-disabled, ReadOnly V5 ledger identity diagnostic. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


### 2026-12-11 — Functional priority review from mobile (source/documentation only)

The operator approved shifting effort toward the critical functional path rather than continuing to expand privacy-scanner work. Reviewed the official 72-criterion acceptance tracker, D01.1 installer/ledger findings, five-sheet ownership map, Grouped Save wiring audit, role-based access requirements, and role write-entrypoint inventory. No workbook opened, no VBA executed, no patient data accessed, and no production code changed during this review.

**Priority order confirmed:** (1) D01.1 / Restore schema and ownership boundary; (2) full Restore/rollback and persistence recovery; (3) Grouped Save end-to-end; (4) PIN/session/role authorization; (5) daily Apply/replacement/day-close; (6) outpatient/afternoon and schedule conflict cases; (7) statistics/report access and final private demo acceptance.

**D01.1 source status refinement:** current tracked `Python/tools/restore_daily_replacement_facts.py` already contains `_validate_ledger_schema`, called before `_apply_master_projection` and all subsequent output writes. It requires the exact legacy A:S header signature through `_validate_legacy_daily_change_ledger_headers`; modern A:L and mixed/unknown signatures are rejected by source tests. This is a useful implemented fail-closed guard and must not be reimplemented or have its tests duplicated. It intentionally supports the legacy bridge schema only. Missing ledger is currently treated as optional by this batch backend. Remaining D01.1 blockers are actual private V5 embedded module/header identity (operator's previous read-only comparison reported mismatch), confirming the approved deployment/build path, full five-sheet ownership/recovery acceptance, and the PC-only native evidence. Do not treat source guard tests as native V5 proof.

**Grouped Save status:** it is deliberately not wired to the production UserForm. The form disables Save for multiple current groups and its click path calls `SavePatientProgramAtomic`, which rejects multi-group drafts; the separate `PersistGroupedPatientProgram` native transaction is not its caller. The isolated seven non-rollback synthetic native cases and separate rollback-only native case were previously reported GREEN, but they do not prove UserForm-to-disk integration. Open blockers: cross-patient effective all-patient schedule validation is not connected; exact recurring shared-slot approval policy remains unresolved; CLEAR-only/all-program-empty semantics unresolved; Save failure/process crash durability not covered. The operator's Robot rule is already decided: a persisted named Robot provider reserves physiotherapist capacity; optional OT/ST/psychology labels remain display-only. Keep multi-group Save disabled.

**PIN/roles status:** requirements specify shared four-digit specialty PINs, Superuser override only within specialty PIN-change/recovery, separate Administrator Observer PIN, role-specific visibility/write scopes, universal Master printing, session invalidation on role switch/timeout, and audit without recording PINs or falsely identifying individuals behind shared PINs. The pure access-policy registry is not authentication/enforcement. No startup PIN flow, trusted Windows service, service-side write authorization, active role enforcement or complete workbook cell/column mapping exists. Do not claim role security from hidden sheets/buttons or worksheet protection.

**Immediate next work while on mobile:** continue source-only review of the daily Apply/replacement/day-close write paths and their journal gates, then reconcile them against the grouped transaction and authorization boundary. Do not open or modify private V5 from mobile; the next V5 identity gate remains PC-only, macro-disabled and ReadOnly. On PC, first sync safely without cleaning the numerous untracked forensic files, then run only the documented V5 identity diagnostic. No live Apply/Restore/Grouped Save, no clinical writes.

Acceptance remains **8/72**; D01.1 **IN_PROGRESS / NOT PASSED**; privacy acceptance NO; operational acceptance NO. Preserve all prior GREEN evidence within its exact scope.


### 2026-12-11 — Daily operational write-gate source audit

Read-only review of the current tracked VBA source payloads (no workbook or VBA execution):

- `daily_input_journal_vba.py` explicitly defines `DailyInputJournalApplyEnabled() = False` and comments that the complete Apply/Restore state machine is deliberately not enabled; the gate prevents legacy unjournaled Apply from mutating the workbook.
- Both public daily-input Apply entry points (`ApplyDailyInputPreview`, `ApplyValidatedDailyInputPayload`) check this gate before writes. The global replacement public resolver and its private payload persistence worker check the same gate. Double-booking review remains readable, but `ApplySelectedDoubleBooking` and its commit path are gated. `CloseOperationalDay` and its private persistence worker are gated. `StartClosedDayAmendment` and its persistence worker are gated. Manual replacement persistence actions (confirm, postpone, undo and private persistence helpers) are gated; unguarded public replacement workflow functions are orchestration/UI paths that delegate to guarded persistence or perform no business write in the inspected body.
- These are intentional fail-closed controls, not evidence that the operations are ready. Do not remove or bypass them. The daily transaction receipt/journal proposal confirms there is no complete bundle-to-journal pointer, trusted verifier attestation, positive phase authorization, or crash-recovery executor. `DailyInputJournalApplyEnabled() = False` must remain until that trust chain is genuinely implemented and independently accepted.
- The current ledger-schema preflight in `restore_daily_replacement_facts.py` is a distinct legacy A:S guard for its batch restore path; it does not resolve the daily journal trust gate or prove the private V5 embedded module identity.

**Functional dependency clarified:** Daily Apply, replacement, double-booking commit, day close and amendment cannot be enabled merely by passing their source tests. Their common blocker is the absent trusted, durable journal/receipt lifecycle and independently verifiable recovery. The safe engineering sequence is: finish the non-authorizing journal/receipt linkage and crash-state design; implement and test the missing trusted verifier/attestation and durable bundle pointer; exercise disposable persistence/crash states and native Excel reopen; only then reconsider any write-gate change under a separate explicit acceptance decision. Gate 2 remains closed.

This review did not change production code, journal schema, VBA, workbook, patient data or the hard-false gate. No successful tests were repeated.


### 2026-12-12 — Latest PC result and mandatory stop

The operator ran the native macro-disabled, ReadOnly V5 ledger identity diagnostic on the private candidate. Result: `H10_V5_LEDGER_MODULE_STATUS=MISMATCH`, expected approved source 546 lines / SHA256 `073e2d7ee259cf76148019efcfe87b4080a306aafb12b58aa946485c4db691d4`; actual embedded source 459 lines / SHA256 `9f068e05eb6d9173e939157cada1a1fe9584c91ecd72b0275d925e8bd3c38826`. Modern A:L headers and component presence were verified. Workbook opened ReadOnly, macros disabled, no save, no macro execution; exit code 3.

**Do not run the S–X comparative workbook diagnostic until the V5 ledger identity gate is resolved.** The 2026-12-11 source-comparison tool's CI GREEN validates the diagnostic implementation only; it does not accept the private V5 embedded module. Do not install/replace the module, save V5, or bridge to legacy A:S. Continue source-only provenance analysis of the 459-line variant and determine the exact approved module contract. Any remediation must be a new disposable candidate, never the existing V5.

Current documented GitHub branch checkpoint before this handover update: `fc2a97ff1d4b9f6578752f6b11a69c5074bda091`. After documentation changes, verify the branch tip and CI before PC sync. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


### 2026-12-12 — Corrected investigation target: identify the actual `--shell`, do not assume V5 is canonical

The 2026-12-06 tracker § “Final private demo shell inheritance path clarified” is decisive: `prepare_real_data_practice_demo.py::run_private_trial` passes the explicit `--shell` to `seed_trial_demo_workbook`; the native seed copies that exact shell and does not install/replace/migrate `modDailyChangeLedger`. `assert_clean_native_demo_shell` checks empty patient/history state but does not check ledger headers or VBA module identity. Thus the real demo's ledger is inherited from the operator-selected shell.

The V5 checkpoint says V5 was derived from `H10_CC_PSYCH_NAV_MASTER_OLE_RESTORED_20261129.xlsm` (762,065 bytes; SHA256 `444D99C7D3F1ECF785C61EAD3A3E468905853D152BB392E9C93FDBCAB24888FE`). That is an OLE-restored preview artifact, not proof of the approved canonical intake shell. The 459-line mismatch is real for V5, but it does not prove the actual `--shell` input is wrong or that V5 was ever the final demo shell. Standalone `build_unified_preview.py` / registration-menu builder and the legacy A:S restore bridge are separate paths and must not be conflated with the actual seed pipeline.

**Next PC gate:** metadata-only inventory of XLSM files under the private DIOMIL directory and known preview folders (filename, size, last-write time, SHA-256 only; no workbook opening, no clinical values). Compare against the recorded source hash and any actual `--shell` argument from the private preflight/build command. Identify the approved intake shell by provenance before running any further ledger diagnostics. Then inspect only that exact shell ReadOnly with macros disabled. No module installation, Save, Restore, Apply or S–X workbook comparison until the intake shell is identified.

The newly added historical source trace script is a separate optional diagnostic and must not be run against V5 as a substitute for identifying the correct shell. Its exact-head CI still needs verification before use. Preserve all untracked files. Acceptance 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


### 2026-12-12 — Native VBA inventory comparison V5 versus S–X (metadata-only)

Operator uploaded `DIOMIL_V5_SX_VBA_INVENTORY.txt` (1,476 lines; UTF-16 text). It records seven native Excel inventory runs. Each candidate was opened ReadOnly, macros disabled before open, events disabled; source workbook hash unchanged; VBA source text, cell values and formulas were not printed; no workbook was modified. A warning was recorded that Excel manual calculation mode was unavailable due to a COM error; this does not invalidate the inventory fields but must remain visible as a diagnostic caveat.

Workbook identities from the report:
- V5 `DIOMIL_H10_CLEAN_SHELL_V5.xlsm`: 716,438 bytes; SHA256 `dbe6faafc87548502afa58a0d095b419f7a209f3c1e69e75d66ed04921eef958`; 66 VBA components.
- S: 523,771 bytes; SHA256 `da624fa2ccda2651191a09220500b3add4d2097e792a5b35226a8b5a12a4c90e`; 54 components.
- T: SHA256 `2d177df824e45caef7b850479acd3927c2c0b56bb4c6c37773d0b6fac2f602fc`; 54 components.
- U: SHA256 `a2c42304d4d9b72ed447242726d4cd4ac1eb75da75b2352ff681e2dfae94ce17`; 54 components.
- V: SHA256 `1dd912b91d232e631897fa99bf2a309d39c809add5fa8d0b1b912844695ec80e`; 54 components.
- W: SHA256 `4fb71926f998f3b3b86e572c82b55f327707b722feef9520c85699765a97c908`; 54 components.
- X: SHA256 `06e1eebb752b38a7a461902eea0c9b4442de872e9418ebd9043ff695f7499561`; 54 components.

Comparison by component identity and CodeModule line count:
- V5 contains all 54 component identities present in S–X plus 12 additional components: `modDayAmendmentAction`, `modPatientHistoryReport`, `modTherapistHistoryReport`, `modUnifiedDaySave`, and eight additional document modules with Excel-generated names.
- Against S, V5 line counts differ in `Module1` (618 vs 617), `Module10` (125 vs 124), `Module2` (396 vs 395), `Module3` (66 vs 51), `Module4` (929 vs 928), `modCloseDayAction` (429 vs 363), and `modDailyInputAction` (674 vs 622).
- `modDailyInputAction` progresses by line count across S/T/U/V/W/X: 622/632/641/660/660/674. V5 also reports 674 lines.
- All other shared component line counts are equal across S–X and V5 in this inventory.
- The inventory reports `modDailyChangeLedger` as 461 CodeModule lines in every candidate, including V5. This line-count field is not a source identity check and must not be conflated with the separate source-extraction diagnostic reporting 459 logical lines and a SHA256 mismatch.

Interpretation limits: this inventory proves component names/types/counts and line counts only. It does NOT compare VBA source bodies, establish a parent/child relationship, or prove that V5 was built from X. Similar line counts (including the 674-line `modDailyInputAction`) are clues only. The V5's 12 additional components and 66-component project suggest it may be a later/expanded workbook, but provenance is not established.

**Next action:** retain the metadata-only result; do not infer that X is the correct master or that V5 is the final shell. Continue identifying the actual operator-selected `--shell` and approved intake workbook by file hashes and build provenance. Only then perform targeted source-body comparison for the relevant components. No module replacement, workbook Save, Restore/Apply, or operational acceptance. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


### 2026-12-12 — V5 UID local context-review helper CI closeout

Added `Python/tools/review_private_v5_uid_parent_contexts_local.py` and `Tests/test_review_private_v5_uid_parent_contexts_local.py` to avoid another XLSM scan. The helper reads only the already-existing four-row private reviewer CSV, never opens the workbook, writes no files, and by default emits aggregate-only output. Optional `--show-private-names` prints XML names only to the local PC console; never paste/upload that transcript or the CSV. It can reconcile 21 total / 7 dataValidation local-name candidates / 14 other-parent local-name contexts, but it cannot independently verify the parent namespace because that namespace is not present in the existing CSV. The original native audit remains authoritative for the 7/14 namespace-aware split.

Exact GitHub Actions run **49001229468**, commit `1e29f7b4ad72da2fd7fcc46bf53e712a6e97a6a8`: **4/4 SUCCESS**. Windows full regression **3,649 passed / 30 warnings**; Ubuntu **3,648 passed / 1 skipped / 29 warnings**; synthetic safety both OS SUCCESS. Documentation follow-up commit `85c1d63142cc3bff969edbab0ff62aece25bdcdf` also passed 4/4 in run **49001229468**. This is code/CI validation only, not a private PC run and not privacy acceptance.

**Current next PC-only task remains the one already identified, not another scanner:** metadata-only inventory of XLSM files in private DIOMIL and known preview folders (filename, size, last-write time, SHA-256 only; do not open files or expose clinical content). Reconcile the actual approved `--shell` supplied to `prepare_real_data_practice_demo.py` with its recorded hash/provenance. Do not assume V5 is the canonical intake shell: it is an intermediate candidate from an OLE-restored preview and its ledger module identity mismatch does not prove the actual `--shell` is wrong. After identifying the exact shell, inspect only that shell read-only with macros disabled. No module replacement, Save, Restore, Apply, S–X comparison, or clinical writes. Acceptance remains **8/72**, D01.1 IN_PROGRESS / NOT PASSED, privacy and operational acceptance NO.


### 2026-12-12 — PC-only metadata inventory to identify the actual private demo --shell

The V5/S–X ledger mismatch is not the next investigation target until the actual operator-selected `--shell` is identified. Added `Python/tools/inventory_private_diomil_xlsm_metadata.py` and `Tests/test_inventory_private_diomil_xlsm_metadata.py`. It recursively inventories only XLSM filenames, byte sizes, modification timestamps and SHA-256 under the private DIOMIL directory and repository `Excel/previews`; it does not open Excel, parse XLSM ZIP/XML, inspect cells, read VBA, or modify files. It optionally scans PowerShell PSReadLine history for the most recent literal `--shell` argument and outputs only the basename, never the command/path. The output lists only basenames, not directory paths.

CI validation: commit `1516ac397639a3c2e4f134f712e66d3351688fb1`, Actions run **49010843141**, 4/4 SUCCESS: Windows **3,651 passed / 31 warnings**; Ubuntu **3,650 passed / 1 skipped / 31 warnings**; synthetic safety both OS SUCCESS. The final output-privacy adjustment (basename instead of relative path) is commit `84e2b640e88ee780d0327457bebdaf13f539b214`; exact-head Actions run **49010979972** has Ubuntu full regression and both synthetic jobs SUCCESS, with Windows full regression still IN_PROGRESS at checkpoint time. The exact-head Actions run **49010979972** for final commit `84e2b640e88ee780d0327457bebdaf13f539b214` has now completed **4/4 SUCCESS**. Final-head Windows full regression: **3,651 passed / 30 warnings**; Ubuntu: **3,650 passed / 1 skipped / 30 warnings**; synthetic safety both OS SUCCESS. The earlier 1516 commit run 49010843141 was also 4/4 SUCCESS. The metadata inventory is therefore CI-verified on the final code head.

**PC action (after syncing latest branch):**
```powershell
$repo = Join-Path $HOME 'Documents\GitHub\EKA-REHAB-TIMETABLE'
$expectedBranch = 'work/afternoon-medical-scope-20261115'
if ((git -C $repo branch --show-current) -ne $expectedBranch) { throw 'SAFETY STOP: unexpected local branch; do not switch branches automatically.' }
git -C $repo diff --quiet
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: tracked working-tree changes exist; preserve them.' }
git -C $repo diff --cached --quiet
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: staged changes exist; preserve them.' }
git -C $repo pull --ff-only origin $expectedBranch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: fast-forward sync failed; preserve all local/untracked files.' }
$repo = Join-Path $HOME 'Documents\GitHub\EKA-REHAB-TIMETABLE'
$privateRoot = Join-Path $HOME 'Documents\DIOMIL_PRIVATE'
$previewRoot = Join-Path $repo 'Excel\previews'
$history = $null
if (Get-Command Get-PSReadLineOption -ErrorAction SilentlyContinue) {
    $history = (Get-PSReadLineOption).HistorySavePath
}
$env:PYTHONPATH = Join-Path $repo 'Python'
$script = Join-Path $repo 'Python\tools\inventory_private_diomil_xlsm_metadata.py'
$inventoryArgs = @('--private-root', $privateRoot, '--preview-root', $previewRoot)
if ($history -and (Test-Path -LiteralPath $history)) { $inventoryArgs += @('--history', $history) }
python $script @inventoryArgs
'INVENTORY_EXIT_CODE=' + $LASTEXITCODE
```

Return the complete output. It contains only file metadata and basenames; if any basename itself contains a patient/person name, redact that basename but retain its ITEM number, root label, size, timestamp and SHA-256. Do not upload workbooks, open any XLSM, or run ledger diagnostics yet. Compare the inventory to known source SHA256 `444D99C7...` and V5 candidate SHA256 `dbe6faaf...`; reconcile any history `--shell` basename. If the history reports `$variable` or NOT_FOUND, metadata inventory plus the actual invocation context is still needed. After identifying the exact intake shell by provenance, inspect only that exact file ReadOnly with macros disabled.

No change to acceptance: **8/72**, D01.1 IN_PROGRESS / NOT PASSED, privacy and operational acceptance NO. No Save, module replacement, Restore, Apply, S–X comparison or clinical write.


### 2026-12-12 — V5 candidate navigation native read-only GREEN

Operator ran `Python/tools/audit_private_v5_ui_navigation_readonly.py` against the V5 ledger candidate. Exact result: `V5_PRIVATE_NAVIGATION_READONLY=COMPLETE`; `EKAHISTORY_BACK_BINDING=GREEN`; `EKAHISTORY_MASTER_BINDING=GREEN`; `SOURCE_HASH_UNCHANGED=YES`; `WORKBOOK_SAVED=NO`; `MACROS_EXECUTED=NO`; `JOURNAL_INTEGRATION_ATTEMPTED=NO`; exit 0. This confirms only the two named visible shape bindings in `THERAPIST_HISTORY_REPORT`, with macros disabled and workbook ReadOnly. It does not prove UserForm/OLE journal integration, ledger module identity, or overall operational/privacy acceptance.

The metadata inventory is no longer the immediate next action: the operator has already supplied the three XLSM candidates and two reviewer CSV artifacts in this conversation. Do not ask for a broad `DIOMIL_PRIVATE` inventory or upload of any more workbook. The one unresolved provenance fact is which exact `--shell` was supplied to `prepare_real_data_practice_demo.py` (or is approved for the actual demo). The uploaded V5 candidate is not automatically canonical merely because its two history buttons passed.

**Next operator-PC request, minimal and privacy-safe:** inspect only the local PowerShell PSReadLine history for the most recent `prepare_real_data_practice_demo.py` invocation and report only the basename of the value supplied to `--shell` (not the command, full path, or any other arguments). If no literal invocation exists, report `NO_LITERAL_SHELL_ARGUMENT`; do not infer a shell. Once provenance identifies the exact approved shell, run the existing read-only, macro-disabled ledger identity check against that exact file. Do not run S–X comparison, install/replace VBA, Save, Restore or Apply.

Acceptance remains **8/72**; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO. Navigation result is a scoped technical pass only and does not increase the 72 accepted criteria.


### 2026-12-12 — No literal demo shell in PowerShell history; continue with known V5 candidate

Operator ran the bounded PSReadLine-history lookup. Result: \`DEMO_COMMAND=NOT_FOUND\`. Do not infer the approved demo shell from history. Do not request broad private-folder inventory or further workbook uploads.

A specific existing private candidate is already identified from the uploaded evidence and prior exact hash check: \`DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm\`, expected SHA-256 \`FA1318C6BE93669BBCB3C7E16A21FF0598483BB6B8D2840F7A6A0E0E2E87569A\`. Its two \`ekaHistory_*\` shape bindings passed native read-only audit. The next available targeted step is the **existing** \`Python/tools/diagnose_h10_v5_ledger_module_readonly.py\` against this exact candidate. It opens Excel ReadOnly with \`AutomationSecurity=3\`, checks modern A:L headers and the embedded \`modDailyChangeLedger\` source hash, emits no private source, and never saves or executes macros. This does not establish that the candidate is the approved production intake shell; it only establishes its ledger identity.

Separately, a real safety gap was found and patched: the single-record \`_mark_ledger_restored\` path wrote L/12 and Q/17 without schema preflight, while bulk Restore already enforced exact legacy A:S. Shared \`LEGACY_DAILY_CHANGE_LEDGER_HEADERS\` and \`_validate_legacy_daily_change_ledger_headers\` now live in \`restore_daily_replacement_fact.py\`; both single and bulk Restore use the same fail-closed exact A:S check. Added \`Tests/test_daily_change_ledger_schema_guard.py\` for exact legacy acceptance, modern A:L/unknown/malformed rejection, and guard-before-write ordering. Current commit \`2f752d5925dfd696b6a2dae07caa9280bcad6ee3\`; Actions run **49012256976** was still in progress at checkpoint (Ubuntu synthetic safety SUCCESS; other three jobs running). Do not treat this change as green until all four jobs pass.

Next PC action after latest branch sync and CI success:
\`\`\`powershell
$repo = Join-Path $HOME 'Documents\\GitHub\\EKA-REHAB-TIMETABLE'
$private = Join-Path $HOME 'Documents\\DIOMIL_PRIVATE'
$branch = 'work/afternoon-medical-scope-20261115'
if ((git -C $repo branch --show-current) -ne $branch) { throw 'SAFETY STOP: wrong branch' }
if (git -C $repo status --porcelain) { throw 'SAFETY STOP: local changes or untracked files exist; preserve them' }
git -C $repo pull --ff-only origin $branch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: sync failed' }
$candidate = Join-Path $private 'DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm'
$expected = 'FA1318C6BE93669BBCB3C7E16A21FF0598483BB6B8D2840F7A6A0E0E2E87569A'
$actual = (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash
if ($actual -ne $expected) { throw 'SAFETY STOP: candidate hash mismatch' }
$env:PYTHONPATH = Join-Path $repo 'Python'
python (Join-Path $repo 'Python\\tools\\diagnose_h10_v5_ledger_module_readonly.py') --workbook $candidate
'H10_LEDGER_IDENTITY_EXIT_CODE=' + $LASTEXITCODE
\`\`\`
This check is read-only and macro-disabled. It proves candidate module identity only, not canonical shell provenance. No Save, Restore, Apply, S–X comparison, or real-patient writes. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance 8/72; privacy/operational acceptance NO.


### 2026-12-12 — V5 candidate ledger module identity mismatch; forensic diff added

Operator ran \`diagnose_h10_v5_ledger_module_readonly.py\` against the exact hash-pinned private candidate. Evidence:
- \`WORKBOOK_OPEN_READONLY=YES\`, \`MACROS_DISABLED=YES\`, \`WORKBOOK_SAVED=NO\`, \`MACROS_EXECUTED=NO\`.
- Modern ledger A:L headers match; \`modDailyChangeLedger\` exists.
- Source mismatch: both sources have 546 lines, expected SHA256 \`073e2d7ee259cf76148019efcfe87b4080a306aafb12b58aa946485c4db691d4\`, actual SHA256 \`5a109b4a3b84a323b432282b04a359590664d5344891d2375597507e07a4bb0d\`.
- Exit code 3. This candidate is NOT identity-accepted and must not be modified, repaired, applied, restored, or promoted. The difference has not yet been characterized; do not assume cosmetic or functional.

Added bounded first-difference evidence to the same read-only diagnostic in commit \`27c2e3c497f5dd7c39b5a1f28b8d5009b9e12aea\`. It now uses the existing canonical VBA source comparator and prints first differing line/column, codepoints, and ±2 lines of expected/actual module source, without saving workbook or executing macros. This is diagnostic output only; it does not change candidate or install source. Actions run \`49012514574\` was queued at checkpoint.

Prior Restore schema guard commit \`2f752d5925dfd696b6a2dae07caa9280bcad6ee3\` completed all four Actions jobs successfully: Ubuntu full regression \`3657 passed, 1 skipped, 29 warnings\`; Windows full regression \`3658 passed, 30 warnings\`; both synthetic safety jobs SUCCESS. Handover documentation update was committed separately as \`4afed80556988eb724aa5826572b43ffa1b9dbc9\`.

Next PC step after syncing latest branch:
\`\`\`powershell
$repo = Join-Path $HOME 'Documents\\GitHub\\EKA-REHAB-TIMETABLE'
$private = Join-Path $HOME 'Documents\\DIOMIL_PRIVATE'
$branch = 'work/afternoon-medical-scope-20261115'
if ((git -C $repo branch --show-current) -ne $branch) { throw 'SAFETY STOP: wrong branch' }
if (git -C $repo status --porcelain) { throw 'SAFETY STOP: preserve local changes before sync' }
git -C $repo pull --ff-only origin $branch
if ($LASTEXITCODE -ne 0) { throw 'SAFETY STOP: sync failed' }
$candidate = Join-Path $private 'DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm'
$expected = 'FA1318C6BE93669BBCB3C7E16A21FF0598483BB6B8D2840F7A6A0E0E2E87569A'
if ((Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash -ne $expected) {
    throw 'SAFETY STOP: candidate hash mismatch'
}
$env:PYTHONPATH = Join-Path $repo 'Python'
python (Join-Path $repo 'Python\\tools\\diagnose_h10_v5_ledger_module_readonly.py') --workbook $candidate
'H10_LEDGER_IDENTITY_EXIT_CODE=' + $LASTEXITCODE
\`\`\`
Return the bounded first-difference output. Review the actual changed VBA logic against the canonical module and prior agreed design before deciding whether the candidate is stale, contains an intentional unmerged change, or is incompatible. Do not copy/replace the module until a line-by-line semantic review is complete and provenance is established. No S–X comparison, production Apply/Restore, or real-patient writes. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance 8/72; privacy/operational acceptance NO.


### 2026-12-12 — V5 VBA mismatch narrowed to first observed case-only difference

Operator reran the read-only module diagnostic. First exact mismatch:
- line 24, column 27: expected \`ws.Rows.Count\`, actual \`ws.rows.count\`.
- Context lines 22–26 show the same statement structure and identifiers; line 26 similarly shows \`.Value\` vs \`.value\`.
- Both module exports remain 546 lines. Workbook opened ReadOnly, macros disabled, no save, no macro execution.
This first mismatch is case-only. VBA identifiers and keywords are case-insensitive, so this observation alone does NOT prove a functional difference. However, only the first mismatch was reported; do not conclude the entire module is equivalent until a whole-source case-insensitive comparison passes.

Updated \`diagnose_h10_v5_ledger_module_readonly.py\` to emit \`MODULE_SOURCE_CASE_INSENSITIVE_MATCH=YES/NO\` based on line-by-line casefolded canonical source, while retaining the strict exact source match as a separate field. Added a test for the new diagnostic. This deliberately does not relax identity acceptance or alter the workbook. Commit \`d47f978df255b4d78bba365df0002e812df3f0c1\`; Actions run **49013727833** queued at checkpoint.

The preceding diagnostic-enhancement CI commit \`62715c13ebbec704a0d21da3d9194b30609741d1\` passed Actions **49013196871**. The first attempt \`27c2e3c4...\` had failed only because an existing test still asserted the old comparator expression; that test was corrected and the correction CI passed.

**Next PC step only after run 49013727833 passes all 4 jobs:** sync latest branch, verify candidate hash, rerun \`diagnose_h10_v5_ledger_module_readonly.py --workbook $candidate\`. Interpret:
- If \`MODULE_SOURCE_CASE_INSENSITIVE_MATCH=YES\`, source differs only by letter case after canonicalization; document as VBA textual casing normalization, while retaining strict hash mismatch as a byte/source identity distinction. Do not copy or replace module.
- If NO, inspect the new first differing line/column and context. No source replacement until semantic differences are reviewed.
No Save, macros, Apply, Restore, or clinical writes. Candidate remains non-promoted pending full evidence; D01.1 IN_PROGRESS / NOT PASSED; acceptance 8/72; privacy/operational acceptance NO.


### 2026-12-12 — Case-insensitive V5 ledger comparison CI closed

Exact source/test commit `d47f978df255b4d78bba365df0002e812df3f0c1`, GitHub Actions run `49013727833`: **4/4 SUCCESS**. Windows complete regression **3,658 passed / 31 warnings**; Ubuntu complete regression **3,657 passed / 1 skipped / 29 warnings**; both synthetic safety jobs SUCCESS. This validates the new diagnostic code, not the private workbook's casefold result. The next operator PC run is the pre-existing hash-pinned ReadOnly macro-disabled `diagnose_h10_v5_ledger_module_readonly.py`, now reporting `MODULE_SOURCE_CASE_INSENSITIVE_MATCH`. Do not infer this field before the operator result; retain strict identity mismatch, no VBA installation or operational acceptance.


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


### 2026-12-12 — Complete literal-sensitive source diagnostic CI GREEN

Exact code/test commit \`1f0d33bfd4e174b32d4c27cba7d0034339a7a6c7\`, GitHub Actions run \`49014071153\`: **4/4 SUCCESS**. Windows full regression: **3,662 passed / 29 warnings**; Ubuntu: **3,661 passed / 1 skipped / 30 warnings**; both synthetic safety jobs SUCCESS. The helper is now CI-verified and ready for one operator-PC read-only rerun, not accepted on private candidate yet. The new aggregate output is \`MODULE_CHANGED_LINES\`, \`MODULE_QUOTED_LITERAL_CHANGED_LINES\`, and \`MODULE_QUOTED_LITERALS_EXACT\`. Interpret casefold YES plus quoted-literals exact YES as same VBA source modulo letter case, including case-preservation of quoted string values; do not infer approved journal runtime, security, or overall workbook acceptance. The strict hash check remains \`MISMATCH\`, so diagnostic exit 3 can be expected. No module replacement or workbook save.


### 2026-12-12 — CRITICAL continuity correction: case-only ledger source issue was ALREADY resolved

The operator caught duplicate testing in the new conversation. Reopened the actual prior-chat Markdown archive in the conversation (\`045-2026-12-12-Ανάπτυξη λειτουργικού demo.md\`) and verified an earlier native result on the SAME \`DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm\` lineage:
\`VBA_READBACK_EXPECTED_LINES=546\`, \`VBA_READBACK_ACTUAL_LINES=546\`, \`VBA_READBACK_CHANGED_LINE_COUNT=54\`, \`VBA_READBACK_CASEFOLD_EQUAL=True\`, no Greek-character loss. This was diagnosed before the successful candidate build. The prior engineering fix is \`Python/rehab_excel/vba_source_equivalence.py::equivalent_vba_readback\`, commit \`316e437cff05a2913675d37a94f609e2dcf12ad9\`, which accepts case-only changes OUTSIDE VBA string literals and compares quoted string literals exactly (including escaped quotes). The same comparator is already imported in \`build_private_v5_ledger_candidate_native.py\`. Prior CI was 4/4 GREEN (run \`48955681106\`).

The operator then ran the actual native candidate build:
\`V5_LEDGER_CANDIDATE=CREATED\`, \`ONLY_LEDGER_VBA_SOURCE_REPLACED=YES\`, \`OTHER_VBA_SOURCE_READBACK_UNCHANGED=YES\`, \`NATIVE_SAVE_REOPEN=PASS\`, \`OUTPUT_SHA256=fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a\`, build exit 0. No macros, Apply or Restore; operational/privacy acceptance remain NO. This directly supersedes attempts to treat later strict SHA mismatch as an unexplained new module-content blocker. The newer strict-hash diagnostic \`MODULE_SOURCE_MATCH=NO\` is expected from Excel's VBA case normalization and **is not grounds to repeat the casefold or string-literal comparison** for this same hash-pinned artifact. The new \`MODULE_QUOTED_LITERALS_EXACT\` helper is redundant with the earlier validated comparator and MUST NOT be requested of the operator without new relevant source changes. The newer helper does not independently resolve other safety gates.

The actual independent candidate acceptance blocker already established in the previous conversation: \`verify_private_v5_ledger_candidate_readonly.py\` returned \`CANDIDATE_CLEAN_SHELL_PREFLIGHT=GREEN\`, \`REASON_CODE=MISSING_REQUIRED_VBA_COMPONENTS\`, \`SAFE_CONTRACT_DETAIL=modDailyInputJournal\`. A separate new-candidate journal installer was attempted and returned \`V5_JOURNAL_COMPLETED_CANDIDATE=SAFETY_STOP\`, \`REASON_CODE=NativeJournalProvisionError\`, and later investigations moved to UserForm/OLE constraints. See \`Documentation/DIOMIL_V5_JOURNAL_OLE_BLOCKER_20261212.md\`; this remains the correct active build blocker, NOT casing of the ledger module. The latest candidate navigation native read-only proof is GREEN, but does not clear OLE/journal or privacy.

**Immediate rule:** no further PC prompts for \`diagnose_h10_v5_ledger_module_readonly.py\` or redundant casing/quoted-literal checks. Before recommending any native test, compare against the real previous-chat Markdown and historical CI/frozen evidence. Do not equate exact source hash mismatch with functional semantic mismatch when the narrow validated \`equivalent_vba_readback\` already passed the native build. No modification of frozen XLSM; operational acceptance 8/72, privacy and operational NO.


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


## 2026-12-13 follow-on source review — five-sheet in-session ownership

Read-only review of `Python/rehab_excel/daily_restore_in_session_vba.py`, the five sheet writers and the authoritative backend identified the next concrete D01.1 blockers. No source was changed in this follow-on review.

1. `ValidateRestoreSheetSet` checks only that the five named worksheets exist. `SyncRestoreSheetSet` then copies one A1-anchored bounding rectangle per sheet, from A1 through the last cell containing a formula/value. It has no per-sheet schema/ownership validation, no target trailing-region reconciliation, and no verification of target protections or shapes/FormControls/OnAction. The rectangle can span both owned and unrelated cells on mixed-purpose sheets such as THERAPIST_DAILY and MASTER_SCHEDULE. The copy is not a sheet-specific write contract.
2. The five current names are DAILY_REPLACEMENT_FACTS, DAILY_CHANGE_LEDGER, THERAPIST_DAILY, MASTER_SCHEDULE, DAILY_STATISTICS. Source-backed boundaries: replacement facts exact A:J with immutable row-1 headers and only J/Status changed; ledger exact A:L or legacy A:S with the just-added explicit mapping; modern therapist panel A:G, legacy panel A:H anchored through legacy R1; MASTER_SCHEDULE has exact supported 11/13-column schemas; DAILY_STATISTICS is a generated A:C report and its clear helper verifies the report title before clearing A:C.
3. `_RestoreOutputBackend._apply_master_projection` currently catches and ignores exceptions from two `PasteSpecial(Paste=-4122)` template-formatting operations, then proceeds to clear/rewrite cells. A format-copy failure can therefore be silently downgraded to success; this needs a fail-closed decision and focused regression before any real use.
4. `_validate_ledger_schema` catches any exception resolving the optional ledger worksheet and treats it as absence; `_mark_ledger_rows` likewise silently returns if the sheet cannot be resolved. This is compatible with a standalone preview source that legitimately has no ledger, but the in-session commit requires the ledger among the five sheets. The CLI has both standalone and `--response` bridge use, so any tightening must distinguish these call modes rather than globally breaking the standalone contract.
5. The in-session transaction saves the live workbook before running the backend, then `SaveCopyAs` creates a rollback copy, copies preview ranges back, and saves. If the commit path errors, it copies the rollback ranges back and saves, but explicitly does not independently reopen/verify that rollback. It retains the rollback snapshot on failure. This is not yet a proven transaction/rollback acceptance.

Efficient next work (no repeated XML/GUID or broad test suites): first add small source-contract tests for the five sheet names, range-copy behavior and fail-closed MASTER formatting; then implement a declarative, sheet-specific preflight/owned-range plan only where writer evidence establishes exact boundaries. For THERAPIST_DAILY, the panel anchor/extent and shape controls must be established on a fresh fictional native workbook; this is a good place for operator visual confirmation if faster than building a detector. For MASTER_SCHEDULE, rely on existing exact 11/13-column schema and formula-template checks, then add a narrow native fixture proving toolbar/header/out-of-schema sentinels survive. Do not blanket-clear or copy entire worksheets. Keep real Restore/Apply disabled.

D01.1 remains IN_PROGRESS / NOT PASSED; acceptance remains 8/72; privacy and operational acceptance NO. The dual-schema CI result and pending native ledger dispatch proof remain as recorded above.


### Follow-on change — MASTER formatting fail-closed (2026-12-13)

During the same read-only D01.1 review, `_RestoreOutputBackend._apply_master_projection` was found to suppress exceptions from two `PasteSpecial(Paste=-4122)` template-formatting operations and continue clearing/rebuilding the MASTER projection. This could let a staged Restore continue after a required format-copy failure. Removed those two silent exception handlers so a formatting failure now aborts the staged write path; added a focused source-contract test. Commit `9f6751e821daa4c16f45a9f81cc3d013295855c1` (implementation) and `9292afb516a5069ba62d90556ca656a4f6c5bda7` (test). CI run `49093399752`: Ubuntu regression 3,674 passed / 1 skipped / 26 warnings; both synthetic safety jobs SUCCESS; Windows regression still running at checkpoint. This is a fail-closed source change only, not native Excel formatting acceptance. D01.1 remains IN_PROGRESS / NOT PASSED; accepted count 8/72.


### 2026-12-13 — MASTER formatting fail-closed exact CI closeout

Follow-up to commits 9f6751e821daa4c16f45a9f81cc3d013295855c1 (implementation) and 9292afb516a5069ba62d90556ca656a4f6c5bda7 (focused source-contract test): exact workflow run 49093399752 is now confirmed 4/4 SUCCESS, including both complete Python regression jobs (Windows and Ubuntu) and both synthetic safety jobs. This closes source/CI verification for the narrow fail-closed MASTER formatting-copy change. It does NOT establish native Excel MASTER formatting acceptance, full five-sheet ownership, or operational Restore acceptance.

The documentation-only follow-up commits 2d07cafea9fa78b1172d90137506a2e118c5a5b0 and a9065bc82a6d401ef22e19082c3b3b4faedb2ae9 also passed their synthetic-safety workflow runs 49093542455 and 49093548386 respectively. Current branch tip at this checkpoint: a9065bc82a6d401ef22e19082c3b3b4faedb2ae9.

Next PC-native gate remains unchanged: after safe fast-forward preserving all untracked files, run only the synthetic Excel COM dual-schema Restore ledger dispatch diagnostic Python/tools/diagnose_daily_restore_ledger_schema_native.py in a fresh output directory. This is fictional-workbook-only; no existing workbook, macros, real Restore/Apply or clinical writes. Do not repeat XML/UID audits or prior native ledger/navigation/OLE tests. Following that, continue sheet-specific ownership preflight design. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — native dual-schema Restore ledger dispatch GREEN

Operator completed `Python/tools/diagnose_daily_restore_ledger_schema_native.py` in native Windows Excel COM using three fresh fictional XLSX fixtures. Exact result: `DAILY_RESTORE_LEDGER_SCHEMA_NATIVE=GREEN`; legacy A:S accepted/mapped YES; modern A:L accepted/mapped YES; malformed schema rejected YES; owned columns only YES; Save/Close/ReadOnly-Reopen YES; existing workbooks opened NO; macros enabled NO; Restore/Apply invoked NO; exit 0. Output: `Excel/previews/DIOMIL_LEDGER_SCHEMA_DISPATCH_NATIVE_20261213_115226`.

This closes only the Python backend's dual-schema ledger dispatch and mapped Status/RestoredAt row-writer native proof. It does not prove embedded VBA module compatibility, whole-sheet ownership, five-sheet synchronization, rollback verification, or operational Restore acceptance. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO. Do not repeat this native test or prior XML/UID/OLE/navigation audits.

Detailed checkpoint and next gate: `Documentation/DIOMIL_RESTORE_LEDGER_NATIVE_ACCEPTANCE_20261213.md`. Next work is source-contract coverage and a fresh fictional native Excel fixture for sheet-specific ownership, prioritizing MASTER_SCHEDULE schema/formula/header sentinels and THERAPIST_DAILY panel/control boundaries. The broad A1-anchored rectangle copy remains unacceptable; real Restore/Apply stays disabled.

## 2026-12-13 — fail-closed Restore ownership gate and contract inventory

Native dual-schema ledger dispatch remains GREEN, but the next in-session Restore operation was found unsafe: `SyncRestoreSheetSet` copied each sheet's A1-anchored meaningful bounding rectangle without per-sheet ownership authorization. The broad copy-back was replaced by an explicit fail-closed `Err.Raise vbObjectError + 2912`; this prevents any sheet copy until all five sheet contracts have independent native acceptance. This is intentionally a safety stop, not Restore completion.

The first CI run for the guard had two stale assertions in the old test file; the corrected tests were committed as `9438eb819b1dc0562929e5f13ea4d45fff180a86` and that exact workflow run `49095548712` passed. The safety jobs for the original guard also passed; only the full regression jobs failed on the two stale assertions.

Added `Python/rehab_excel/daily_restore_sheet_ownership.py` and `Tests/test_daily_restore_sheet_ownership.py`. This is a descriptive, fail-closed inventory for the five sheets: DAILY_REPLACEMENT_FACTS, DAILY_CHANGE_LEDGER, THERAPIST_DAILY, MASTER_SCHEDULE, DAILY_STATISTICS. It records exact evidence still required and explicitly authorizes no sheet for writes. Current CI for inventory/test commits is running; do not claim green until exact latest-head workflow completes.

Next engineering work: build the first isolated native ownership fixture for MASTER_SCHEDULE (11/13-column schema, formula/header/out-of-schema sentinels, objects/protection) and THERAPIST_DAILY (patient-centric patch region, dynamic daily-change panel anchor/extent, FormControls/shapes/OnAction). Then specify and test the remaining three sheet contracts. No real workbook, macro, Restore, Apply, or clinical write is authorized. Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED.


## 2026-12-13 — next native ownership probes located and prepared

Repository inspection found that the focused native diagnostics already exist; do not write duplicate probes:
- `Python/tools/diagnose_master_projection_schema_ownership_native.py`: two fresh fictional XLSX fixtures for MASTER_SCHEDULE 11- and 13-column schemas; checks N/P out-of-schema sentinels, formula, number format, and fill preservation. Macros disabled; no existing workbook; no Restore/Apply.
- `Python/tools/diagnose_therapist_daily_ledger_controls_native.py`: one newly-created fictional XLSM; injects the production `modDailyChangeLedger` source into that synthetic workbook and runs only its refresh macro. Checks empty-ledger no-op, selective owned-control replacement, preservation of foreign controls and program cells, and Save/Close/ReadOnly-Reopen. It sets AutomationSecurity=1 solely for the newly created fixture containing the exact injected module. It never opens an existing workbook and never invokes Restore/Apply.

Added `Tests/test_restore_native_ownership_diagnostics_contract.py` to freeze the scope/safety properties of both existing probes. Added in commit `7b043d6f68996b881242f225d247e71f1d884050`. The native diagnostics are not yet executed in this session. Next PC gate is to run both diagnostics in separate fresh output directories, after latest CI for the new contract test is GREEN. Preserve all outputs on failure; do not rerun prior ledger schema diagnostic.


## 2026-12-13 — MASTER_SCHEDULE native ownership GREEN

Operator executed `Python/tools/diagnose_master_projection_schema_ownership_native.py` in native Windows Excel COM. Exact result: `MASTER_SCHEMA_OWNERSHIP_NATIVE=GREEN`; 11-column schema GREEN; 13-column schema GREEN; out-of-schema N/P sentinels preserved YES; existing workbooks opened NO; macros enabled NO; Restore/Apply invoked NO; exit 0. Output: `Excel/previews/DIOMIL_MASTER_OWNERSHIP_NATIVE_20261213_122848`.

This closes the native projection ownership proof for the two MASTER_SCHEDULE schema variants and the tested N/P value/formula/format/fill sentinels. It does not prove complete worksheet-object ownership or operational five-sheet Restore acceptance. Next remaining PC-native probe already exists: `Python/tools/diagnose_therapist_daily_ledger_controls_native.py`. It creates a new fictional XLSM, installs only the production daily-change ledger VBA module into that synthetic file, and tests empty-ledger no-op, selective owned control refresh, foreign controls/shapes, program-cell preservation and Save/Close/ReadOnly-Reopen. It does not open existing workbooks or invoke Restore/Apply. Run only this probe next; do not repeat the MASTER or ledger schema tests. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — native MASTER_SCHEDULE and THERAPIST_DAILY ownership GREEN

Operator executed both existing native Windows Excel COM diagnostics at 12:28 and 12:31.

MASTER exact result:
```
MASTER_SCHEMA_OWNERSHIP_NATIVE=GREEN
MASTER_11_COLUMN_SCHEMA=GREEN
MASTER_13_COLUMN_SCHEMA=GREEN
OUT_OF_SCHEMA_N_P_SENTINELS_PRESERVED=YES
EXISTING_WORKBOOKS_OPENED=NO
MACROS_ENABLED=NO
RESTORE_OR_APPLY_INVOKED=NO
MASTER_OWNERSHIP_EXIT_CODE=0
```
Output: `Excel/previews/DIOMIL_MASTER_OWNERSHIP_NATIVE_20261213_122848`.

THERAPIST exact result:
```
LEDGER_SOURCE_MATCH=YES
LEDGER_EXPECTED_LINES=546
LEDGER_ACTUAL_LINES=546
THERAPIST_DAILY_LEDGER_NATIVE=GREEN
EMPTY_LEDGER_NOOP=YES
FOREIGN_CONTROLS_PRESERVED=YES
PROGRAM_CELLS_PRESERVED=YES
SAVE_CLOSE_REOPEN=YES
EXISTING_WORKBOOKS_OPENED=NO
RESTORE_OR_APPLY_INVOKED=NO
THERAPIST_OWNERSHIP_EXIT_CODE=0
```
Output: `Excel/previews/DIOMIL_THERAPIST_OWNERSHIP_NATIVE_20261213_123152/FICTIONAL_THERAPIST_DAILY_LEDGER.xlsm`. The production embedded ledger VBA source was read back from the fictional XLSM and matched exactly (546 lines; SHA256 1e4c23135e5955f249de112c6c5e5fd2ee27821cfafe974ac9bffe427fc1f347).

These close the synthetic native ownership probes for MASTER_SCHEDULE, THERAPIST_DAILY panel/control renderer, and embedded ledger module source identity. They do NOT close the in-session five-sheet Restore transaction or operational acceptance.

Previously completed native ownership proofs also include DAILY_CHANGE_LEDGER Python dual-schema dispatch (A:L and A:S) and DAILY_REPLACEMENT_FACTS Python status-only worker; however, the latter's detailed native result is not yet surfaced in this checkpoint and must not be inferred from its source/test existence. DAILY_STATISTICS A:C bounded-clear native proof is implemented but not yet executed in this current sequence.

Next PC native probes, no repetition:
1. `Python/tools/diagnose_daily_replacement_facts_ownership_native.py` — exact A:J schema, J-only status write, malformed/duplicate/missing fail-before-write, K/L and unrelated row sentinels, very-hidden sheet, Save/Close/ReadOnly-Reopen.
2. `Python/tools/diagnose_daily_statistics_owned_range_native.py` — A:C report clear only, D:XFD data/formula/format and shape preservation, foreign title refusal, Save/Close/ReadOnly-Reopen.

D01.1 remains IN_PROGRESS / NOT PASSED; acceptance remains 8/72; privacy and operational acceptance NO. Keep the explicit fail-closed in-session Restore guard. No real Restore/Apply or clinical writes.


## 2026-12-13 — all five sheet-specific native ownership probes GREEN

Operator completed the remaining two native Windows Excel COM probes:
- DAILY_REPLACEMENT_FACTS: GREEN; exact A:J headers validated; only selected J/Status changed; VeryHidden state preserved; malformed, duplicate-ID, and missing-ID cases rejected; Save/Close/ReadOnly-Reopen YES; existing workbooks NO; macros NO; full Restore/Apply NO; exit 0. Output: `Excel/previews/DIOMIL_FACTS_OWNERSHIP_20261213_123437`.
- DAILY_STATISTICS: GREEN; A:C bounded report clear/rebuild; D:XFD data/formula/format and shape sentinels preserved; foreign title refused without mutation; Save/Close/Reopen YES; existing workbooks NO; Restore/Apply NO; exit 0.

Together with the immediately preceding native results:
- MASTER_SCHEDULE: 11- and 13-column schemas GREEN; out-of-schema N/P sentinels preserved.
- THERAPIST_DAILY: ledger source identity exact (546 lines and SHA256), empty-ledger no-op, foreign controls and program cells preserved, Save/Close/Reopen GREEN.
- DAILY_CHANGE_LEDGER: modern A:L and legacy A:S dispatch GREEN; malformed schema rejected; owned columns only; Save/Close/ReadOnly-Reopen GREEN.

This closes the five isolated sheet-specific native ownership probes. It does NOT prove the integrated five-sheet in-session Restore transaction, all-sheet preflight/commit ordering, target object/protection parity across the full transaction, rollback after partial commit, or operational acceptance. The broad SyncRestoreSheetSet copy remains fail-closed (vbObjectError + 2912). Do not remove the guard yet.

Next engineering gate: design and implement a transaction coordinator that:
1. preflights all five source/target sheets and exact ownership/schema contracts before first write;
2. captures owned-cell and relevant non-cell object snapshots for all five targets;
3. commits only each sheet's explicitly accepted owned regions (never A1 bounding rectangles);
4. verifies all five target projections;
5. on any failure, restores snapshots and independently verifies rollback after Save/Close/ReadOnly-Reopen;
6. preserves ledger row identity and dual-schema dispatch;
7. refuses operation if any sheet has not been explicitly accepted or any shape/control/protection contract is unresolved.

Start with source-level contract tests and a synthetic fault-injection model of the five-sheet coordinator. Then build a disposable native Excel COM fixture that fails deliberately at each commit stage to prove full rollback. No real Restore/Apply or clinical writes. D01.1 remains IN_PROGRESS / NOT PASSED; acceptance remains 8/72; privacy and operational acceptance NO.


## 2026-12-13 — five-sheet transaction protocol model added

After all five isolated sheet ownership native probes returned GREEN, added a pure-Python transaction protocol model at `Python/rehab_excel/daily_restore_transaction.py` and fault-injection tests at `Tests/test_daily_restore_transaction.py`.

The model enforces exact five-sheet ordering; completes all preflights and snapshots before the first write; commits only through per-sheet adapters; verifies all five projections after commit; and, on any commit/verification exception, restores every captured sheet in reverse order (including the possibly partially-written failing sheet) and independently verifies every restored snapshot. Any rollback failure is reported as UNVERIFIED, never success.

This is a testable protocol model only. It is NOT wired to Excel COM/VBA and does not authorize production writes. The in-session VBA guard `vbObjectError + 2912` remains in place. Next work is to test the model in CI, then build a disposable native Excel COM fault-injection fixture and only afterwards design the production adapter/bridge integration. A successful model test is not native rollback proof.


## 2026-12-13 — native COM rollback fault-injection probe prepared

The transaction protocol model and fault-injection unit tests passed the full GitHub Actions regression run `49099181315` (success) at HEAD `37bece4034aabee1ecf2f662ee7aea228e35d687`.

Added `Python/tools/diagnose_daily_restore_transaction_native.py` and `Tests/test_daily_restore_transaction_native_contract.py`. The native diagnostic creates five disposable fictional XLSX workbooks, injects a failure after each of the five sheet adapters has written its owned A2:B3 fixture region, exercises the coordinator rollback, then saves/closes/reopens read-only and verifies all five regions plus foreign D4 values and H20 formulas. It opens no existing workbook, enables no macros, and never invokes production Restore/Apply. This is native proof of the coordinator's COM adapter protocol only, not production sheet adapters or clinical workbook acceptance.

The native diagnostic has NOT been executed yet. Next step after CI green: operator runs this one native command on Windows Excel. If it passes, next design work is the production-specific owned-range adapter contracts and non-cell object snapshots; the VBA `vbObjectError + 2912` guard remains until those are independently implemented and accepted. No operational acceptance.


## 2026-12-13 — P0 native five-sheet coordinator rollback GREEN

Operator executed `Python/tools/diagnose_daily_restore_transaction_native.py` in native Windows Excel COM. Exact aggregate result: `DAILY_RESTORE_TRANSACTION_NATIVE=GREEN`; `FAILURE_POINTS_TESTED=5`; `ALL_FIVE_SHEETS_ROLLED_BACK_AND_REOPEN_VERIFIED=YES`; `EXISTING_WORKBOOKS_OPENED=NO`; `MACROS_ENABLED=NO`; `PRODUCTION_RESTORE_INVOKED=NO`; exit code 0. Output: `Excel/previews/DIOMIL_RESTORE_TRANSACTION_NATIVE_20261213_131032`.

This closes only the synthetic native coordinator COM fault-injection probe. The diagnostic uses generic fictional A2:B3 regions and does not exercise production-specific adapters or the in-session VBA bridge. Keep `vbObjectError + 2912` fail-closed. Do not invoke real Restore/Apply.

**Next:** P1 production-specific adapter design/implementation, grounded in the existing five sheet writers and native ownership evidence. Require all-five preflight, owned-cell plus relevant object snapshots, exact per-sheet writes, post-write verification, and independently verified rollback. Add production-adapter synthetic fault injection and native Save/Close/ReadOnly-Reopen proof before considering any bridge integration. No repeated isolated probes.

At the time of the native probe, live branch HEAD was `284dc84cde76a1156b654dc37a92fa96c0054b99`. Exact-head GitHub Actions run `49101403884` completed 4/4 SUCCESS. The live branch subsequently advances with this documentation update. Official acceptance remains 8/72; privacy and operational acceptance remain NO.


## 2026-12-13 — P1 in-session Restore ledger preflight hardened

Closed the known optional-ledger gap for the in-session Excel/VBA bridge while preserving standalone preview compatibility.

- `_RestoreOutputBackend(require_ledger=True)` now fails closed if `DAILY_CHANGE_LEDGER` is missing.
- This preflight runs before `_apply_master_projection` and all business writes.
- Missing-ledger tolerance remains only for standalone preview mode.
- CLI sets `require_ledger=True` exactly when `--response` is used by the VBA bridge.
- Focused tests cover required vs optional behavior and CLI wiring.

Commits: `9b4812b1cd62af0b8f2c9ef08dc889662852dd52`, `4315e4709184e4ff5e42b67edbde8ce80a0eca3f`.

Exact-head GitHub Actions run `49103977128`: 4/4 SUCCESS. Windows 3,711 passed / 25 warnings; Ubuntu 3,710 passed / 1 skipped / 24 warnings; both synthetic safety jobs SUCCESS.

This does not complete P1 production adapters and does not authorize removal of `vbObjectError + 2912`. Next: implement and prove production-specific adapters for all five sheets with complete preflight, owned-cell and non-cell snapshots, commit verification, and independently verified rollback. Keep the approved shell and embedded ledger/VBA identity unresolved until positively established. Official acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — P1 embedded ledger renderer/schema parity

The in-session bridge now fails closed unless the VBA renderer's declared schema matches the exact ledger header signature detected by Python.

Modern module marker: `MODERN_A_L`.
Legacy module marker: `LEGACY_A_S`.
Required bridge mode calls `DailyChangeLedgerSchemaVersion()` before any business write and compares it to the classifier result. Missing marker or mismatch stops the staged Restore. Standalone preview remains backward-compatible.

Code commits: `98d8ca7bfebbe5a18de65028b33acaa916a8350b`, `f21e006b7de8596f0748a569ecbbf3c7ab2e0975`, `c66fa0eee1f7e05a966a6322abccf0a8cd8b9633`. Tests/diagnostic commits: `1a3dcbd20daf931af05fe9eb6dce0a2b8829e75f`, `a00832d46afae6518cf91bae225896738bcc5763`, `3b850b2f104f7f52f177175420bab30530dee9cc`, `35b62908cec989317892ac5edef5da8b852725e0`, `0077fdfcf58a7cf96ff1e5bd62acf36818568f07`.

Exact-head CI run `49104331692`: 4/4 SUCCESS. Windows 3,715 passed / 29 warnings; Ubuntu 3,714 passed / 1 skipped / 26 warnings; both synthetic safety jobs SUCCESS.

**Next PC-native step:** after safe fast-forward to the live branch tip, run the already-existing updated `Python/tools/diagnose_therapist_daily_ledger_controls_native.py` once with a fresh `Excel/previews/DIOMIL_THERAPIST_LEDGER_MARKER_NATIVE_<timestamp>` output directory. Expected new line: `LEDGER_SCHEMA_MARKER=MODERN_A_L`; all prior THERAPIST_DAILY ownership assertions must remain GREEN. This is a new code-path proof in a fresh fictional XLSM, not a repeat of the old test; no existing workbook and no production Restore/Apply. If not at PC, continue source work and defer only this native proof.

Keep `vbObjectError + 2912` active. Production-specific five-sheet adapters remain the next engineering gate; actual approved shell provenance and installed VBA identity remain unresolved. Official acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — refreshed archive cross-check and ownership inventory status

The refreshed 46-conversation export confirms the private V5 candidate history. The candidate `DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm` was successfully built from V5 with SHA-256 `fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a`; only ledger VBA source was replaced and native Save/Reopen passed. However, the independent application-contract verification stopped with `ApplicationContractError`, and the later private XML review still has 21 unknown pairs (20 phone-like, 1 identifier-like). Privacy/operational acceptance remain NO. This is a private candidate, not an approved final `--shell`. Do not rebuild it or repeat completed XML audits without a specific new finding.

Updated `daily_restore_sheet_ownership.py`: each of the five isolated native probes now correctly reads `NATIVE_GREEN`; all five remain `BLOCKED_` for integrated adapter/transaction acceptance. This is a status correction only, not write authorization.

Inventory commits: `f30e3883f7b484942e0b086fbfa96483a501bd56`, `5b5f7c2a46988d6ee6ffcc28174911bbbc86ceb5`, `a87665f7b9280d40d41cb0ec42ddfb7213add9c9`, `dff57b3e2f3a7340ba3f0d2e29f61155b2123687`. Exact-head CI run `49104696039`: 4/4 SUCCESS; Windows 3,716 passed / 29 warnings; Ubuntu 3,715 passed / 1 skipped / 29 warnings; both synthetic safety jobs SUCCESS. An earlier run exposed stale assertions, which were corrected before this final GREEN run.

Next operator-PC test remains the already-existing updated `diagnose_therapist_daily_ledger_controls_native.py`, once, with a fresh output directory, to verify the new `MODERN_A_L` marker in native Excel. No existing workbook or production Restore/Apply is used. Continue source work in parallel until that native proof is needed.

P1 production-specific five-sheet adapters are still not implemented. Keep `vbObjectError + 2912`. Actual final shell identity, privacy acceptance, and operational acceptance remain NO; official acceptance remains 8/72.


## Next operator-PC action — native ledger schema marker proof

The last known PC checkpoint after the P0 coordinator test is local HEAD `284dc84cde76a1156b654dc37a92fa96c0054b99`. The current GitHub branch has 22 commits ahead, touching exactly these 12 paths:

```
Documentation/DIOMIL_HISTORY_RECONCILIATION_20261213.md
Documentation/DIOMIL_NEXT_SESSION_HANDOVER.md
Python/rehab_excel/daily_change_ledger_in_place_vba.py
Python/rehab_excel/daily_change_ledger_vba.py
Python/rehab_excel/daily_restore_sheet_ownership.py
Python/tools/diagnose_therapist_daily_ledger_controls_native.py
Python/tools/restore_daily_replacement_facts.py
Tests/test_authoritative_bulk_daily_restore.py
Tests/test_daily_change_ledger_in_place_vba.py
Tests/test_daily_change_ledger_vba.py
Tests/test_daily_restore_sheet_ownership.py
Tests/test_restore_native_ownership_diagnostics_contract.py
```

After the documentation update commit that follows this entry, sync only if local branch is exactly the recorded old HEAD, tracked worktree is clean, remote HEAD equals the documented new HEAD, and incoming file list matches exactly. Preserve the full untracked inventory and stop on any mismatch.

Then run the already-existing updated `Python/tools/diagnose_therapist_daily_ledger_controls_native.py` once with a fresh `Excel/previews/DIOMIL_THERAPIST_LEDGER_MARKER_NATIVE_<timestamp>` output directory. New expected line: `LEDGER_SCHEMA_MARKER=MODERN_A_L`; the aggregate must remain `THERAPIST_DAILY_LEDGER_NATIVE=GREEN`, exit 0. This test creates only a fictional XLSM, injects the production VBA module, and checks Save/Close/ReadOnly-Reopen; no existing workbook, no real patient data, no production Restore/Apply.


## Collaboration protocol — confirmed in conversations 045 and 046

The operator's standing instruction is **continue automatically**:
- Move from each completed task to the next without waiting for “OK”; “OK” is not an approval gate.
- Stop only for an explicit user stop, a genuine user decision/clarification, an operator-PC/native test, or a real safety stop.
- Continue all source review, GitHub work, code changes, CI inspection and documentation updates within the active work turn; do not claim background work continues after a response has ended.
- Do not repeat successful tests without a source change or a concrete new reason.
- Prefer a quick human visual/manual check when it is faster and sufficient for simple recognizable content; retain automated tests for integrity, safety, identity and behavior.
- Do not ask the operator to perform work that can be completed directly through the connected GitHub tools.
- Keep the handover current so a new chat can resume without reconstructing the plan. A refreshed raw conversation ZIP is needed only when the new chat must include the complete transcript through the intervening conversation; the GitHub handover/history reconciliation carries the technical checkpoint.

This protocol is an existing instruction recovered from the supplied 46-conversation export, not a new preference request.


### PC sync checkpoint correction

Two documentation-only commits followed the first PC-action entry. The current live branch tip is now `dc948b212759961f936430f2fa21bd0c67ffd038`, **24 commits ahead** of the last known local P0 checkpoint `284dc84cde76a1156b654dc37a92fa96c0054b99`. The same exact 12 incoming paths listed above remain the complete compare result. Use `dc948b212759961f936430f2fa21bd0c67ffd038` as the expected remote/final HEAD for the safe fast-forward. No code changed after the GREEN exact-head regression at `dff57b3e2f3a7340ba3f0d2e29f61155b2123687`; later commits are documentation only.


## 2026-12-13 — native modern ledger marker test completed GREEN

Operator executed `Python/tools/diagnose_therapist_daily_ledger_controls_native.py` with output `Excel/previews/DIOMIL_THERAPIST_LEDGER_MARKER_NATIVE_20261213_134506/FICTIONAL_THERAPIST_DAILY_LEDGER.xlsm`.

Results: `LEDGER_SOURCE_MATCH=YES`; 550/550 lines; exact expected/actual SHA-256 `29c9f9ab65a7a291e09bc9b1c41a786d4fe2d959c6c2ad17b398fc07d4a3d941`; `LEDGER_SCHEMA_MARKER=MODERN_A_L`; `THERAPIST_DAILY_LEDGER_NATIVE=GREEN`; empty-ledger no-op, foreign controls, program cells and Save/Close/Reopen all YES; existing workbooks opened NO; Restore/Apply invoked NO; exit 0.

This closes the pending native synthetic modern renderer marker proof. Do not repeat this diagnostic. It proves modern VBA module readback/marker and isolated THERAPIST_DAILY renderer invariants only; it does not identify the final approved shell, prove the legacy A:S module in that shell, or integrate the sheet into five-sheet Restore.

Live branch HEAD at result checkpoint: `7ce04bb1f081e70102b5b02b2292682dd90c3471`; exact-head Actions run `49105128350` SUCCESS. The live branch advances with documentation update.

**Next:** continue P1 production-specific adapter implementation. No additional isolated native test is needed before source work. Build explicit adapter contracts for all five sheets using existing writer/schema evidence; preflight and snapshot all five before mutation; preserve relevant controls/shapes, formulas, merged regions, widths, visibility, and out-of-scope sentinels; verify commit and rollback independently. Keep `vbObjectError + 2912` active. Official acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — P1 first production-adapter tranche complete (source + CI)

Implemented `DailyReplacementFactsRestoreAdapter` and `DailyChangeLedgerRestoreAdapter` in `Python/rehab_excel/daily_restore_sheet_adapters.py`. Facts adapter validates exact A:J schemas, selected unique IDs, immutable A:I equality, ACTIVE target/RESTORED preview status, and snapshots/writes/verifies only J plus VeryHidden visibility. Ledger adapter validates exact modern A:L or legacy A:S schema in both workbooks, checks the embedded VBA schema marker in both, enforces selected ChangeID uniqueness and source/target row-presence parity, compares immutable fields through DisplayRow, and snapshots/writes/verifies only mapped Status/RestoredAt cells. Both reject protected targets and formulas in owned cells. Missing ledger history is allowed only when the selected ID is absent in both source and target, matching current authoritative backend semantics.

Added mocked adapter tests. Final exact-head CI run `49105926983` on `2895fc134410c1d663099cc45f0746e1f9673789`: 4/4 SUCCESS; Windows 3,723 passed / 29 warnings; Ubuntu 3,722 passed / 1 skipped / 27 warnings; both synthetic safety jobs SUCCESS. Intermediate defects in the first attempts were corrected before this final GREEN run.

**Important boundary:** these two adapter classes are not yet integrated with `execute_restore_transaction` or the VBA `SyncRestoreSheetSet`. No production Restore/Apply or native Excel integration was run. Keep `vbObjectError + 2912` active.

**Next work:** implement the remaining THERAPIST_DAILY, MASTER_SCHEDULE and DAILY_STATISTICS adapters from existing native/source evidence; then assemble all five in the transaction coordinator, add full synthetic five-adapter fault injection, and only then prepare one native Excel COM integration diagnostic. Do not repeat the successful facts/ledger isolated probes or the just-completed mocked regression absent source change. Official acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — Five-adapter Restore native acceptance gate prepared

The next exact PC task is now prepared and documented in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`. Read that file before running anything; it contains the safety boundary, exact PowerShell command, expected output markers, and stop conditions.

Source checkpoint tested by exact-head GitHub Actions: `5b67cfacd60818acc432a8891e3042a3e41cf77e`, run `49115157685`, all 4 jobs SUCCESS:
- Windows complete regression: 3,759 passed / 30 warnings.
- Ubuntu complete regression: 3,758 passed / 1 skipped / 28 warnings.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

The new disposable native diagnostic `Python/tools/diagnose_daily_restore_production_adapters_native.py` now tests one successful five-adapter commit and five post-commit failure injections, with Save/Close/ReadOnly-Reopen verification. Its fixture specifically uses `ChangeType=replacement`. Reopen assertions now cover facts A:I/J and visibility; ledger A:I/J/K/L and visibility; therapist panel content/anchor, schedule sentinels, widths, foreign controls and OnAction; master formula templates and N/P sentinels; and statistics report identity, keys, values, widths and D-column sentinels. The diagnostic binds the isolated Excel instance explicitly, avoiding an ambiguous active-instance lookup.

**Native Excel result is still PENDING.** No production workbook, patient data, Restore or Apply was used. The VBA guard `DailyRestoreNativeAccepted = False` / `vbObjectError + 2912` remains closed. The only next operator action is the documented synthetic native test on Windows Excel. If it fails, preserve the complete output and generated synthetic files; do not rerun or delete them before diagnosis.

Acceptance remains 8/72; D01.1 IN_PROGRESS / NOT PASSED; privacy and operational acceptance NO.


## 2026-12-13 — Native five-adapter Restore diagnostic first-run result

The first PC execution stopped safely with exit code 2. Source verification itself was GREEN: `LEDGER_SOURCE_MATCH=YES`, 798/798 lines, SHA256 matched. The actual stop was `NameError: name 'Path' is not defined` in the therapist Restore adapter preflight. This was corrected in commit `5cc4394f2b1b8f877543599e83cba3bce283a1fe` by importing `pathlib.Path` and adding a regression test.

Exact-head CI run `49116202002` passed all four jobs:
- Ubuntu synthetic safety: 233 passed.
- Ubuntu full regression: 3,759 passed, 1 skipped.
- Windows synthetic safety: 233 passed.
- Windows full regression: 3,760 passed.

The same native run displayed a separate Excel VBA dialog from `RefreshDailyChangeLedgerView`: `Permission denied`. The current VBA renderer catches the error and displays only its description, not the failing line/stage. This is not yet explained and is NOT accepted as GREEN. The preserved output folder is `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_153016`; the synthetic workbook `FICTIONAL_RESTORE_TEMPLATE.xlsm` should be inspected before rerunning the integrated native test. The complete details are in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`.

No production workbook or patient data was used. Restore gate remains closed. Do not repeat the already-passed source-marker/ledger-schema test; diagnose only the integrated fixture's renderer Permission denied, then rerun the integrated native acceptance once the cause is resolved.


## 2026-12-13 — Uploaded native template inspected; renderer diagnosis instrumented

The operator uploaded `FICTIONAL_RESTORE_TEMPLATE.xlsm` from the first native run (63,742 bytes; SHA256 `0720ffdf63d3542c8243798be27a387f5ae88287cfe6784ba07a50371c8d111d`). It is a valid synthetic XLSM with the six expected sheets and embedded VBA. The sheets are unprotected; facts and ledger are VeryHidden. The active replacement data and panel controls are present. The panel was successfully rendered at rows 21–25, proving the first `RefreshDailyChangeLedgerView` call in `_create_template` completed. The Permission denied is therefore not demonstrated to originate in that first render; the next renderer call is in `_create_preview`, when the copied template is refreshed after status changes.

The uploaded template also exposed a separate fixture bug: MASTER_SCHEDULE formulas were assigned before the local PATIENT_PLANNER sheet existed, so Excel stored them as missing external-workbook references (`=[1]PATIENT_PLANNER!D2`, `xlPathMissing`, `refreshError=1`). The fixture builder now creates/populates PATIENT_PLANNER before assigning master formulas.

The disposable native diagnostic now instruments only its synthetic VBA copy of `RefreshDailyChangeLedgerView`: it captures the renderer stage and original VBA error number/description and raises a COM-visible error rather than showing the generic modal dialog. Production VBA source and Restore gate are unchanged.

Commits:
- Path import fix: `5cc4394f2b1b8f877543599e83cba3bce283a1fe`.
- Instrumentation and local planner formula-order fix: `c3660abac1ce5c5750a09509d0d751c63d6a1b98`.
- Instrumentation contract test correction: `84001cc3c85cb0c4ff11282a713e9442b18d7735`.

The exact-code-head CI run `49117114332` completed SUCCESS with all four jobs green:
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.
- Ubuntu full regression: 3,761 passed, 1 skipped, 27 warnings.
- Windows full regression: 3,762 passed, 30 warnings.

The source code tested is `84001cc3c85cb0c4ff11282a713e9442b18d7735`. Later documentation-only commits record the results without changing the tested source.

The previous output folder remains `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_153016`. If `FICTIONAL_RESTORE_PREVIEW_TEMPLATE.xlsm` still exists there, inspect it as it is the post-second-render artifact. Otherwise, after the exact-head CI is GREEN, rerun the documented integrated native test once with the instrumented diagnostic to obtain the precise renderer failure stage. Do not rerun the old diagnostic or repeat the standalone ledger schema test. Restore gate remains CLOSED.


## 2026-12-13 — Renderer Permission denied diagnosed from both generated XLSM files

The operator uploaded `FICTIONAL_RESTORE_TEMPLATE.xlsm` and `FICTIONAL_RESTORE_PREVIEW_TEMPLATE.xlsm`. Direct ZIP/XML/VML inspection established that the preview retained old `ekaLedger_Restore_2`, `ekaLedger_RestoreSelected`, and `ekaLedger_RestoreAll` buttons, removed `ekaLedger_Select_2`, and added an unnamed `Button 12` in the old Restore Selected position. VML showed the existing owned buttons' `FmlaMacro` values serialized with Excel's current-workbook prefix, e.g. `[0]!RestoreSelectedDailyChanges`.

The VBA ownership predicate compared `Shape.OnAction` with the bare macro name. It failed to recognize those workbook-qualified owned buttons; then the renderer created a new Form Control and failed to assign its already-occupied expected name. This is the evidence-backed cause of the second-refresh failure that surfaced as `Permission denied`. The old attempt did not capture the numeric VBA error, but the corrected synthetic instrumentation records the exact renderer stage and original error number/description if it recurs.

Fixed in source:
- Added `DailyLedgerActionMatches`, accepting bare action, Excel's `[0]!` current-workbook qualifier, and explicit current-workbook name; rejecting other workbook qualifiers.
- Applied it to row Restore, Restore Selected, and Restore All ownership checks.
- Added regression test.
- Native readback now normalizes qualified actions and rejects stale restored-row controls and any unnamed default `Button <n>`.
- Current native diagnostic creates `PATIENT_PLANNER` before assigning `MASTER_SCHEDULE` formulas; the earlier uploaded output predates this fixture-order correction.

Current tested HEAD before documentation-only updates: `158c8bd54be93f2b25e81c2801a314cff862c1f0`; exact-head CI run `49117770545`, all 4 jobs SUCCESS:
- Ubuntu synthetic safety 233 passed.
- Windows synthetic safety 233 passed.
- Ubuntu regression 3,763 passed, 1 skipped.
- Windows regression 3,764 passed.

The full evidence, exact next PowerShell command, safety boundaries, and expected output are in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`. Next task is one fresh native Excel run from the corrected source in a NEW timestamped output folder. Do not reuse the preserved first-run fixtures. Require clean worktree and exact branch before `git pull --ff-only`.

**Native five-adapter acceptance remains PENDING.** Restore gate remains CLOSED. If the new run fails, preserve the complete output and synthetic files; the instrumented error should include `DIOMIL_RENDER_STAGE` and `ORIGINAL_VBA_ERROR`. Do not repeat the already-green source-marker/ledger-schema probes.


## 2026-12-13 — Second native attempt: diagnostic-only line-ending mismatch

The operator ran the native diagnostic in `Excel\previews\DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_155503`. Ledger source validation was GREEN: 820 expected/actual lines and identical expected/actual SHA256 `a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7`. It then stopped because the synthetic instrumentation could not find a VBA declaration anchor ending in LF. VBIDE COM can return CRLF, so this is a harness source-text normalization defect, not an Excel renderer or Restore adapter failure. Exit 2; output folder must be preserved.

Fixed the diagnostic harness to normalize CRLF/CR/LF to LF before anchor matching and restore CRLF before CodeModule.AddFromString. Added mixed-line-ending round-trip regression test.
- `fc0e25acaf553aca29b915498fa7abf26b1bc7e0` normalize helper and use.
- `79d0a06c6630ae8fe86f6945b4859a6c9fe69726` correct literal escape sequences.
- `fd84380c8ec32400d7f3b332d2a2c84a6eedcc21` contract test.

Important: the operator's worktree check reported dirty, but the interactive session continued with `git pull --ff-only`, which successfully fast-forwarded local HEAD from `bbfe3a2a` to `edd7f0a8`. Current local modifications/untracked files are unknown. Do not instruct reset/clean/stash or another pull until the operator reports:
```powershell
git branch --show-current
git rev-parse --short HEAD
git status --short
git diff --stat
git diff --name-only
git ls-files --others --exclude-standard
```
Preserve and inspect all local changes before reconciling with latest remote. Do not rerun native until exact-head CI is green and local worktree is understood. Preserve the failed output folder; next native run must use a new timestamped folder.

Full incident record and next-step safety guidance: `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`.

**Five-adapter native acceptance remains PENDING. Restore operational gate remains CLOSED.**


The VBIDE line-ending correction is now CI-GREEN at code/test commit `fd84380c8ec32400d7f3b332d2a2c84a6eedcc21`, run `49118557645`, all 4 jobs SUCCESS:
- Ubuntu synthetic safety 233 passed.
- Windows synthetic safety 233 passed.
- Ubuntu regression 3,764 passed, 1 skipped.
- Windows regression 3,765 passed.

The detailed incident record is updated in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`. The only next user action is to report local branch/HEAD and dirty-worktree details using the inspection commands in that file. Do not run another pull or native test until local changes are understood and preserved. Native five-adapter acceptance remains PENDING; Restore gate remains CLOSED.


## 2026-12-13 — Third native attempt: VBIDE instrumentation anchor whitespace mismatch

The user synchronized local Git successfully (`DIOMIL_GIT_SYNC=GREEN`) and ran the corrected native diagnostic in `Excel\previews\DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_161029_919`. Source verification was GREEN: 820/820 lines, SHA256 `a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7`. The diagnostic then stopped at the exact `lastLedgerRow = wsLedger.Cells(...)` instrumentation anchor, exit 2. This is a second diagnostic-harness text-match issue, not a production renderer/adapter failure. Preserve that output folder.

Added whitespace-tolerant `_replace_vba_instrumentation_anchor` with candidate-line diagnostics and routed all synthetic renderer replacements through it. Added regression test using tabs, trailing spaces, and CRLF.
- `0a7dec03076faa7a6ed77cb9a635d363de2b0886` matcher.
- `b21e8aea03a3c1a54df38b113be1262969ca092d` regex escape correction.
- `494eb29799e8cccff1ed9edac9c145e8a46dd3a2` regression test.

Exact-head CI run `49120008633` must be confirmed green before next PC run. Technical evidence and safe sync instructions are in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`.

Local repo was synchronized to HEAD `fb4f961351079e8ae9844443b53f3f94b0a979b9` before the third attempt. Known untracked historical logs, Forensic_Backups, Preview, and synthetic workbooks remain preserved. The next code/test commits only modify the diagnostic Python script and its contract test. After CI green, fast-forward only after verifying branch and exact local HEAD, no tracked modifications, and no untracked collisions with those two paths. Never clean/reset/stash or bulk-add the untracked files.

Native five-adapter acceptance remains PENDING. Production Restore gate remains CLOSED.


The whitespace-tolerant renderer instrumentation matcher is CI-GREEN at code/test HEAD `494eb29799e8cccff1ed9edac9c145e8a46dd3a2`, workflow run `49120008633`, all 4 jobs SUCCESS:
- Windows synthetic safety 233 passed.
- Ubuntu synthetic safety 233 passed.
- Windows complete regression 3,766 passed.
- Ubuntu complete regression 3,765 passed, 1 skipped.

Native Excel COM execution is still required. The exact next action and current safety conditions are in `Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md`. Local HEAD after prior sync was `fb4f961351079e8ae9844443b53f3f94b0a979b9`; preserve all known untracked history/backups/previews. Incoming code/test changes are limited to the native diagnostic Python script and its contract test. Verify exact local HEAD, no tracked modifications, and no untracked collisions before fast-forwarding. Then execute one fresh native run in a new timestamped folder. Do not clean/reset/stash or bulk-add untracked files.

Native five-adapter acceptance remains PENDING; production Restore gate remains CLOSED.


## 2026-12-13 — VBIDE case-insensitive anchor matching CI-GREEN; next action is PC native execution

The third native attempt had stopped before adapter execution because VBIDE returned VBA keyword casing such as `Rows.count` and `.row`, while the diagnostic expected `Rows.Count` and `.Row`. The whitespace-tolerant matcher was therefore extended with `re.IGNORECASE`; candidate-line diagnostics also compare case-insensitively. Its regression fixture now includes the lower-case variants.

Commits:
- Matcher correction: `10400c5cf4263eb98968ca983b8698fb3d412cc1`.
- Regression test: `cd5cb7b69567374b08147abe980129ee5558a18a`.

Exact-head workflow run `49122266727` for HEAD `cd5cb7b69567374b08147abe980129ee5558a18a`: all 4 jobs SUCCESS:
- Ubuntu synthetic safety: 233 passed.
- Windows synthetic safety: 233 passed.
- Windows complete regression: 3,766 passed.
- Ubuntu complete regression: 3,765 passed, 1 skipped.

The current branch is `work/afternoon-medical-scope-20261115`. Compared with the last known local HEAD `fb4f961351079e8ae9844443b53f3f94b0a979b9`, remote branch is ahead by 9 commits, with no divergence. Changes are confined to the two continuity documents, the native diagnostic Python script, and its contract test. The PC's current worktree state has NOT been re-observed; do not assume it is clean.

Next PC action: inspect and preserve the local worktree before any pull. Verify branch, full HEAD, status, tracked diff, and untracked files. Do not reset, clean, stash, checkout, or bulk-add. The untracked historical logs, Forensic_Backups, Preview, and synthetic workbooks must remain preserved. Confirm there are no untracked collisions with the two incoming code/test paths. Only if the branch and exact expected base match, tracked worktree is clean, and no collisions exist, fast-forward to the remote branch.

Then run exactly one fresh native diagnostic using the corrected branch source and a NEW timestamped output folder. Do not reuse prior synthetic outputs and do not repeat the separate ledger marker/schema test. Preserve the complete output if it fails.

Native five-adapter acceptance remains PENDING. Production Restore gate remains CLOSED. CI-GREEN is not native Excel COM acceptance.


## 2026-12-13 — Latest five-adapter native diagnostic harness correction; CI GREEN

The previous native run stopped in setup because diagnostic instrumentation ran before the actual five-adapter production preflight. Corrected this sequencing in commits 7e61525b9e656029c38d1b99ff4a0fe87c52263f and 74a54e6910edd3b441ed34839010872f6c297da3.

The diagnostic now completes all five real adapter preflights first, instruments only the synthetic writable target workbook (not the read-only preview), temporarily suppresses only redundant preflight calls during the transaction, and restores the original methods in finally. This is test-harness-only instrumentation.

Exact-head GitHub Actions run 49123967411 for 74a54e6910edd3b441ed34839010872f6c297da3 completed 4/4 SUCCESS:
- Windows full regression: 3,767 passed, 28 warnings.
- Ubuntu full regression: 3,766 passed, 1 skipped, 28 warnings.
- Windows synthetic safety: 233 passed.
- Ubuntu synthetic safety: 233 passed.

Next PC-only action: inspect local branch, full HEAD, tracked diff, and all untracked files. Preserve all untracked historical logs, Forensic_Backups, Preview, and synthetic workbooks. Do not reset, clean, stash, checkout, bulk-add, or assume a clean worktree. Only fast-forward if the expected branch/base, tracked cleanliness, and no collisions with the two changed source/test paths are confirmed. Then run one fresh native diagnostic in a new timestamped output folder. Do not repeat the ledger source test or previous isolated tests.

Native five-adapter acceptance remains PENDING. VBA Restore operational gate remains CLOSED. CI-GREEN is not native Excel COM acceptance.


## 2026-12-13 — Native diagnostic sequencing correction and next action

The latest native attempt was blocked in setup because the diagnostic renderer instrumentation ran before the real five-adapter production preflight. This was a harness sequencing issue, not a production renderer failure. The harness is now corrected: it validates exact five-adapter order and identities, runs every real adapter.preflight(), instruments only the disposable writable THERAPIST_DAILY target (never the read-only preview/source), temporarily bypasses duplicate preflight calls during transaction execution, and restores every original preflight method in finally. The success path and all five injected post-commit rollback paths use this ordering.

Code/test commits: 7e61525b9e656029c38d1b99ff4a0fe87c52263f and 74a54e6910edd3b441ed34839010872f6c297da3. Exact-head Actions run 49123967411: 4/4 SUCCESS — Windows regression 3,767 passed; Ubuntu regression 3,766 passed, 1 skipped; Windows synthetic 233 passed; Ubuntu synthetic 233 passed. 28 warnings on each full regression suite.

Native Excel COM acceptance is still PENDING; VBA Restore operational gate remains CLOSED. On PC, inspect branch, HEAD, tracked changes, and all untracked files. Preserve every local artifact. Do not reset, clean, stash, checkout, or bulk-add. Fetch the current remote branch and fast-forward only if tracked worktree is clean, local HEAD is an ancestor, and no incoming tracked path collides with an untracked file. Then run one fresh native diagnostic in a new timestamped folder. Do not repeat the separate ledger test or earlier isolated tests. The guarded PowerShell procedure is in Documentation/DIOMIL_RESTORE_FIVE_ADAPTER_NATIVE_GATE_20261213.md; it fetches the remote ref dynamically and stops safely on any preflight error.


## 2026-12-13 — Latest native stop: therapist control inventory mismatch

PC native run synchronized Git and confirmed ledger source match: 820 expected/actual lines and SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7. It then stopped in THERAPIST_DAILY preflight: `owned ledger controls do not match active ledger rows`. This is before transaction execution; no adapter commit or rollback was tested.

Added fail-only forensic diagnostics (commit ccde08c258f57e3420996ecf1bf6addf5e7b8f9a) and a contract test (commit a5ab40c9a92431cd693908b05255e319db24b908). Failure output now includes expected vs actual recognized owned-control names, ledger rows/status/change types/DisplayRows, and all shape signatures including FormControlType, OnAction, and top-left cell. This preserves the strict preflight; it does not weaken acceptance or alter production VBA/adapter behavior.

Previous native output is preserved at `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_170038_882`. Next PC action: safe fast-forward, focused native-diagnostic contract pytest, then one fresh native run. Need the forensic JSON line if the same failure recurs. Native acceptance remains PENDING; production Restore remains CLOSED.


### Latest forensic diagnostic CI (2026-12-13)

Actions run `49125223724` for test commit `a5ab40c9a92431cd693908b05255e319db24b908`: 4/4 SUCCESS. Windows full regression 3,768 passed, 30 warnings; Ubuntu full regression 3,767 passed, 1 skipped, 28 warnings; Windows synthetic 233 passed; Ubuntu synthetic 233 passed. This validates only the diagnostic and test changes, not native Excel COM acceptance.

Current remote branch HEAD: `ca1784e3038123b29fa79702a27daa57e717395f`. Next PC step remains safe dynamic fast-forward, focused contract pytest, then one native diagnostic. If the THERAPIST_DAILY owned-control preflight fails, send the complete `THERAPIST_DAILY_PREFLIGHT_DIAGNOSTIC=` JSON line. Keep the preflight strict and preserve the prior output folder.


## 2026-12-13 — Candidate root cause addressed; exact-head CI GREEN

The THERAPIST_DAILY control mismatch was traced to an inconsistency: Excel may return workbook-qualified `OnAction` strings, but the production adapter was comparing them verbatim with unqualified macro procedure names. The native diagnostic already normalized this Excel-specific representation. Commit `68cdb3a280b0ba3e3f38ae958a4bd22f141d3854` adds equivalent normalization to owned-control recognition and row/bulk action checks. Raw OnAction strings remain in snapshots, preserving strict foreign-control change detection. Commit `f43e73f12cdf0db68bf07bcc9f23332ceca9582e` adds unit tests for qualified row/bulk actions and unrelated-action rejection.

Actions run `49125823268` for exact code/test HEAD `f43e73f12cdf0db68bf07bcc9f23332ceca9582e`: 4/4 SUCCESS. Ubuntu full suite 3,769 passed, 1 skipped; Windows full suite 3,770 passed; synthetic safety 233 passed on each platform.

This is CI/source confirmation, not native Excel COM acceptance. Next PC step: safe dynamic fast-forward, focused `Tests/test_daily_restore_production_adapters_native_contract.py` plus relevant adapter tests, then one fresh native five-adapter diagnostic. Preserve all old outputs. Do not relax preflight or invoke production Restore/Apply. Native acceptance remains pending; production gate closed.


## Latest native run and next step

PC run at synced HEAD `ab0dcea45317252708259ef28b7180c68a53bedc`: focused tests 30 passed; ledger exact match 820 lines and SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7. Native Excel then raised generic `com_error` HRESULT `-2146827284`. Output preserved at `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_171117_900`.

Added stage-level COM diagnostics in commit `a23a77762aa4db1cc0f84d42da2fe0299abe848e` and test coverage in `a5a8102b728a99697b76fce28fb3d376693a3595`. The next run prints the exact last native stage and exception COM details. No production behavior changed. Next PC step: safe sync, focused tests, one native run. Native acceptance remains pending and production Restore/Apply closed.


## Latest native run — diagnostic closure bug fixed

At local synced HEAD `d64270eb3b9c0a12dd3c87ad14a0fd1da65e4926`, focused tests passed 31/31. Native diagnostic passed synthetic template creation, read-only preview creation, and opening the success workbook pair, then hit a `NameError` because the success wrapper referenced `failure_sheet`, which exists only in the subsequent rollback loop.

Fixed this instrumentation-only scope bug in commit `6347cd47bccfdbb9fc25bb11d8c643c282fc974c`; added a contract test in `4dcc4a4b687f43fb7cb78b1abaf2d238373f6960`. No production code/VBA changed. Previous output is preserved. Next PC step: guarded sync, focused tests, one fresh native run. Native acceptance remains pending and production Restore gate closed.


## 2026-12-13 — Latest exact-head CI green; native rerun authorized

Commit `3cd088da2edc17dd160d1c789ef5c25796e16828` corrects the regression assertion: success wrapper must not reference rollback-loop `failure_sheet`, while the rollback loop and its actual stage remain present. Exact-head Actions run `49126750459` is 4/4 SUCCESS: Windows full suite 3,772 passed; Ubuntu 3,771 passed, 1 skipped; synthetic safety 233 passed on both platforms. Remote HEAD verified.

Next PC action: guarded sync, focused native-contract + sheet-adapter tests, then one native diagnostic. Preserve all prior outputs. Native acceptance still pending; production Restore/Apply closed.


## Latest native run — failure isolated to success adapter preflight

At current PC head `415194ec6be2e3cf77d1e406c3974ce999bdbfa4`, 32 focused tests passed and ledger integrity matched (820 lines, SHA256 a06cdda8bdd950557b80925929d8c446f633944936b8b7322db4afbb7b52f6f7). Synthetic templates and workbook pair opened. COM HRESULT -2146827284 occurred during success adapter preflight. Output preserved at `Excel/previews/DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_172836_329`.

Added per-adapter preflight tracing and exception details in commit c6e2af1b462b69d714c6262feda3733240ed0e0f, plus contract test in 171b97a41f48864b2636c93642896d97d7940498. The next native run will identify the exact adapter name before failure. No production checks bypassed or changed. Await CI before next PC test. Native acceptance pending; production Restore/Apply closed.


## Per-adapter diagnostic CI result

Actions run `49128038702` completed 4/4 SUCCESS: Windows full regression 3,773 passed; Ubuntu 3,772 passed, 1 skipped; synthetic safety 233 passed on Windows and Ubuntu. Native Excel confirmation remains pending. Next PC action: safe sync, focused native-contract and sheet-adapter tests, one native diagnostic to identify the exact adapter preflight that fails. Keep prior outputs; production Restore/Apply closed.


## DAILY_STATISTICS operation tracing — exact-head CI green

Exact HEAD `b2bd4ae0b5ca7665ac0020561f229f3e3ba4369c`, Actions run `49128679881`: 4/4 success. Windows full suite 3,774 passed; Ubuntu 3,773 passed, 1 skipped; synthetic safety 233 passed on both platforms. Prior native run identified DAILY_STATISTICS as the failing adapter. New instrumentation exposes the exact operation within its preflight. Next: guarded PC fast-forward, focused tests, one native diagnostic; preserve previous outputs. Production Restore/Apply remains closed.


## Title-merge granular diagnostic — exact-head CI green

Exact HEAD `47d878a0950ec00b9a8f0880da78966abd71cb0e`, workflow `49129671690`: 4/4 success. Windows full regression 3,775 passed; Ubuntu 3,774 passed, 1 skipped; synthetic safety 233 passed on both platforms. Static `_merged_title_is_exact` calling compatibility retained; optional stage callback added. Next PC: safe sync, focused tests, one native diagnostic. Prior native output preserved. Production Restore/Apply closed.


## DAILY_STATISTICS MergeArea COM correction — exact-head CI green

At PC HEAD `caed36dcb91d233d58146043289ffa7227345b53`, native diagnostic failed in DAILY_STATISTICS at `preview_title_resolve_merge_area`. Excel `Range.MergeArea` must be requested on a single-cell range. Commit `2baf64a10098572ae768a6f65659515eff5b11b2` changes access to `sheet.Range("A1").MergeArea`, preserving exact acceptance address `A1:C1`; regression contract added in `9c5cfe64c1f27f4d647903ef11ac529016b6b4f3`.

Exact-head Actions run `49130727512`: 4/4 success. Windows full suite 3,775 passed; Ubuntu 3,774 passed, 1 skipped; synthetic safety 233 passed on both OSes. Next PC run: guarded sync to exact head, focused tests, one native diagnostic. Preserve previous outputs. Production Restore/Apply remains closed.


## Reopen immutable facts mismatch — detailed diagnostics CI green

PC native run at `e50d425fda1449965052161d23915d8ad857ce6f` passed all five adapter preflights but failed after reopen on immutable `DAILY_REPLACEMENT_FACTS` A:I comparison. Added exact cell/value/type/format/formula diagnostics and a contract test. Exact HEAD `f73f69942bea44a7ba5c28b3d4439bf1561fb433`, Actions run `49131537907`: 4/4 success. Windows regression 3,776 passed; Ubuntu 3,775 passed, 1 skipped; synthetic safety 233 passed on both OSes. Next PC: guarded sync to exact head, focused tests, one native diagnostic. Prior output preserved. Production Restore/Apply closed.


## Excel-native date/time representation — synthetic fixture corrected, CI green

The native synthetic fixture now models the already-established Excel contract: date/time values are numeric `Value2` serials; `NumberFormat` controls their display; `.Text` is presentation only; `IsDate` is not reliable for numeric time serials. The mismatch at facts F2/G2 was fixture expectation drift, not a production adapter defect. Updated only synthetic fixture data to serials `46369.0` and `0.375`, retained Greek date/time formats, and added post-reopen format assertions plus display text in diagnostics. No production adapter behavior changed.

Exact HEAD `0115ddd240a6ea3690f55238d82aee8a7c73257d`, Actions run `49132616499`: 4/4 success. Windows full regression 3,778 passed; Ubuntu 3,777 passed, 1 skipped; synthetic safety 233 passed on both OSes. Next PC: guarded sync to exact head, focused tests, one native diagnostic. Preserve all prior outputs. Production Restore/Apply remains closed.


## 2026-12-13 — Ledger immutable reopen mismatch: diagnostic instrumentation added

PC native run at HEAD `5119f3c2894978ce1adc99ac4151d8af48c674b5`: 38 focused tests passed; all five adapter preflights and transaction passed; after read-only reopen, ledger immutable A:I comparison failed. Preserved original output `DIOMIL_RESTORE_PRODUCTION_ADAPTERS_NATIVE_20261213_181537_524`. Exact differing cell is not yet known. Do not weaken assertion or infer cause.

Added detailed A:I diagnostics (cell address/header, expected/actual values and types, NumberFormat, display Text, Formula) plus contract test. Exact HEAD `3e514aee437c3023869d50b21540790943de17a7`, Actions run `49133114483`: 4/4 green; Windows 3,779 passed; Ubuntu 3,778 passed, 1 skipped; synthetic safety 233 per OS.

Next PC: guarded sync to exact HEAD, focused tests, rerun native diagnostic into a new output directory, inspect detailed ledger mismatch. No production Restore/Apply. Keep all generated outputs.


## DAILY_CHANGE_LEDGER Date serial mismatch corrected in synthetic fixture

Native failure at PC HEAD `e6072b8fa21d6906d908dc216e44b660ed9e4e52` isolated to `DAILY_CHANGE_LEDGER!B2` (`Date`): Excel reopened correct numeric serial `46369.0`, but fixture expected text; Greek date format was present but column width rendered `########`. This repeated the known Excel date serial contract. Synthetic fixture now expects `RESTORE_DATE_EXCEL_SERIAL`, sets B2 NumberFormat `η/μ/εεεε`, sets ledger column B width 14.0, and verifies both after reopen. Added regression contract test. No production adapter changed; no assertion weakened.

Exact HEAD `f7004024a6984ce179ac5939b98e4e5f5d4308da`, Actions run `49133722401`: 4/4 success; Windows regression 3,780 passed; Ubuntu 3,779 passed, 1 skipped; synthetic safety 233 passed on both OSes. Next PC: guarded sync to current HEAD, focused tests, one native rerun in a new output directory. Preserve previous outputs. Production Restore/Apply closed.


## Renderer-owned ledger DisplayRow assertion corrected; all CI GREEN

At PC HEAD `2754b9a0dba37bd58777653b5799774d3bacf78b`, 40 focused tests passed and native execution reached read-only reopen before failing because diagnostic expected DisplayRow L to equal 17. VBA renderer source shows DisplayRow is rewritten to the actual panel row. Diagnostic now validates it as a positive numeric pointer to the synthetic patient row and derives panel row checks dynamically. Production adapter unchanged; no immutable assertion weakened.

Exact code HEAD `bf857e12e7924f2f5dd2ac0039ca50f398b7f9d2`, Actions `49135288442`: 4/4 green. Windows regression 3,781 passed, 30 warnings; Ubuntu 3,780 passed, 1 skipped, 27 warnings; synthetic safety 233 passed on each OS. Next PC: guarded sync to current HEAD, focused tests, native rerun in a new output directory. Preserve all prior outputs. Production Restore/Apply remains closed.

<!-- DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216 -->
## Νεότερο checkpoint: Ημερήσια συναλλαγή / Journal / Apply / Rollback

Η αναλυτική κατάσταση, τα επιβεβαιωμένα ευρήματα, οι safety κανόνες και το ακριβές επόμενο βήμα βρίσκονται στο:

`Documentation/DIOMIL_DAILY_INPUT_TRANSACTION_HANDOFF_20261216.md`

**Σημείο συνέχειας:** local HEAD `518725e4664865967ac78b5d76fde6f8c9081355` (τελευταία επιβεβαίωση χρήστη, όχι απόδειξη remote sync). Το `DailyInputJournalApplyEnabled()` παραμένει `False`. Υπάρχουν 407 untracked αρχεία που πρέπει να διατηρηθούν. Δεν έχει επιτευχθεί operational acceptance.

**Επόμενη εργασία:** εντοπισμός definitions και όλων των callers των `RestoreReplacementTransaction`, `ApplyValidatedDailyInputPayload` και `RenderTherapistWorkloadStrip` σε όλο το repository, συμπεριλαμβανομένων embedded/exported VBA components. Κατόπιν call graph, ενιαίο transaction design και synthetic success/failure acceptance. Δεν επαναλαμβάνονται GREEN tests χωρίς αιτία.
