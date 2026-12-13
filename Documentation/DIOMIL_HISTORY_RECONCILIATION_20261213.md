# DIOMIL — Ιστορική ανασύνθεση, επιβεβαιωμένη πρόοδος και ενιαίο To-Do
Ημερομηνία: 2026-12-13  
Repository: `diomil73/EKA-REHAB-TIMETABLE`  
Branch: `work/afternoon-medical-scope-20261115`  
Τρέχον GitHub HEAD κατά τη σύνταξη: `8a07526324689bc86a9c3d40065c4a34253165da`

## 1. Πηγές που συμφωνήθηκαν ως βάση

- Ελέγχθηκε η εξαγωγή `Diomil-ChatGPT-Markdown-export (5).zip`.
- Το `manifest.json` επιβεβαιώνει 46/46 συνομιλίες exported, 0 αποτυχίες, εξαγωγή 2026-12-12 19:13:32Z.
- Περιλαμβάνει συνομιλίες από 2026-08-04 έως 2026-12-12. Το συνολικό Markdown είναι περίπου 8.95 MB και 185,138 γραμμές. Η ουσιαστική ακολουθία του Excel/VBA έργου εκτείνεται από τις συνομιλίες 003 έως 046.
- Διασταυρώθηκαν τα ιστορικά αποτελέσματα με τα τρέχοντα αρχεία GitHub: `DIOMIL_NEXT_SESSION_HANDOVER.md`, `DIOMIL_MASTER_CONTINUITY_GUIDE.md`, `CURRENT_HANDOFF.md`, `DECISIONS.md`, `CAPACITY_RULES.md`, `DIOMIL_DEMO_ACCEPTANCE_TRACKER_20261206.md`, `DIOMIL_RESTORE_D01_1_SHEET_OWNERSHIP_20261206.md`, `ROLE_ACCESS_WORKBOOK_SURFACE_MAP_20261203.md` και τα σχετικά source/tests.

Η εξαγωγή συνομιλιών δεν περιέχει από μόνη της τα ιδιωτικά XLSM/XLSX. Για ιδιωτικά workbook facts ισχύουν μόνο τα καταγεγραμμένα τοπικά αποτελέσματα και τα hashes, όχι υποθέσεις από filenames.

## 2. Σταθερές οδηγίες συνεργασίας του operator

1. Προχωράμε αυτόματα σε κάθε ασφαλές, σαφές επόμενο βήμα. Δεν ζητείται «ΟΚ» ανά βήμα.
2. Ρωτάμε μόνο όταν απαιτείται πραγματική επιλογή, διευκρίνιση, απόφαση ή συγκεκριμένη ενέργεια του operator στον υπολογιστή.
3. Πρώτα ελέγχουμε ιστορικό, handover, GitHub και υπάρχοντα αποτελέσματα. Δεν επαναλαμβάνουμε GREEN tests χωρίς αλλαγή κώδικα ή συγκεκριμένο κενό απόδειξης.
4. Όταν ο operator είναι στο κινητό, εκτελούμε GitHub/source/documentation εργασία που δεν απαιτεί Windows Excel. Όταν είναι στο PC, ζητάμε μόνο τις native Excel/COM ενέργειες που δεν μπορούν να εκτελεστούν αλλού.
5. Οι PowerShell εντολές δίνονται ολόκληρες, έτοιμες για επικόλληση, όχι αποσπασματικά.
6. Δεν ζητάμε από τον operator να ταξινομεί άγνωστα τεχνικά XML/VBA ευρήματα. Κάνουμε εμείς την τεχνική ερμηνεία και ζητάμε ανθρώπινη επιβεβαίωση μόνο για ορατή λειτουργική συμπεριφορά ή πραγματική επιχειρησιακή απόφαση.
7. Ο στόχος είναι λειτουργικό DEMO μέσα στο Excel με τους πραγματικούς συμφωνημένους μηχανισμούς. Τα Python tests/CI είναι αναγκαία τεκμήρια, όχι το παραδοτέο.
8. Δεν αλλάζουμε, ανεβάζουμε ή δημοσιοποιούμε πραγματικά κλινικά αρχεία/δεδομένα. Δεν κάνουμε πραγματικό Restore/Apply ή κλινική εγγραφή χωρίς την αντίστοιχη αποδοχή.

## 3. Ιστορικοί λειτουργικοί μηχανισμοί και επιχειρησιακοί κανόνες

### 3.1 Βασική αρχιτεκτονική

Το Excel παραμένει το οικείο λειτουργικό περιβάλλον, με φύλλα, φόρμες, κουμπιά, VBA και native Excel συμπεριφορά. Η Python αναλαμβάνει τους ελεγχόμενους υπολογισμούς, τους readers/writers, τα previews, τις διασταυρώσεις και τα fail-closed gates. Δεν υπάρχει απόφαση να αντικατασταθεί όλο το Excel UI από μια ανεξάρτητη Python εφαρμογή.

Το κοινό MASTER είναι το βασικό πρόγραμμα/εκτυπώσιμο σημείο αναφοράς. Τα ημερήσια δεδομένα και οι εξειδικευμένες προβολές παράγονται από τις αντίστοιχες πηγές και μηχανισμούς, όχι με ανεξέλεγκτες χειροκίνητες αλλαγές σε πολλαπλά φύλλα.

### 3.2 Πρόγραμμα και χρονικοί κανόνες

- Οι συνήθεις θεραπείες έχουν διάρκεια 45 λεπτών. Το Ανακλινόμενο είναι ειδική γνωστή υπηρεσία 30 λεπτών. Δεν επιτρέπεται να εξαναγκάζεται κάθε ειδική υπηρεσία σε έναν ενιαίο χρόνο.
- Οι ημέρες/συνδυασμοί ημερών που δηλώνονται είναι authoritative. Δεν δημιουργούνται συνεδρίες Σαββατοκύριακου.
- Η εβδομαδιαία κατανομή πρέπει να διατηρεί κάθε θεραπεία, ημέρα, ώρα, θεραπευτή και προέλευση. Δεν συμπιέζουμε πολλαπλές εβδομαδιαίες ομάδες σε μία ώρα ή μία γραμμή.
- Το afternoon programme έχει ξεχωριστή στήλη/διαδρομή στο MASTER (L/12) και ξεχωριστό scope. Οι απογευματινοί ασθενείς είναι υποσύνολο των πρωινών, όχι ανεξάρτητο μητρώο, και πρέπει να υποστηρίζουν δική τους επιλογή/συνδυασμούς ημερών. Ο operator είχε ζητήσει να εξεταστεί η τελική οπτική/λειτουργική μορφή στο PC, όχι να επινοηθεί τώρα νέα συμπεριφορά.
- Η Πισίνα, το Ανακλινόμενο και οι ειδικές/απογευματινές πηγές έχουν διαφορετικές σημασιολογίες και δεν εισάγονται αυτόματα αν λείπουν ημέρες/ώρα/θεραπευτής ή απαιτούμενη έγκριση.

### 3.3 Ασθενείς και προέλευση

- Υπάρχει inpatient/outpatient διάκριση. Οι εξωτερικοί εμφανίζονται μόνο στο THERAPIST_DAILY, με ανοιχτό μπλε κελί, ποτέ κίτρινο. Συμμετέχουν κανονικά στον φόρτο θεραπευτών, στις αναπληρώσεις και στις χρονομερίδες.
- Οι εξωτερικοί αναμένεται να είναι περίπου έως 15% του συνολικού πληθυσμού. Αυτό είναι πρακτικός λειτουργικός λόγος, όχι σκληρό validation ceiling.
- Το MASTER/μητρώο διατηρεί το inpatient context, τις λοιμώξεις, την κατάσταση και την υπεύθυνη ιατρική πληροφορία ανά ασθενή. Δεν παράγουμε κλινική ταξινόμηση από όνομα, θάλαμο ή χρώμα.
- Η προέλευση του πραγματικού προγράμματος και οι εγκρίσεις αντιστοίχισης PatientID είναι υποχρεωτικές. Δεν μαντεύουμε ID, ημέρες, ώρες ή θεραπευτές και δεν παραλείπουμε σιωπηρά ειδικές θεραπείες.
- Οι εξωτερικοί δεν αποκτούν inpatient χρωματισμούς ή inpatient-only συμπεριφορά.

### 3.4 Ημερήσιες απουσίες, ακυρώσεις και αναπληρώσεις

- Το DAILY_INPUT είναι η ημερήσια είσοδος για απουσίες/ακυρώσεις και χρησιμοποιείται για την ανακατασκευή της πραγματικής ημερήσιας κατάστασης.
- Η απουσία ασθενούς υπερισχύει της απουσίας θεραπευτή για τη συγκεκριμένη συνεδρία: δεν μπαίνει στην ουρά αναπλήρωσης.
- Οι ακυρώσεις/αναβολές αφήνουν διαθέσιμη θέση όπου προβλέπεται, ώστε να μπορεί να γίνει αναπλήρωση.
- Η απουσία θεραπευτή δημιουργεί ουρά συνεδριών που χρειάζονται αντικατάσταση. Οι υποψήφιοι κατατάσσονται πρώτα με βάση τον μικρότερο φόρτο, έπειτα με προτίμηση στην ακριβή ώρα και έπειτα σε διαθέσιμη εναλλακτική ώρα. Μετά από κάθε αποδεκτή ανάθεση ο φόρτος και τα κατειλημμένα slots επανυπολογίζονται.
- Η επιλογή αναπληρωτή δεν είναι απλή στατική πρόταση: πρέπει να λαμβάνει υπόψη ασθενείς, ειδικότητες, πραγματικές συγκρούσεις, capacity και τις εγκεκριμένες εξαιρέσεις.
- Η capacity μετρά distinct timeslots ανά ημέρα, όχι πλήθος γραμμών: φυσικοθεραπευτής έως 6 διαφορετικές ώρες/ημέρα, φοιτητής έως 5. Ένα εγκεκριμένο shared slot μετρά μία ώρα για τον θεραπευτή, αλλά απαιτεί ξεχωριστή ρητή έγκριση και έλεγχο σύγκρουσης.
- Η αναπλήρωση μπορεί να χρησιμοποιεί φοιτητές, με όριο 5 distinct timeslots και επανυπολογισμό κατά τη διαδοχική ανάθεση.

### 3.5 Shared slots και συγκρούσεις

Η απλή ισότητα ώρας/θεραπευτή δεν σημαίνει αυτόματη αποδοχή κοινής συνεδρίας. Η έγκριση πρέπει να αντιστοιχεί ακριβώς σε provider/resource, weekday, ώρα, διάρκεια/overlap semantics και τρέχον σύνολο PatientID. Stale, duplicate ή λανθασμένη έγκριση απορρίπτεται. Staggered overlaps και duration mismatches δεν θεωρούνται εγκεκριμένο shared slot. Η πρόσφατη pure-Python review primitive για exact-member morning shared slots είναι απομονωμένο component, όχι απόδειξη ότι όλα τα operational workflows έχουν ενσωματωθεί.

### 3.6 Patient Program / weekly groups

Υπάρχει ξεχωριστός μηχανισμός Patient Program με πολλαπλές εβδομαδιαίες ομάδες ανά θεραπεία και πίνακες `PATIENT_PLANNER` / `PROGRAM_WEEKLY_SLOTS`. Η συναλλαγή πρέπει να διατηρεί τις επιμέρους ημέρες/ώρες, να ελέγχει συγκρούσεις και capacity, και να προβάλλει σωστά στο MASTER. Η φόρμα και η grouped transaction δεν πρέπει να θεωρούνται πλήρως λειτουργικές επειδή υπάρχουν modules/tests: η σύνδεση του Save button, η ειδικότητα/ρόλος ανά θεραπεία, η αποθήκευση/rollback και τα native user flows έχουν ξεχωριστά acceptance gates. Το afternoon programme παραμένει ξεχωριστό L/12 scope.

### 3.7 Ρόλοι / πρόσβαση

Οι επιβεβαιωμένες απαιτήσεις:
- Όλοι βλέπουν και εκτυπώνουν το κοινό MASTER.
- Superuser βλέπει/επεξεργάζεται τα πάντα, μαζί με στατιστικά θεραπευτών και ασθενών.
- Physiotherapists έχουν επιπλέον το therapy-replacement mechanism και THERAPIST_DAILY.
- Administrator Observer, με ειδικό PIN στο πεδίο Observer, βλέπει patient-progress surfaces. Είναι read-only.
- Ordinary Observer χωρίς PIN είναι read-only/print-only στο δικό του επιτρεπόμενο περιεχόμενο.
- Write scopes: Φ/Θ, Ανακλινόμενο, Πισίνα, Ρομποτικά, Απογευματινό για Physio· Εργοθεραπεία για OT· Λογοθεραπεία για Speech· Ψυχολογία για Psychologist· ΕΦΑ για Special PE· κανένα write για Observer/Admin Observer.
- Τα PIN είναι κοινά ανά ειδικότητα και ελέγχονται από τον υπεύθυνο της ειδικότητας. Το Superuser PIN είναι ξεχωριστό. Η χρήση του Superuser PIN για ξεχασμένο PIN επιτρέπεται μόνο μέσα στη ροή αλλαγής/ανάκτησης, όχι ως γενικό login bypass.
- Η ορατότητα OT/Speech/Psychology/Special PE πέρα από το MASTER δεν έχει οριστεί. Δεν συμπεραίνεται από write scopes.
- Η πολιτική/registry στο Python είναι design contract, όχι ενεργή ασφάλεια. Απόκρυψη φύλλου/κουμπιού ή προστασία VBA μόνη της δεν αποτελεί authorization. Κάθε public macro και authoritative write boundary πρέπει να ελέγχεται.

## 4. Ιστορική ακολουθία V5 / journal / privacy

1. Το H10 OLE-restored αρχείο (SHA καταγεγραμμένο στα σχετικά checkpoints) χρησιμοποιήθηκε ως πηγή για δημιουργία του ιδιωτικού V5 clean-shell candidate. Το V5 είναι υποψήφιο shell, όχι απόδειξη ότι είναι το τελικό εγκεκριμένο `--shell`.
2. Το αρχικό V5 είχε modern A:L ledger headers, αλλά embedded `modDailyChangeLedger` source mismatch. Το mismatch δεν λύθηκε με απλή αλλαγή header.
3. Δημιουργήθηκε ξεχωριστό `DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm` με εγκατάσταση του canonical 546-line ledger module. Η κατασκευή επιβεβαίωσε source unchanged, only-ledger VBA replacement, other VBA readback unchanged, native Save/Close/Reopen PASS. SHA-256: `fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a`.
4. Η προσπάθεια δημιουργίας journal-completed candidate σταμάτησε στο verification των embedded UserForm OLE streams: 17 streams changed σε 10 forms, 0 missing/added. Το no-edit-vs-no-edit control έδειξε 20 changed streams στις ίδιες 10 forms, 0 missing/added, structural readback 10/10 matched και ίδια source-relative footprint ανάμεσα στα δύο no-edit saves. Το journal-vs-no-edit footprint δεν ταίριαξε. Συνεπώς δεν υπάρχει preservation approval και το journal integration παραμένει blocked. Δεν χαρακτηρίζουμε τις φόρμες κατεστραμμένες· απλώς δεν έχει αποδειχθεί αποδεκτή διατήρηση.
5. Το V5 package audit εντόπισε 44 textual sensitive-like findings και 3 opaque parts. Από τα 21 worksheet attribute findings, όλα είναι Microsoft `MSXLSX_15` `xr:uid`, με lexical-valid ST_Guid 21/21: 7 σε `CT_DataValidation`, 14 σε άλλα SpreadsheetML parent contexts. Τα 14 παραμένουν unresolved/not cleared. Οι τέσσερις τοπικές ομάδες αξιολογήθηκαν ως UNKNOWN_REQUIRES_REVIEW. Η namespace/GUID επιτυχία δεν αποτελεί privacy approval.
6. Δεν επαναλαμβάνουμε ECMA/XSD audit, MS-XLSX namespace matching, GUID lexical audit ή τις ίδιες τέσσερις τοπικές ομάδες. Το privacy acceptance παραμένει NO. Το ιδιωτικό CSV και XML names/values παραμένουν μόνο στο PC.

## 5. D01.1 — Restore sheet ownership: επιβεβαιωμένη πρόοδος 2026-12-13

Το in-session Restore αφορά ακριβώς πέντε φύλλα:
1. `DAILY_REPLACEMENT_FACTS`
2. `DAILY_CHANGE_LEDGER`
3. `THERAPIST_DAILY`
4. `MASTER_SCHEDULE`
5. `DAILY_STATISTICS`

**Ολοκληρώθηκαν ως isolated native Excel COM ownership probes σε φρέσκα fictional workbooks:**
- `DAILY_REPLACEMENT_FACTS`: exact A:J, immutable headers, μόνο J/Status mutation, malformed/duplicate/missing rejected, VeryHidden, Save/Close/ReadOnly-Reopen.
- `DAILY_CHANGE_LEDGER`: exact modern A:L και legacy A:S dispatch, σωστά owned columns, malformed schema rejected, DisplayRow preserved, Save/Close/ReadOnly-Reopen.
- `THERAPIST_DAILY`: production 546-line ledger module exact readback, empty-ledger no-op, foreign controls/OnAction και program cells preserved, Save/Close/ReadOnly-Reopen.
- `MASTER_SCHEDULE`: 11- και 13-column schemas, out-of-schema N/P sentinels preserved.
- `DAILY_STATISTICS`: bounded A:C clear/rebuild, D:XFD values/formulas/formats και shapes preserved, foreign-title refusal, Save/Close/Reopen.

Αυτά κλείνουν τα πέντε **isolated** sheet ownership probes. Δεν αποδεικνύουν ακόμη integrated five-sheet Restore.

### Εντοπισμένα προβλήματα που παραμένουν

- Το παλιό `SyncRestoreSheetSet` αντιγράφει A1-anchored bounding rectangles και στα πέντε φύλλα. Δεν αποτελεί αποδεκτό per-sheet ownership contract για mixed-use sheets.
- Το `ValidateRestoreSheetSet` έλεγχε αρχικά μόνο existence των φύλλων, όχι πλήρες preflight/schema/objects.
- Η σιωπηρή παράκαμψη αποτυχίας MASTER template-formatting αφαιρέθηκε. Τα σχετικά commits `9f6751e821daa4c16f45a9f81cc3d013295855c1` και `9292afb516a5069ba62d90556ca656a4f6c5bda7` είναι στη current branch και το exact-head CI πέρασε.
- Το optional ledger lookup πρέπει να διακρίνει standalone preview από in-session Restore, όπου το ledger είναι υποχρεωτικό.
- Το υπάρχον rollback copy-back δεν είχε ανεξάρτητη Save/Close/ReadOnly-Reopen επαλήθευση.

### Νέο transaction protocol model και native probe

- Προστέθηκε pure-Python `daily_restore_transaction.py` με preflight όλων των φύλλων πριν από write, snapshots όλων πριν από commit, fixed five-sheet order, per-sheet adapters, post-commit verification και reverse-order rollback όλων των snapshots, συμπεριλαμβανομένου του sheet που μπορεί να απέτυχε με partial write.
- Fault-injection tests καλύπτουν preflight stop, partial commit failure σε κάθε sheet, post-commit verification failure και rollback-unverified path.
- Προστέθηκε `Python/tools/diagnose_daily_restore_transaction_native.py`: δημιουργεί πέντε fictional XLSX workbooks, injects failure μετά το owned A2:B3 write σε κάθε sheet, κάνει rollback, Save/Close/ReadOnly-Reopen και ελέγχει owned cells, foreign D4 values και H20 formulas.
- Το native probe **δεν έχει ακόμη εκτελεστεί από τον operator** στο checkpoint 2026-12-13. Ελέγχει τον coordinator/COM adapter protocol, όχι production sheet adapters και όχι operational Restore.

## 6. Επιβεβαίωση GitHub commits / CI

Current branch ref διαβάστηκε απευθείας από GitHub:
- HEAD: `8a07526324689bc86a9c3d40065c4a34253165da`
- Commit message: `Document native Excel COM rollback fault injection probe`
- Date: 2026-12-13T10:39:37Z

Το GitHub compare επιβεβαίωσε ότι τα παρακάτω milestones είναι ancestors του current HEAD (behind_by=0):
- `316e437cff05a2913675d37a94f609e2dcf12ad9` — VBA source equivalence / safe case-only readback.
- `c5d7241036367154f5ad3fe95facf9ae5fa89f6a` — ledger candidate build progression.
- `43767001d26678496419516f0205500669fc6837` — OLE diagnostic instrumentation.
- `5b7498e3e98ab8e01cc1e9d4add64a68a6681cf7` — private navigation audit.
- `7108953fd2021a5b494a9a4a9f2072376f0c9ae3` — privacy finding classifier.
- `4b439e80beecf565cc1179d0749cef37c19eb971` — unknown XML pair report.
- `8c4e0ea1d269ddff35d600d2849779b93379dac6` — private XML review checkpoint.
- `72f553a05ac877d0abc06b4925a8124b4fe4d356`, `7ceeea6cfe548ecf1b6a4444eb3f8b4d4d2d2b95`, `715d17428058fe3879fca89b15938ac967d835ff` — ECMA/MS-XLSX schema and UID audit chain.
- `9f6751e821daa4c16f45a9f81cc3d013295855c1`, `9292afb516a5069ba62d90556ca656a4f6c5bda7` — MASTER formatting fail-closed change/tests.
- `37bece4034aabee1ecf2f662ee7aea228e35d687` — five-sheet transaction model tests.

Exact-head CI verification:
- Run `49099181315` for `37bece4034aabee1ecf2f662ee7aea228e35d687`: completed SUCCESS, 4/4 jobs.
- Run `49099418118` for `c2c7473f1ee4d6a7c3055fd2d1a1ed8b311393f8`: completed SUCCESS, 4/4 jobs.
- Run `49099433253` for current HEAD `8a07526324689bc86a9c3d40065c4a34253165da`: completed SUCCESS, 4/4 jobs (Windows/Ubuntu full regression and Windows/Ubuntu synthetic safety).
- Run `49093399752` for the MASTER formatting fail-closed follow-up: completed SUCCESS, 4/4 jobs.

Το CI επιβεβαιώνει source/tests. Δεν εκτελεί το native PC diagnostic και δεν αποτελεί Excel/operational acceptance.

## 7. Πραγματική κατάσταση αποδοχής

| Περιοχή | Κατάσταση | Όριο απόδειξης |
|---|---|---|
| Πέντε isolated Restore sheet ownership probes | GREEN | Δεν ισοδυναμεί με integrated Restore |
| Transaction coordinator model + fault-injection tests | CI GREEN | Δεν είναι production Excel adapter |
| Native COM five-sheet rollback probe | READY / NOT RUN | Το ακριβές επόμενο PC βήμα |
| In-session Restore integration | BLOCKED / fail-closed | `vbObjectError + 2912` παραμένει |
| Journal/UserForms OLE preservation | BLOCKED | No-edit footprint != journal footprint |
| V5 privacy acceptance | NO | 14 XML contexts + 3 opaque parts unresolved |
| Final approved `--shell` provenance | NOT CONFIRMED | V5 candidate δεν θεωρείται αυτόματα final shell |
| Operational DEMO acceptance | NO | Απαιτούνται integrated workflows και operator smoke |
| Official acceptance tracker | 8/72 | Δεν αλλάζει από isolated probes/CI |

## 8. Ενιαίο To-Do με σειρά εκτέλεσης

### P0 — Αμέσως επόμενο, ένα μόνο PC-native βήμα

Με κλειστό Excel, συγχρόνισε το PC branch στο `8a07526324689bc86a9c3d40065c4a34253165da` διατηρώντας όλα τα untracked αρχεία. Έπειτα εκτέλεσε **μία φορά** το ήδη υπάρχον:
`Python/tools/diagnose_daily_restore_transaction_native.py --output-dir Excel/previews/DIOMIL_RESTORE_TRANSACTION_NATIVE_<fresh timestamp>`.

Αναμενόμενα aggregate outputs:
- `DAILY_RESTORE_TRANSACTION_NATIVE=GREEN`
- `FAILURE_POINTS_TESTED=5`
- `ALL_FIVE_SHEETS_ROLLED_BACK_AND_REOPEN_VERIFIED=YES`
- `EXISTING_WORKBOOKS_OPENED=NO`
- `MACROS_ENABLED=NO`
- `PRODUCTION_RESTORE_INVOKED=NO`

Αν αποτύχει, κρατάμε ακριβώς το output folder και διορθώνουμε μόνο το συγκεκριμένο synthetic/native protocol issue. Δεν ανοίγουμε κανένα πραγματικό workbook.

### P1 — Μετά από native coordinator GREEN

1. Σχεδίαση production-specific adapters για τα πέντε πραγματικά owned regions και τα relevant non-cell objects (shapes, FormControls, OnAction, protection, visibility, formulas/formatting).
2. Source-contract tests ανά adapter και explicit preflight όλων των πέντε φύλλων πριν από την πρώτη εγγραφή.
3. Native synthetic fixture που χρησιμοποιεί τα production adapters και injects failure σε κάθε commit stage.
4. Save/Close/ReadOnly-Reopen readback για commit και rollback. Διατήρηση του fail-closed VBA guard μέχρι να αποδειχθεί ολόκληρη η αλυσίδα.
5. Μόνο μετά από αυτά σχεδιάζεται/υλοποιείται το production bridge. Δεν αφαιρείται ο guard επειδή πέρασε το pure model ή το απλό COM coordinator probe.

### P2 — Παράλληλες, ανεξάρτητες εκκρεμότητες

- Επιβεβαίωση provenance του πραγματικού approved intake `--shell` από αρχεία καταγραφής/αρχικό build record. Δεν επιλέγουμε shell από ομοιότητα ονόματος.
- Συνέχιση privacy review των 14 μη-`CT_DataValidation` XML parent contexts και των 3 opaque package parts με την ήδη διαθέσιμη ιδιωτική τεκμηρίωση. Δεν επαναλαμβάνουμε namespace/XSD/GUID audits.
- Journal/UserForms OLE preservation παραμένει χωριστό blocker. Δεν επιχειρούμε νέο journal-completed candidate μέχρι να υπάρξει αποδεκτή, τεκμηριωμένη μέθοδος διατήρησης.
- Μετά το integrated Restore: ελεγχόμενο Excel UI smoke, ρόλοι/δικαιώματα, Daily Input/absence/replacement, patient programme, reports/statistics και πραγματικό demo acceptance.
- Ενημέρωση του official 72-criteria tracker μόνο με συγκεκριμένα evidence artifacts. Δεν αυξάνεται το 8/72 από απλή ύπαρξη source ή CI.

## 9. Ρητά να ΜΗΝ επαναληφθούν

- Τα πέντε GREEN isolated native ownership probes.
- Το MASTER 11/13 schema ownership test.
- Το THERAPIST_DAILY ledger-control test.
- Το DAILY_REPLACEMENT_FACTS J-only test.
- Το DAILY_STATISTICS A:C bounded-clear test.
- Το dual-schema A:L/A:S ledger dispatch test.
- Τα ήδη επιτυχημένα V5 navigation, no-edit OLE control, XML namespace, ECMA XSD, MS-XLSX namespace/GUID lexical audits και η τετράδα private XML review.
- Τα πλήρη regression suites χωρίς νέα αλλαγή. Χρησιμοποιούμε τα ήδη επιβεβαιωμένα CI runs.

Νέο test/diagnostic δημιουργείται μόνο αν η επόμενη υλοποίηση προσθέτει νέα συμπεριφορά ή αν απαιτείται ανεξάρτητη απόδειξη ασφαλείας.

## 10. Κανόνας συνέχειας

Το επόμενο session ανοίγει αυτό το αρχείο, `DIOMIL_NEXT_SESSION_HANDOVER.md` και `DIOMIL_DEMO_ACCEPTANCE_TRACKER_20261206.md`. Επιβεβαιώνει το live branch HEAD από GitHub πριν από οποιαδήποτε ενέργεια. Συνεχίζει από το P0 native coordinator probe, όχι από παλιότερα XML/V5 scans ή ήδη GREEN sheet tests.

Ο operator δεν χρειάζεται να δώσει έγκριση ανά βήμα. Ερωτάται μόνο για πραγματική επιχειρησιακή απόφαση ή για το ακριβές native αποτέλεσμα που δεν μπορεί να παραχθεί από το GitHub.


## 2026-12-13 — native five-sheet coordinator rollback GREEN

Operator executed the already-existing `Python/tools/diagnose_daily_restore_transaction_native.py` on Windows Excel COM after the documented P0 sync. Operator-reported exact aggregate output:

```
DAILY_RESTORE_TRANSACTION_NATIVE=GREEN
FAILURE_POINTS_TESTED=5
ALL_FIVE_SHEETS_ROLLED_BACK_AND_REOPEN_VERIFIED=YES
EXISTING_WORKBOOKS_OPENED=NO
MACROS_ENABLED=NO
PRODUCTION_RESTORE_INVOKED=NO
DAILY_RESTORE_TRANSACTION_NATIVE_EXIT_CODE=0
```

Output directory:
`Excel/previews/DIOMIL_RESTORE_TRANSACTION_NATIVE_20261213_131032`

This closes the **native coordinator COM fault-injection probe**: each of the five synthetic sheet adapters was made to fail after its owned fixture write, and all five fixture workbooks were rolled back, saved, closed, reopened read-only, and verified. No existing workbook was opened; macros were disabled; production Restore was not invoked.

Scope boundary remains strict: the diagnostic uses generic fictional A2:B3 owned regions. It does **not** exercise the five production-specific sheet adapters, actual sheet schemas/owned regions, the production preview import, or the VBA bridge. It does not authorize removal of the fail-closed `vbObjectError + 2912` guard and does not constitute D01.1 or operational Restore acceptance.

**P0 is complete. Next engineering gate is P1:** design and implement production-specific adapters from the existing per-sheet writer/schema evidence; preflight all five before any write; snapshot owned cells and relevant non-cell state; commit only exact accepted owned regions; verify commit and rollback independently. Preserve the VBA guard until the full production-adapter chain has its own synthetic and native acceptance.

The branch HEAD immediately before this documentation update was verified from the live GitHub branch ref as `284dc84cde76a1156b654dc37a92fa96c0054b99`. Exact-head GitHub Actions run `49101403884` completed **4/4 SUCCESS** (Windows and Ubuntu full regression, plus both synthetic safety jobs). This CI result is separate from the operator's native Excel COM result.

The earlier header reference to `8a07526324689bc86a9c3d40065c4a34253165da` is a historical checkpoint, not the live branch tip at the time of this native execution. Official acceptance remains **8/72**; privacy acceptance and operational acceptance remain **NO**.


## 2026-12-13 — P1 fail-closed ledger requirement for in-session Restore

A source-level blocker identified in the prior ownership review has been closed without changing the standalone preview contract.

In `Python/tools/restore_daily_replacement_facts.py`:
- `_RestoreOutputBackend` now accepts `require_ledger` (default `False`).
- When `require_ledger=True`, `_validate_ledger_schema` rejects a missing `DAILY_CHANGE_LEDGER` before `_apply_master_projection` or any other business write.
- The row writer also refuses a missing ledger in required mode.
- Standalone preview behavior remains backward-compatible and may omit the optional ledger.
- `restore_replacements_and_recompute` exposes the explicit flag.
- CLI `main` enables it only when `--response` is supplied, which is the Excel/VBA in-session bridge contract. This matches the VBA preflight, which requires all five sheets.

Commits:
- `9b4812b1cd62af0b8f2c9ef08dc889662852dd52` — implementation.
- `4315e4709184e4ff5e42b67edbde8ce80a0eca3f` — focused tests.

GitHub Actions exact-head run `49103977128` on `4315e4709184e4ff5e42b67edbde8ce80a0eca3f`: **4/4 SUCCESS**.
- Windows full regression: **3,711 passed / 25 warnings**.
- Ubuntu full regression: **3,710 passed / 1 skipped / 24 warnings**.
- Windows and Ubuntu synthetic safety jobs: SUCCESS.

This is source + CI evidence only. It does not prove production adapter integration, actual installed VBA module parity, or operational Restore. No Excel workbook was opened and no macros or production Restore/Apply were invoked by this change.

Next P1 work remains the production-specific five-sheet adapter design and integration. Preserve `vbObjectError + 2912`; no generic A1 copy, no real Restore/Apply, no increase to official acceptance 8/72.


## 2026-12-13 — P1 ledger VBA renderer/schema parity gate

A second source-level gap was found while advancing P1: the Python Restore backend could classify either modern A:L or legacy A:S ledger headers, but it did not prove that the embedded `modDailyChangeLedger` renderer matched that detected schema. The same macro name exists in both variants, while their column layouts differ.

Implemented a fail-closed identity handshake:
- Modern `daily_change_ledger_in_place_vba.VBA_CODE` now exposes `DailyChangeLedgerSchemaVersion()` returning `MODERN_A_L`.
- Legacy `daily_change_ledger_vba.VBA_CODE` exposes the same public function returning `LEGACY_A_S`.
- In required in-session bridge mode, `_RestoreOutputBackend` invokes that function after exact header classification and before `_apply_master_projection` or any business write.
- Missing/unreadable marker or schema mismatch aborts the staged Restore.
- Standalone preview mode remains unchanged.
- The existing THERAPIST_DAILY native diagnostic was enhanced to read and assert the modern marker in its fresh fictional XLSM; no duplicate diagnostic was created.

Commits:
- `98d8ca7bfebbe5a18de65028b33acaa916a8350b` — modern renderer marker.
- `f21e006b7de8596f0748a569ecbbf3c7ab2e0975` — legacy renderer marker.
- `c66fa0eee1f7e05a966a6322abccf0a8cd8b9633` — backend schema/renderer handshake.
- `1a3dcbd20daf931af05fe9eb6dce0a2b8829e75f`, `a00832d46afae6518cf91bae225896738bcc5763`, `3b850b2f104f7f52f177175420bab30530dee9cc` — focused tests.
- `35b62908cec989317892ac5edef5da8b852725e0`, `0077fdfcf58a7cf96ff1e5bd62acf36818568f07` — native diagnostic and its contract test.

Exact-head GitHub Actions run `49104331692` for `0077fdfcf58a7cf96ff1e5bd62acf36818568f07`: **4/4 SUCCESS**.
- Windows full regression: **3,715 passed / 29 warnings**.
- Ubuntu full regression: **3,714 passed / 1 skipped / 26 warnings**.
- Windows and Ubuntu synthetic safety jobs: SUCCESS.

This remains source + CI evidence. The updated THERAPIST_DAILY native diagnostic still needs one operator-PC run because it now proves that Excel can execute/read the version marker in the injected production VBA module. It uses a fresh fictional XLSM, never opens an existing workbook, and never invokes Restore/Apply. The marker does not identify the user's final shell until that shell is separately inspected or built from the corresponding installer. Do not remove `vbObjectError + 2912`.

Official acceptance remains 8/72; privacy and operational acceptance remain NO.


## 2026-12-13 — full 46-conversation export cross-check and ownership inventory refresh

The operator supplied a refreshed `Diomil-ChatGPT-Markdown-export (6).zip` containing 46 conversations through 2026-12-13. The full export confirms the P1 Restore sequence and, importantly, the earlier private V5 candidate work in conversation 045.

Historical V5 facts confirmed from conversation 045:
- `DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm` was built from the previously-created `DIOMIL_H10_CLEAN_SHELL_V5.xlsm`.
- Candidate SHA-256: `fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a`.
- Build output: `V5_LEDGER_CANDIDATE=CREATED`, `V5_SOURCE_UNCHANGED=YES`, `ONLY_LEDGER_VBA_SOURCE_REPLACED=YES`, `OTHER_VBA_SOURCE_READBACK_UNCHANGED=YES`, `NATIVE_SAVE_REOPEN=PASS`, `MACROS_EXECUTED=NO`, `APPLY_RESTORE_INVOKED=NO`.
- The independent candidate verification later returned `CANDIDATE_CLEAN_SHELL_PREFLIGHT=GREEN` but `V5_LEDGER_CANDIDATE_VERIFY=SAFETY_STOP` with `ApplicationContractError`. This was not operational acceptance.
- A private XML review later identified 21 unknown element/attribute pairs. The exact namespace audit matched all 21 to `MSXLSX_15`, but the exact-pair audit still classified 20 as phone-like unknown pairs and 1 as identifier-like unknown pair requiring private review. Privacy acceptance remained NO; operational acceptance remained NO; opaque VBA/UserForms review remained required.
- The candidate is a useful private artifact, not proof of the final approved `--shell`. The real shell identity remains unresolved. Do not re-run the old candidate build, candidate preflight, or XML audits already recorded GREEN/complete; do not treat the candidate as cleared.

The descriptive ownership inventory `daily_restore_sheet_ownership.py` was corrected to reflect the actual evidence state: all five isolated native ownership probes are now recorded `NATIVE_GREEN`, while every sheet remains explicitly `BLOCKED_` for integrated production adapter/transaction acceptance. This avoids the stale and misleading label “pending native ownership” without authorizing any writes.

Commits:
- `f30e3883f7b484942e0b086fbfa96483a501bd56` — ownership inventory refresh.
- `5b5f7c2a46988d6ee6ffcc28174911bbbc86ceb5`, `a87665f7b9280d40d41cb0ec42ddfb7213add9c9`, `dff57b3e2f3a7340ba3f0d2e29f61155b2123687` — focused test alignment and corrections.

Exact-head CI run `49104696039` at `dff57b3e2f3a7340ba3f0d2e29f61155b2123687`: **4/4 SUCCESS**.
- Windows full regression: **3,716 passed / 29 warnings**.
- Ubuntu full regression: **3,715 passed / 1 skipped / 29 warnings**.
- Windows and Ubuntu synthetic safety jobs: SUCCESS.

The first run after inventory changes exposed six stale assertions; they were corrected, and the final exact-head run above passed. Do not repeat that regression absent a new source change.

The updated modern ledger schema-marker native diagnostic remains pending one operator-PC run. It is the existing THERAPIST_DAILY controls diagnostic, extended only to assert `LEDGER_SCHEMA_MARKER=MODERN_A_L`; it is not a new duplicate test. Keep `vbObjectError + 2912` active. Production-specific five-sheet adapters remain unimplemented; actual approved shell provenance remains unresolved. Official acceptance 8/72; privacy and operational acceptance NO.


## 2026-12-13 — native modern ledger renderer/schema marker GREEN

Operator executed the already-existing updated `Python/tools/diagnose_therapist_daily_ledger_controls_native.py` against a fresh fictional XLSM. Exact reported output:

```
LEDGER_SOURCE_MATCH=YES
LEDGER_EXPECTED_LINES=550
LEDGER_ACTUAL_LINES=550
LEDGER_EXPECTED_SHA256=29c9f9ab65a7a291e09bc9b1c41a786d4fe2d959c6c2ad17b398fc07d4a3d941
LEDGER_ACTUAL_SHA256=29c9f9ab65a7a291e09bc9b1c41a786d4fe2d959c6c2ad17b398fc07d4a3d941
LEDGER_SCHEMA_MARKER=MODERN_A_L
THERAPIST_DAILY_LEDGER_NATIVE=GREEN
EMPTY_LEDGER_NOOP=YES
FOREIGN_CONTROLS_PRESERVED=YES
PROGRAM_CELLS_PRESERVED=YES
SAVE_CLOSE_REOPEN=YES
EXISTING_WORKBOOKS_OPENED=NO
RESTORE_OR_APPLY_INVOKED=NO
LEDGER_SCHEMA_MARKER_NATIVE_EXIT_CODE=0
```

Synthetic output: `Excel/previews/DIOMIL_THERAPIST_LEDGER_MARKER_NATIVE_20261213_134506/FICTIONAL_THERAPIST_DAILY_LEDGER.xlsm`.

This closes the native proof that the modern production VBA renderer source is injected/read back exactly in the fictional workbook and exposes `DailyChangeLedgerSchemaVersion() = MODERN_A_L`; existing THERAPIST_DAILY control/panel invariants and Save/Close/ReadOnly-Reopen remain GREEN. No existing workbook was opened and no Restore/Apply was invoked.

Scope boundary: this proves the modern module variant only in the synthetic diagnostic. It does not identify the user's final approved shell, prove a legacy A:S embedded module in that shell, or integrate THERAPIST_DAILY with the five-sheet transaction. No production writes are authorized.

Live branch HEAD at the time of recording: `7ce04bb1f081e70102b5b02b2292682dd90c3471`; exact-head GitHub Actions push run `49105128350` completed SUCCESS. The marker-native operator result is separate from CI.

**Next P1 engineering work:** begin production-adapter design from existing native evidence and source writers, not another isolated probe. The five adapter contracts must cover (1) replacement facts selected J/Status rows and VeryHidden state, (2) exact dual-schema ledger mapped Status/RestoredAt plus renderer marker and DisplayRow preservation, (3) THERAPIST_DAILY validated preview CellPatch set plus ledger panel and exact control snapshots, (4) MASTER_SCHEDULE exact 11/13-column generated projection plus formula/toolbar/out-of-schema object preservation, and (5) DAILY_STATISTICS report-title-guarded A:C rebuild with merged-title/width/format preservation and D+ preservation. All five must preflight and snapshot before any mutation; rollback must restore and verify both owned cells and relevant non-cell state. Keep `vbObjectError + 2912` active until production adapters and native transaction acceptance pass.

Official acceptance remains 8/72; privacy and operational acceptance remain NO.


## 2026-12-13 — P1 adapter tranche 1: replacement facts + dual-schema ledger

Added the first production-specific in-session Restore adapter implementations in `Python/rehab_excel/daily_restore_sheet_adapters.py`:

- `DailyReplacementFactsRestoreAdapter`: exact A:J header validation in source and target; selected ReplacementId uniqueness/presence; immutable A:I identity/content equality; target must be unprotected; source status must be RESTORED and target ACTIVE; formula cells rejected; snapshots only selected J/Status values plus sheet visibility; commit writes only selected J cells and sets VeryHidden; commit and rollback state verified.
- `DailyChangeLedgerRestoreAdapter`: exact modern A:L or legacy A:S classification in both workbooks; embedded VBA marker checked in both preview and target against the classified schema; selected ChangeID uniqueness; source/target row-presence parity; immutable fields through DisplayRow compared; only mapped Status/RestoredAt cells snapshotted/written/verified; DisplayRow and all other columns preserved. An ID absent from both ledgers remains allowed to match the existing authoritative backend behavior; asymmetric absence fails closed.
- Both adapters reject protected targets and formula-bearing owned cells. They implement the transaction adapter protocol but are **not yet wired into** the in-session five-sheet coordinator/VBA bridge.

Added `Tests/test_daily_restore_sheet_adapters.py` covering facts-only J updates, immutable identity mismatch, modern and legacy ledger mappings, DisplayRow preservation, marker mismatch, malformed schema, rollback, and asymmetric row-presence rejection.

Development caught and corrected three test/source defects before final acceptance: import of the wrong status constant, missing Excel `Range.End` behavior in the test double, and an undefined ledger status constant. The final exact-head regression is GREEN; do not repeat it absent code change.

Commits in this tranche: `00e96e68e16f2c179c9e64ae6a7806a3681ac766`, `bf0481b17b4a674303dcfa159ea00512dc8d7bf5`, `8f26f061d9281aefcbb5229ce693ccf75d94e2b8`, `eb994cfd1fd2a3d73d7b151b63ede45974d18c4b`, `1c0599c6172cd188c4603808e1b983d0414b9ce4`, `636549b96d3b22d91a281e99b2af41fa6676fa31`, `954a1685e478b7d3cf360696302ff346344b57e8`, `2895fc134410c1d663099cc45f0746e1f9673789`.

Exact-head Actions run `49105926983` on `2895fc134410c1d663099cc45f0746e1f9673789`: **4/4 SUCCESS**. Windows regression: **3,723 passed / 29 warnings**. Ubuntu regression: **3,722 passed / 1 skipped / 27 warnings**. Windows and Ubuntu synthetic safety jobs SUCCESS.

Scope remains limited to the two isolated adapter classes and their mocked COM contract tests. No production workbook, actual Restore/Apply, or native Excel integration was run. The three remaining adapters (THERAPIST_DAILY, MASTER_SCHEDULE, DAILY_STATISTICS) and integration with the coordinator are still required. Keep `vbObjectError + 2912` active. Official acceptance remains 8/72; privacy and operational acceptance NO.
