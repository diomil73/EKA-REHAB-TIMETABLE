# DIOMIL — Εξελισσόμενο λειτουργικό pilot

> **25/12/2026 — R04C αποδεκτή στο εικονικό pilot (8/8).** Σύμφωνα με την τοπική έξοδο PowerShell, κρατάμε το `DIOMIL_FUNCTIONAL_PILOT_856371116bce.xlsm` και όλα τα αποδεικτικά του. R04B `d232e4263961` ανέπαφη. Διακομιδή 23/11 και αναβολή μίας ΦΘ 24/11, ανεξάρτητες επαναφορές και προσομοίωση μετάβασης στην Τρίτη. Χωρίς Apply ή αποδοχή παραγωγής. Συνέχεια από R04C χωρίς επανάληψη, με διάκριση επαναφοράς κελιού και γραμμής και διαχείριση απουσίας ΦΘ.

> **25/12/2026 — R04B (PT_MOVE_2) αποδεκτή στο εικονικό pilot.** Σύμφωνα με την έξοδο PowerShell του χειριστή, διατηρούμε το `DIOMIL_FUNCTIONAL_PILOT_d232e4263961.xlsm` και τα αποδεικτικά του. Επιτυχία 4/4 μετά το άνοιγμα, A5=10:45 και A6=11:30, αποδεκτή R04 `cabacc5574e7` ανέπαφη. Χωρίς εφαρμογή ή αποδοχή παραγωγής. Επόμενο θέμα οι απουσίες, χωρίς επανάληψη R01–R04B.

### R04D — Ολοήμερη απουσία και επιστροφή ΦΘ · εκκρεμεί Windows Excel

Με ενεργές μακροεντολές οι διευθύνσεις κελιών δεν φαίνονται. Οι οδηγίες χειριστή σε κάθε νέα έκδοση χρησιμοποιούν ορατά ονόματα, ώρες, ημερομηνίες και λεζάντες κουμπιών.

Χρησιμοποιούμε το αποδεκτό R04C χωρίς νέα άσκηση R04C. Με κλειστό Excel, από τη ρίζα του ενημερωμένου κλάδου εκτέλεσε

```powershell
python Python/tools/start_fictional_day_therapist_pilot.py --confirm-fictional-only --from-r04c DIOMIL_FUNCTIONAL_PILOT_856371116bce.xlsm
```

Άνοιξε MASTER → Ημερήσιο πρόγραμμα στο νέο εικονικό αντίγραφο. Το «Σήμερα» του R04C είναι πλέον Τρίτη 24/11/2026.

1. Επίλεξε το όνομα του φυσικοθεραπευτή στην πρώτη μπλε κεφαλίδα δεξιά από τις ώρες → Απουσία ΦΘ. Επιβεβαίωσε την Τρίτη και τις δύο συνεδρίες. Αναμένονται δύο εκκρεμότητες.
2. Πάτησε Δευτέρα (23/11). Καμία εκκρεμότητα, η μετακίνηση στις 11:30 παραμένει. Το εσωτερικό όνομα WED αφορά το τρίτο κουμπί που μετά την αλλαγή ημέρας δείχνει Δευτέρα.
3. Πάτησε Σήμερα → Τρίτη. Αναμένονται δύο εκκρεμότητες.
4. Ανανέωση. Παραμένουν δύο.
5. Επίλεξε ξανά το ίδιο όνομα στη μπλε κεφαλίδα → Επιστροφή ΦΘ και επιβεβαίωσε. Αναμένονται μηδέν εκκρεμότητες. MASTER → Save & Exit, μετά Enter στο PowerShell.

Επιτυχία απαιτεί R04D_THERAPIST_EXERCISE_ACCEPTED=YES και ACCEPTED_R04C_UNCHANGED=YES. Διατήρησε αντίγραφα και αποδεικτικά.

Η απουσία είναι ολοήμερη μόνο στο εικονικό πρωινό πρόγραμμα της ημερομηνίας που προβάλλεται. Η επιστροφή αναιρεί την ολοήμερη απουσία του ΦΘ, διατηρώντας ανεξάρτητες αλλαγές ασθενών. Το Ιστορικό ανοίγει τον πίνακα αλλαγών ασθενών. Οι κινήσεις ΦΘ καταγράφονται χωριστά. Εκκρεμούν απουσία μέρους ημέρας, προσωρινές αναπληρώσεις, επανεξέταση κατά την επιστροφή και οριστικοποίηση. Δεν καλείται Apply παραγωγής.

### R04C — Τοπική αποδοχή μετά τη διόρθωση VBA

Ο χειριστής ανέφερε R04C_INSTALL_AND_REOPEN=GREEN COMPLETED_STEPS=0/8 πριν την άσκηση, R04C_PATIENT_EXERCISE_ACCEPTED=YES μετά την αποθήκευση και ACCEPTED_R04B_UNCHANGED=YES. Ο έλεγχος GitHub Actions 51837521677 του κώδικα 5e3133f0 πέρασε. Το πρώτο αντίγραφο 48aecd1a4d00 είχε σταματήσει στον έλεγχο VBA και δεν είναι βάση συνέχειας.

Η επαναφορά της 23/11/2026 άφησε ενεργή την αναβολή της 24/11. Η μετάβαση ASOF24 και η ανανέωση προηγήθηκαν της επαναφοράς της 24/11. Τα επιπλέον TODAY δεν ακύρωσαν την άσκηση. Με μία ενεργή γραμμή η εντολή UNDO|10000000 δεν αποδεικνύει ποιο κουμπί χρησιμοποιήθηκε. Δεν τεκμηριώνεται μαζική δοκιμή πολλών γραμμών, παραγωγική αλλαγή ημέρας, εκτέλεση θεραπειών ή στατιστικό κλείσιμο.

Παρατήρηση χειριστή για το επόμενο αντίγραφο — το επάνω κουμπί ζητά κελί ΦΘ και έχει ίδιο τίτλο με την ενέργεια της γραμμής. Χρειάζονται ξεχωριστές λεζάντες και εύκολη μετάβαση στο ιστορικό ημέρας. Διατηρούμε ανέπαφο τον κώδικα επαλήθευσης του αποδεκτού R04C. Για απουσία ΦΘ κρατάμε χωριστά την εκκρεμή ανάθεση, την αναπλήρωση και τη ρητή αναστολή λόγω έλλειψης διαθέσιμου θεραπευτή.

### R04C — Ιστορικές οδηγίες της ολοκληρωμένης δοκιμής

Η αποδεκτή βάση R04B παραμένει ανέπαφη. Με κλειστό Excel, από τη ρίζα του ενημερωμένου κλάδου εκτέλεσε

```powershell
python Python/tools/start_fictional_day_patient_pilot.py --confirm-fictional-only --from-r04b DIOMIL_FUNCTIONAL_PILOT_d232e4263961.xlsm
```

Στο νέο εικονικό αντίγραφο πήγαινε MASTER → Ημερήσιο πρόγραμμα. Έλεγξε την προεπισκόπηση πριν επιβεβαιώσεις.

1. Δευτέρα 23/11/2026, B6 στις 11:30 → Κατάσταση → 1 (διακομιδή). Επηρεάζονται η Εργοθεραπεία και η ΦΘ της Δευτέρας.
2. Αύριο, Τρίτη 24/11 → B5 στις 10:45 χωρίς διαγράμμιση.
3. B5 → Αναβολή → 1 (αναβολή από το τμήμα μόνο της συγκεκριμένης συνεδρίας).
4. Σήμερα → Δευτέρα, με τη διακομιδή ακόμη ενεργή.
5. Στον κάτω πίνακα πάτησε Επαναφορά όλων ημέρας. Η διακομιδή μένει στο ιστορικό ως επαναφερμένη.
6. Σήμερα = 24/11 (δοκιμή) → η Τρίτη διατηρεί τη δική της αναβολή.
7. Ανανέωση → η αναβολή παραμένει.
8. Επαναφορά στη γραμμή της αναβολής της Τρίτης. Έπειτα MASTER → Save & Exit, Enter στο PowerShell.

Επιτυχία απαιτεί R04C_PATIENT_EXERCISE_ACCEPTED=YES και ACCEPTED_R04B_UNCHANGED=YES. Διατήρησε αντίγραφα και αποδεικτικά. Οι σημάνσεις Σήμερα και Αύριο αλλάζουν μόνο στο εικονικό σενάριο. Η ημερομηνία εκτέλεσης συνδέει κάθε αλλαγή με το πρόγραμμα. Η προετοιμασία δεν κλείνει ημέρα, δεν αποτελεί εκτέλεση και δεν οριστικοποιεί στατιστικά.

**Όρια δοκιμής.** Η προβολή ξεκινά από κελί ΦΘ και διαβάζει και τις υπόλοιπες πρωινές ειδικότητες του ασθενούς, ακόμη και χωρίς όνομα θεραπευτή. Προεπισκόπηση πριν από την καταχώριση. Διακομιδή και προσωρινό εξιτήριο καλύπτουν όλη την ημέρα. Ιατρική αναβολή ημέρας, διαστήματος ή συνεδρίας. Χωριστά μη προσέλευση και αναβολή τμήματος συγκεκριμένης θεραπείας, ΦΘ, ρομποτικής ή και των δύο. Οκτώ αλλαγές ασθενούς ανά ημερομηνία στον πίνακα, με επαναφορά ανά εγγραφή, επιλογή ή ημέρα. Το ιστορικό περιλαμβάνει και τις αναιρέσεις. Για απολογισμό απαιτείται η τελική κατάσταση ανά συνεδρία, όχι άθροισμα ενεργειών.

**Εκκρεμότητες.** Η πολιτική καλύπτει και το απόγευμα σε συνθετικές δοκιμές. Δεν υπάρχει απογευματινό πρόγραμμα στο παρόν αντίγραφο. Εκκρεμούν απουσία/επιστροφή θεραπευτή, αναπλήρωση, διαχείριση θέσης και τελική αναστολή χωρίς διαθέσιμο θεραπευτή. Εκκρεμής ανάθεση δεν μετρά ως απουσία ασθενούς ούτε ως τελική αναστολή. Η απώλεια ασθενούς μετρά χωριστά από τη χρήση θέσης θεραπευτή. Δεν γράφεται παραγωγικό MASTER, DAILY_INPUT ή ιστορικό κλεισμένης ημέρας.

### R04B — Μετακίνηση μίας συνεδρίας

Η τοπική αναφορά για το νέο αντίγραφο έδειξε TODAY → MOVE|B5|11:30 → TOMORROW → TODAY → REFRESH → REFRESH, R04B_INSTALL_AND_REOPEN=GREEN, R04B_CLOCK_DISPLAY=OK και R04B_MOVE_EXERCISE_ACCEPTED=YES. Η αλλαγή αφορά τη Δευτέρα 23/11/2026. Η Τρίτη διατηρεί το αρχικό πρόγραμμα. Το GitHub Actions run 51832757178 του 3e2d1d17 ολοκληρώθηκε επιτυχώς.

Στο διατηρημένο ab0007b94448 είχε ολοκληρωθεί η σειρά, αλλά το πρόσθετο TOMORROW μετά τη δεύτερη ανανέωση μηδένισε τον μετρητή progress. Το τελικό TODAY τον άφησε στο 0/4. Η εμφάνιση hh:mm ήταν ξεχωριστό πρόβλημα. Οι παρακάτω οδηγίες είναι ιστορικές για αναπαραγωγή σε δοκιμαστικό περιβάλλον.

Με κλειστό Excel, από τη ρίζα του ενημερωμένου branch σε Windows PowerShell, εκτέλεσε

```powershell
python Python/tools/start_fictional_day_move_pilot.py --confirm-fictional-only --from-r04 DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm
```

1. Χρησιμοποίησε μόνο το αντίγραφο που ανοίγει ο εκκινητής. Στο MASTER άνοιξε το Ημερήσιο πρόγραμμα.
2. Τη Δευτέρα 23/11/2026 επίλεξε B5 στις 10:45. Πάτησε Αλλαγή ώρας και δώσε 11:30. Έλεγξε τη συνεδρία στο B6.
3. Με Αύριο επιβεβαίωσε ότι η Τρίτη παραμένει στις 10:45. Πάτησε Σήμερα και μετά Ανανέωση. Η Δευτέρα πρέπει να παραμένει στις 11:30.
4. MASTER → Save & Exit. Μετά το κλείσιμο πάτησε Enter στο PowerShell. Επιτυχία απαιτεί `R04B_MOVE_EXERCISE_ACCEPTED=YES`, `KEEP_R04B_PILOT` και `ACCEPTED_R04_UNCHANGED=YES`. Διατήρησε όλα τα αντίγραφα και τα αποδεικτικά και σε περίπτωση διακοπής.

Η αλλαγή αφορά μόνο τη συγκεκριμένη ημέρα. Το εβδομαδιαίο πρόγραμμα μένει ανέπαφο. Απουσίες, ακυρώσεις και επιστροφή παραμένουν επόμενα βήματα. Η αποδοχή της R04 παρακάτω αφορά τη βάση της δοκιμής.

> **25/12/2026 — R04 (PT_TEAM_1) αποδεκτή στο εξελισσόμενο ΕΙΚΟΝΙΚΟ pilot · νεότερο σημείο συνέχειας.** Βάση: `DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm`, release 4, parent `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Ο χειριστής ανέφερε από το PowerShell ότι το υπάρχον `-exercise-accepted.json` συμφωνεί με το manifest και το SHA-256 του αποθηκευμένου XLSM, με πέντε βήματα (23/11 TODAY → 24/11 TOMORROW → 24/11 REFRESH → 25/11 WED → 23/11 TODAY), DatedViews/Refresh/EmptyDay/ReturnToday/FictionalOnly=True, ProductionAcceptance=False. Το source receipt γράφεται μετά από verify_saved/verify_events. Η καταγραφή συμφιλιώνει το αναφερθέν τοπικό αποδεικτικό, όχι νέα native εκτέλεση ή ανεξάρτητη ανάγνωση των τοπικών αρχείων από το GitHub. Το `--inspect-r04` αφορά το παλαιό μικτό R04, όχι το διορθωμένο PT_TEAM_1· δεν επαναλαμβάνουμε τις R01–R04, δεν παρακάμπτουμε τους ελέγχους και διατηρούμε και τις δύο εκδόσεις, τα manifest/receipts και όλα τα traces. Δείτε την πλήρη έκθεση και τα όρια στο [DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md](DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md), ενότητα 25/12. **Επόμενο στάδιο (προτεινόμενη ονομασία R04B):** χρονολογημένη αλλαγή συγκεκριμένης ημέρας χωρίς αλλοίωση του εβδομαδιαίου προγράμματος, απουσίες/ακυρώσεις ασθενών, απουσία/επιστροφή ΦΘ, με επαλήθευση όλων των ειδικοτήτων στο date-effective MASTER. Μετά R05, ελεγχόμενες προτάσεις/αποφάσεις αναπληρώσεων, εξιτήρια, κλείσιμο ημέρας και στατιστικά. Δεν υλοποιήθηκε ακόμη R04B/R05. Apply/Grouped Save/production gates παραμένουν κλειστά, 8/72 κλινικής/πλήρους αποδοχής αμετάβλητο. Η παλαιότερη ένδειξη «εκκρεμεί R04» παρακάτω είναι ιστορική.

## 25/12/2026 — Συμφιλίωση τελικής αποδοχής R04 PT_TEAM_1 (νεότερο checkpoint)

**Απόφαση:** διατηρούμε το αποδεκτό λειτουργικό εικονικό βιβλίο `DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.xlsm` ως βάση της επόμενης επέκτασης. Δεν επαναλαμβάνουμε εγγραφή ασθενών, εβδομαδιαίο πρόγραμμα, μητρώο προσωπικού ή τις πέντε ημερήσιες προβολές R01–R04. Κρατάμε τα προηγούμενα βιβλία ανέπαφα, το `DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm` (παλαιό mixed-scope) ως ιστορικό και το νεότερο PT_TEAM_1 με τα δικά του τεκμήρια.

### Πραγματικό αναφερθέν τοπικό αποτέλεσμα (PowerShell)

Ο χειριστής εξέτασε τα υπάρχοντα `Excel/previews/DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7.json`, `DIOMIL_FUNCTIONAL_PILOT_cabacc5574e7-exercise-accepted.json` και το αντίστοιχο XLSM μέσω `Get-Content`, `ConvertFrom-Json` και `Get-FileHash -Algorithm SHA256`. Η έξοδος στη μεταγενέστερη κοινόχρηστη συνομιλία ήταν:

| Έλεγχος | Αναφερθέν αποτέλεσμα |
| --- | --- |
| Scope | PT_TEAM_1 |
| Release | 4 |
| Parent | DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm |
| ManifestMatches | True |
| SHA256_MATCH | True |
| DatedViews | True |
| Refresh | True |
| EmptyDay | True |
| ReturnToday | True |
| FictionalOnly | True |
| ProductionAcceptance | False |
| HistoryCount | 5 |

| Ημερομηνία | Ενέργεια |
| --- | --- |
| 2026-11-23 | TODAY |
| 2026-11-24 | TOMORROW |
| 2026-11-24 | REFRESH |
| 2026-11-25 | WED |
| 2026-11-23 | TODAY |

**Ερμηνεία και όρια αποδεικτικού:** το `-exercise-accepted.json` του R04 PT_TEAM_1 δημιουργείται στο `run()` του `Python/tools/start_fictional_day_pilot.py` μετά από `verify_saved`, έλεγχο πλήθους βημάτων, `verify_events`, ανεξάρτητες αποθηκευμένες προβολές και `evidence.unchanged()`/ `tracking.unchanged()`. Το code checkpoint `c58a0f10a321347e79cd990b1cc67c06f1ff6c3f` είχε 71 τοπικές δοκιμές σύμφωνα με τον επίσημο οδηγό και [CI 51288606753](https://github.com/diomil73/EKA-REHAB-TIMETABLE/actions/runs/51288606753) 5/5 SUCCESS (επιβεβαιώθηκε εκ νέου στις 25/12). Το branch HEAD πριν την παρούσα ενημέρωση ήταν `72fa60a4af28ab03c8ed909f54ebe2b3c165a976`. Το παραπάνω είναι **operator-reported read-only verification of the preserved acceptance receipt** και επαληθευμένη αντιστοίχιση του κώδικα παραγωγής του receipt, όχι νέα native εκτέλεση από τον agent ούτε πρόσβαση στα τοπικά XLSM/JSON. Δεν αναφέρθηκαν οι πλήρεις τιμές SHA-256 ή η αρχική κονσόλα με τα `ACCEPTED_R03_UNCHANGED`/ `PRIOR_R04_UNCHANGED`· δεν τις επινοούμε. Δεν ανεβάζουμε τα τοπικά artifacts στο δημόσιο GitHub. Η ύπαρξη και συμφωνία του receipt και το ιστορικό υποστηρίζουν την περιορισμένη αποδοχή της ημερήσιας προβολής στο εικονικό pilot. Στην επόμενη αναβάθμιση ο μηχανισμός πρέπει να ξαναδεσμεύσει read-only το ακριβές αποδεκτό R04, το receipt/manifest/hash, τον γονέα και τις υπάρχουσες αποδεκτές λειτουργίες, χωρίς νέα εκτέλεση του παλαιού σεναρίου.

**Διευκρίνιση για SAFETY STOP:** η `inspect_prior()` συγκρίνει το manifest του **παλαιού mixed R04** με σχήμα χωρίς `scope`; δεν επιθεωρεί το διορθωμένο PT_TEAM_1 ως prior mixed. Το επιπλέον `scope: PT_TEAM_1` εξηγεί τη γενική ασυμφωνία, όχι διαφορετικό R03. Η υπάρχουσα αποδοχή επίσης εμποδίζει επανεκτέλεση (`R04 already accepted. Keep that workbook`). Μην αλλάξετε JSON για να περάσει ο έλεγχος, μην χρησιμοποιήσετε `--resume` σε αποδεκτό workbook, μην διαγράψετε αποδεικτικά και μην ξανατρέξετε την ιστορική εντολή εγκατάστασης που ακολουθεί.

### Ακριβής συνέχεια προς το demo (χωρίς νέα εργασία στον κώδικα σε αυτό το checkpoint)

1. Ελέγξτε το πραγματικό remote HEAD, διαβάστε τους οδηγούς και εντοπίστε τις ήδη υλοποιημένες υπηρεσίες / native αποδείξεις των χρονολογημένων αλλαγών. **Προτεινόμενη ονομασία:** R04B, υποσύνολο των εκκρεμών ημερήσιων λειτουργιών του R04· η ονομασία δεν ισοδυναμεί με υλοποίηση.
2. Προετοιμάστε επέκταση από το αποδεκτό R04 (read-only binding και νέο εικονικό αντίγραφο με διατήρηση δεδομένων/ID/λειτουργιών), πρώτα για αλλαγή συνεδρίας συγκεκριμένης ημερομηνίας, χωρίς μεταβολή του παγιωμένου εβδομαδιαίου προγράμματος. Ακολουθούν απουσία/ακύρωση ασθενούς, απουσία και επιστροφή ΦΘ. Διασταύρωση όλων των ειδικοτήτων πριν από οποιαδήποτε μεταβολή. Απογευματινή ΦΘ χωριστή από την πρωινή, ιατρική αναβολή όλη ημέρα ή χρονικό διάστημα σύμφωνα με τους υπάρχοντες κανόνες.
3. Μετά την αποδοχή των ημερήσιων συναλλαγών, R05: επανυπολογισμός υποψήφιων αναπληρώσεων πάνω στο ενημερωμένο date-effective MASTER όλων των ειδικοτήτων και ρητή έγκριση, εξιτήρια, κλείσιμο ημέρας, ιστορικό/στατιστικά. Η προετοιμασία αύριο δεν κλείνει σήμερα. Οι ημερήσιες προβολές εμφανίζουν μόνο ΦΘ/φοιτητές και οι άλλες ειδικότητες δεσμεύουν ώρες ασθενών.
4. Έπειτα εμφάνιση, ρόλοι/PIN και δοκιμαστική διανομή, φύλλο διοικητή, ατομική πρόοδος ανά δεκαπενθήμερο. Προτεραιότητα λειτουργικό επεξεργάσιμο demo, όχι οπτικά previews ή επανάληψη GREEN tests. Ενημέρωση των οδηγών σε κάθε ουσιαστικό checkpoint.

**Safety boundary:** δεν έγινε αλλαγή κώδικα, νέο pilot, native test, πραγματική εγγραφή, παραγωγική εφαρμογή, Grouped Save, ενεργοποίηση αναπληρώσεων ή τελική κλινική αποδοχή. Το επίσημο ανεξάρτητο μητρώο πλήρους κλινικής αποδοχής δεν αυξάνεται (8/72). Οι gates Journal/Restore/operation-level rollback, ανεξάρτητη επαλήθευση, data privacy και formal production acceptance παραμένουν σε ισχύ.

---

> **23/12/2026 · R04 · Ημερήσιο μόνο για την ομάδα ΦΘ** Ημερήσιες στήλες για φυσικοθεραπευτές και φοιτητές ΦΘ. Οι άλλες ειδικότητες παραμένουν στο MASTER και δεσμεύουν ώρες του ασθενή για τον έλεγχο συγκρούσεων. Ενεργός φοιτητής με πράσινο όνομα, μετά τη λήξη ουδέτερη αριθμημένη θέση με διατήρηση ιστορικού. Η πρώτη R04 `DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm` άνοιξε και αποθηκεύτηκε με μικτό πίνακα. Το `R04_SAVED_STEPS=1` τεκμηριώνει ένα βήμα που ταίριαξε στη σειρά, όχι τον αριθμό όλων των προβολών. Διατηρούμε το αρχείο για ανάγνωση με `--inspect-r04`. Η διορθωμένη R04 δημιουργείται από την αποδεκτή R03 `DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm`. Οδηγίες στο `DIOMIL_FUNCTIONAL_PILOT_INCREMENTAL_RELEASES_20261220.md`. Μία συνεδρία Excel με Ημερήσιο πρόγραμμα → Έλεγχος εβδομάδας → MASTER → Save & Exit. Αναμένονται 2, 2, 2, 0, 2 συνεδρίες ΦΘ. Κώδικας `c58a0f10a321347e79cd990b1cc67c06f1ff6c3f`, 71 τοπικές δοκιμές και πέντε επιτυχείς έλεγχοι GitHub Actions `51288606753`. Εκκρεμεί `R04_EXERCISE_ACCEPTED=YES` στο Excel των Windows. Χωρίς παραγωγικό Apply ή ενεργοποίηση αναπληρώσεων.

## R04 · Ημερήσιο πρόγραμμα Φυσικοθεραπείας

**Πεδίο του πίνακα.** Στο THERAPIST_DAILY εργαζόμαστε με φυσικοθεραπευτές και φοιτητές ΦΘ. Οι υπόλοιπες ειδικότητες διατηρούνται στο MASTER και στο PATIENT_PLANNER. Μπορούν να δεσμεύσουν ώρα του ασθενή και να αποκλείσουν συνεδρία ή αναπλήρωση ΦΘ. Δεν εμφανίζονται ως στήλες του τμήματος και δεν αυξάνουν το ημερήσιο πλήθος ΦΘ. Αν ζητηθεί κάποτε ημερήσιο πρόγραμμα άλλης ειδικότητας, θα έχει δική του προβολή και δικά του δεδομένα.

**Προηγούμενη δοκιμή.** Στο `DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm` η εγκατάσταση και η ανάγνωση της πρώτης R04 πέτυχαν. Ο έλεγχος επέστρεψε `R04_SAVED_STEPS=1` και σταμάτησε με `Partial exercise`. Ο προηγούμενος αριθμός μετρούσε βήματα που ταίριαξαν διαδοχικά με το σενάριο. Η έξοδος από μόνη της δεν αποδεικνύει πόσες προβολές έγιναν ή γιατί δεν ταίριαξε η επόμενη. Η παλαιά προβολή άθροιζε ΦΘ και Εργο σε 4. Αυτή η μέτρηση αποσύρθηκε για το ημερήσιο.

### Εκτέλεση σε μία συνεδρία Excel

Με κλειστά τα δοκιμαστικά βιβλία, από PowerShell στη ρίζα του έργου, στον κλάδο `work/afternoon-medical-scope-20261115`, εκτελούμε

```powershell
git status --short --branch
if ($LASTEXITCODE -eq 0 -and (git branch --show-current) -eq 'work/afternoon-medical-scope-20261115') {
    git pull --ff-only
    if ($LASTEXITCODE -eq 0) {
        python Python/tools/start_fictional_day_pilot.py --confirm-fictional-only --from-r03 DIOMIL_FUNCTIONAL_PILOT_c283cf6a9898.xlsm --inspect-r04 DIOMIL_FUNCTIONAL_PILOT_999e655e2dae.xlsm
    }
}
```

Η επιλογή `--inspect-r04` διαβάζει το παλιό βιβλίο χωρίς να το ανοίξει στο Excel. Ελέγχει τη σύνδεση με τη R03, τις εγγραφές και την τελευταία προβολή. Τα `PRIOR_R04_RECORDED_VIEWS` και `PRIOR_R04_VIEW_*` δείχνουν πόσες προβολές αποθηκεύτηκαν και με ποια σειρά. Τα `PRIOR_R04_MATCHED_STEPS` και `PRIOR_R04_NEXT_EXPECTED` εξηγούν την πρόοδο στον παλιό έλεγχο. Αν βρίσκονται άλλες αλλαγές στα δεδομένα, η δοκιμή σταματά ώστε να μη χαθούν.

Η διορθωμένη R04 χρησιμοποιεί νέο αντίγραφο της αποδεκτής R03 με αναγνωριστικό `PT_TEAM_1`. Δεν επαναλαμβάνουμε τις καταχωρίσεις R01–R03. Περιμένουμε την ένδειξη `R04_PT_INSTALL_AND_REOPEN=GREEN` και χρησιμοποιούμε μόνο το δοκιμαστικό αρχείο που ανοίγει η εντολή με τις συνήθεις άδειες μακροεντολών του συγκεκριμένου βιβλίου.

1. Από MASTER πατάμε **Ημερήσιο πρόγραμμα**. Στη Δευτέρα 23/11/2026 αναμένουμε τον FICTIONAL PT με τον αρχικό ασθενή στις 08:30 και τον DEMO PILOT 01 UPDATED στις 10:45. Η πρακτική του φοιτητή της R03 έληξε στις 22/11, οπότε βλέπουμε την κενή θέση **Φοιτ.1**.
2. Κάτω από τις ώρες πατάμε μία φορά **Έλεγχος εβδομάδας**. Περιμένουμε το μήνυμα ολοκλήρωσης. Ο έλεγχος χρησιμοποιεί την ίδια λειτουργία με τα ημερήσια κουμπιά. Εναλλακτικά μπορούμε να πατήσουμε χειροκίνητα **Αύριο → Ανανέωση → Τετάρτη → Σήμερα**.
3. Πατάμε **MASTER**. Οι Εργοθεραπείες στις 09:15 και 10:00 παραμένουν εκεί. Επιλέγουμε **Save & Exit** και πατάμε **Enter** στο PowerShell μετά το κλείσιμο.

| Βήμα | Ημέρα δοκιμής | Πλήθος ΦΘ |
| --- | --- | --- |
| Είσοδος | Δευτέρα 23/11 | 2 |
| Αύριο | Τρίτη 24/11 | 2 |
| Ανανέωση | Τρίτη 24/11 | 2 |
| Τετάρτη | 25/11 | 0 |
| Επιστροφή | Δευτέρα 23/11 | 2 |

Αποδοχή αποτελούν τα `R04_EXERCISE_ACCEPTED=YES`, `ACCEPTED_R03_UNCHANGED=YES` και `PRIOR_R04_UNCHANGED=YES` με το νέο όνομα στο `KEEP_R04_PILOT`. Ως τότε η επαληθευμένη βάση παραμένει η R03. Σε διακοπή κρατάμε όλα τα XLSM, JSON και τους φακέλους `R04_*`. Η ίδια εντολή αναγνωρίζει μερικώς ολοκληρωμένο αντίγραφο με το νέο αναγνωριστικό. Αν βρεθούν περισσότερα δίνουμε `--resume` με το ακριβές νέο όνομα. Δεν περνάμε το παλιό μικτό βιβλίο ως `--resume`.

### Σειρά ενσωμάτωσης

- Κάθε επιλογή ελέγχει ξανά MASTER, μητρώο και PATIENT_PLANNER με σταθερούς κωδικούς. Οι `read_recurring_change_events`, `recurring_entries_on_date` και `validate_effective_weekly_patient_slots` προηγούνται της επιλογής των συνεδριών του τμήματος. Η δέσμευση του ασθενή ελέγχεται σε ολόκληρο το διαθέσιμο πρόγραμμα. Η προβολή ακολουθεί τον υφιστάμενο κανόνα `PHYSIOTHERAPIST_RESOURCE_TREATMENTS`. Το συγκεκριμένο σενάριο έχει ΦΘ και Εργο.
- Το μητρώο διαχωρίζει τον φοιτητή από τον ΦΘ. Η `student_display_state` λαμβάνει την ημερομηνία της προβολής. Κατά την ενεργή πρακτική το όνομα έχει πράσινη γραμματοσειρά. Κατά τη λήξη το όνομα παραμένει στο ιστορικό και η διαθέσιμη θέση αποκτά ουδέτερη αριθμημένη ένδειξη. Η εποπτεία δεν δημιουργεί αυτόματη ανάθεση συνεδριών του επόπτη στον φοιτητή. Το σενάριο δεν περιέχει ενεργή φοιτητική ανάθεση. Η καταχώριση τέτοιων αναθέσεων και η κάλυψη από φοιτητή χρειάζονται χωριστή λειτουργική επιβεβαίωση.
- Τα χειριστήρια τοποθετούνται στο κενό ανάμεσα στα δύο τμήματα του πίνακα. Οι 18 θέσεις και τα 126 κελιά ελέγχονται από τις αναμενόμενες αναθέσεις. Για κάθε επιλογή το Excel κρατά `before.xlsm` και `staged.xlsm`. Η Python επαληθεύει τις αποθηκευμένες αναθέσεις και τα ενδιάμεσα αντίγραφα. Το τελικό βιβλίο ελέγχεται επιπλέον με ανεξάρτητη ανάγνωση Excel με απενεργοποιημένες μακροεντολές. Το μήνυμα του κουμπιού δηλώνει μόνο την ολοκλήρωση των εναλλαγών.
- Η επιλογή ημέρας δεν αλλάζει το DAILY_INPUT και δεν κλείνει τη σημερινή ημέρα. Ακολουθούν χρονολογημένη καταχώριση, απουσίες και ακυρώσεις, επιστροφή και επανεξέταση αναπληρώσεων. Προετοιμασία από την προηγουμένη, αλλαγή το πρωί και ενδοημερήσια διόρθωση απαιτούν νέο έλεγχο από ενημερωμένο MASTER όλων των ειδικοτήτων. Το παραγωγικό Apply παραμένει κλειστό.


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
