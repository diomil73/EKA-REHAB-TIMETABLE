# DIOMIL — Σταθερό μητρώο δοκιμασιών αποδοχής μέχρι το πραγματικό λειτουργικό demo
**Καταγραφή:** 2026-12-06. **Branch:** `work/afternoon-medical-scope-20261115`. **Κατάσταση:** PLAN ONLY, όχι πιστοποιημένο υπόλοιπο ούτε υπόσχεση ημερομηνίας.

## Κανόνας αρίθμησης και στόχος
**18 μέρη × 4 διακριτά κριτήρια αποδοχής = 72 αριθμημένες δοκιμασίες (D01.1–D18.4).** Ο αριθμός είναι **σχεδιασμένος σταθερός κατάλογος επιχειρησιακής αποδοχής**, όχι 72 εκτελέσεις pytest ούτε μετρημένο πλήθος αναγκαίων προσπαθειών.

Ο κατάλογος αντιστοιχεί στο **ιδιωτικό, εγκεκριμένο, λειτουργικό demo με πραγματικά τρέχοντα δεδομένα** όπως ζητεί το `REAL_DATA_DEMO_ACCEPTANCE_AND_FULL_HANDOFF_20261116.md`. Το τεχνικό synthetic demo είναι διαφορετικό ορόσημο και δεν δίνει αυτόματα τελική αποδοχή. Απογευματινό και πρόοδος ασθενών περιλαμβάνονται επειδή καταγράφονται ως απαιτήσεις, αλλά προϋποθέτουν ξεχωριστή συμφωνία για την πραγματική μορφή/UI. Στάθμιση/απόφαση για MVP υποσύνολο μόνο με ρητή αλλαγή έκδοσης καταλόγου.

**Προσοχή στις παλιές αποδείξεις:** Ιστορικά GREEN native και χιλιάδες Python tests παραμένουν έγκυρα **στο δικό τους ακριβές scope** και δεν επαναλαμβάνονται. Οι 72 θέσεις αρχικοποιούνται `PENDING_RECONCILIATION` μέχρι να γίνει αντιστοίχιση του υπάρχοντος αποδεικτικού σε καθεμία. Το `0/72` στην απογραφή σημαίνει **μη αναγνωρισμένες ως πλήρεις θέσεις αυτού του νέου μητρώου**, ΟΧΙ ότι δεν έχει γίνει εργασία. Ο πραγματικός αριθμός *υπολειπόμενων* επιβεβαιώνεται μόνο μετά την αντιστοίχιση και μπορεί να είναι μικρότερος του 72.

## Σταθερή απογραφή μερών
| Μέρος | Λειτουργία | Δοκιμασίες | Επίσημα αποδεκτές στο μητρώο | Κατάσταση |
|---|---|---:|---:|---|
| 01 | Restore: όρια φύλλων | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 02 | Restore: πλήρης ανάκτηση | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 03 | Εβδομαδιαίες συγκρούσεις | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 04 | Εγκρίσεις κοινών συνεδριών | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 05 | Grouped Save συναλλαγή | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 06 | Grouped Save φόρμα | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 07 | PIN και sessions | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 08 | Trusted service και ταυτότητα | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 09 | Ορατότητα / κλείδωμα / εξουσιοδότηση | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 10 | Daily input εφαρμογή | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 11 | Αναπληρώσεις | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 12 | Κλείσιμο ημέρας / ιστορικό | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 13 | Μητρώα | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 14 | Εξωτερικοί και απογευματινό | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 15 | Patient stats και πρόοδος | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 16 | Therapist stats / διοίκηση | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 17 | Ιδιωτική εισαγωγή πραγματικών δεδομένων | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |
| 18 | Τελική λειτουργική αξιολόγηση demo | 4 | 0/4 | ΜΗ ΑΠΟΔΕΚΤΟ |

## Αναλυτικές 72 δοκιμασίες
`S` = μικρό καθημερινό παράθυρο 10–20 λεπτών· `M` = μεσαίο παράθυρο 20–45 λεπτών· `L` = σύνθετο παράθυρο 45–90 λεπτών **χρόνου συμμετοχής χρήστη**. Είναι **μπλοκ προγραμματισμού**, όχι εκτίμηση διάρκειας ή εγγύηση ολοκλήρωσης, και μπορεί να σπάσουν σε πολλαπλές συνεδρίες. Ο χρόνος μηχανής δεν ισούται με χρόνο επίλυσης.

| Test ID | Αμετάβλητο κριτήριο PASS | Παράθυρο | Αποδοχή |
|---|---|:---:|---|
| D01.1 | Επιτρεπόμενες περιοχές και τύποι για 5 φύλλα | S | PENDING |
| D01.2 | Δυναμικά trailing όρια και αρνητικές περιοχές | M | PENDING |
| D01.3 | Native merged/protected/formula/shape δοκιμή | M | PENDING |
| D01.4 | Μη εξουσιοδοτημένο clear δεν αλλάζει workbook | L | PENDING |
| D02.1 | Preview→commit και ακριβής readback | S | PENDING |
| D02.2 | Αποτυχία ενδιάμεσης αντιγραφής και rollback | M | PENDING |
| D02.3 | Save failure/διακοπή και snapshot recovery | M | PENDING |
| D02.4 | Missing sheet/άκυρο fact πριν από Save | L | PENDING |
| D03.1 | Ενιαία effective weekly-over-legacy κατάσταση | S | PENDING |
| D03.2 | ΦΘ και επώνυμο Ρομπότ δεσμεύουν πόρο | M | PENDING |
| D03.3 | Αρνητικές επικαλύψεις ημερών/ωρών/διάρκειας | M | PENDING |
| D03.4 | Θετικές πολυομαδικές και ΕΦΑ επαναλήψεις | L | PENDING |
| D04.1 | Θετική ακριβής έγκριση με πλήρες membership | S | PENDING |
| D04.2 | Stale/λάθος/διπλά μέλη απορρίπτονται | M | PENDING |
| D04.3 | Επικαλυπτόμενες μη όμοιες ώρες απορρίπτονται | M | PENDING |
| D04.4 | Epoch/provenance/revocation απορρίπτουν παλιές εγκρίσεις | L | PENDING |
| D05.1 | PATIENT_PLANNER+WEEKLY+MASTER ατομικό write | S | PENDING |
| D05.2 | CLEAR-only και κενό πρόγραμμα με ρητή πολιτική | M | PENDING |
| D05.3 | Renderer exception rollback όλων των φύλλων | M | PENDING |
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
| D12.2 | Amendment version chain immutable | M | PENDING |
| D12.3 | Patient/therapist history readback | M | PENDING |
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
| D15.2 | Native patient report/chart/navigation | M | PENDING |
| D15.3 | 15ήμερη πρόοδος schema και milestones | M | PENDING |
| D15.4 | Admin Observer πρόοδος χωρίς stats leakage | L | PENDING |
| D16.1 | Therapist history όλων των περιόδων | S | PENDING |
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
