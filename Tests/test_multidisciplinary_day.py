import unittest
from tools.pilot_multidisciplinary_day import CASES, simulate, schedule, AccessRole


class TestDayPreview(unittest.TestCase):
    def test_scopes_and_totals(self):
        expected = ("", "RB", "PT RB", "OT RB", "PT OT RB SL PM", "PM", "OT SL", "SL", "")
        self.assertEqual(len(expected), len(CASES))
        for (_, actions), ids in zip(CASES, expected):
            with self.subTest(actions=actions):
                result = simulate(actions, role=AccessRole.SUPERUSER)
                self.assertEqual(set(result["affected"]), set(ids.split()))
                counts = result["counts"]
                self.assertEqual(len(counts), 8)
                for kind, row in counts.items():
                    slots = [s.session_id for s in schedule() if s.treatment == kind]
                    self.assertEqual(row["planned"], len(slots))
                    self.assertEqual(row["affected"], len(set(slots) & set(ids.split())))

    def test_undo_preserves_other_reason(self):
        result = simulate(CASES[7][1], role=AccessRole.SUPERUSER)
        self.assertEqual(result["affected"], {"SL": "Δεν προσήλθε"})
        self.assertEqual(result["history"][-1], ("RESTORE", ["OT"]))
        self.assertEqual(len(simulate(CASES[8][1], role=AccessRole.SUPERUSER)["history"]), 2)

    def test_overlapping_changes_are_rejected(self):
        with self.assertRaises(ValueError):
            simulate(CASES[1][1] + CASES[4][1], role=AccessRole.SUPERUSER)
        self.assertFalse(simulate((), role=AccessRole.SUPERUSER)["affected"])


class TestPatientRows(unittest.TestCase):
    def test_scale_and_repeated_treatment(self):
        from dataclasses import replace
        from tools.pilot_multidisciplinary_day import DAY, patient_rows
        base = schedule()
        for size in (5, 6, 7):
            sessions = [replace(s, patient_id=f"P{i:03}", session_id=f"{i}-{s.session_id}",
                                therapist_id=f"{i}-{s.therapist_id}")
                        for i in range(100) for s in (*base[:size-1], base[-1])]
            rows = patient_rows(reversed(sessions), DAY, {})
            self.assertEqual(len(rows), 100)
            ids = [item["id"] for r in rows for cell in r["treatments"].values() for item in cell]
            self.assertCountEqual(ids, [s.session_id for s in sessions])
            self.assertEqual(sum(r["total"] for r in rows), 100 * size)
            self.assertEqual([x["time"] for x in rows[0]["treatments"]["ΦΘ"]], ["08:30", "16:00"])
            filtered = patient_rows(sessions, DAY, {}, pending={"99-PM"}, pending_only=True)
            self.assertEqual([r["patient_id"] for r in filtered], ["P099"])

    def test_independent_filters_and_context(self):
        from tools.pilot_multidisciplinary_day import DAY, patient_rows
        data = (schedule(), DAY, {"RB": "Αναβολή"})
        rows = patient_rows(*data, names={"A":"ΔΟΚΙΜΗ"}, search="δοκι", changes_only=True)
        self.assertEqual([(r["total"], r["changed"], r["pending"]) for r in rows], [(5, 1, 0)])
        self.assertFalse(patient_rows(*data, treatment="ΦΘ", changes_only=True))
        self.assertFalse(patient_rows(*data, pending_only=True))
        self.assertEqual(len(patient_rows(*data, treatment="Ρομποτικό", changes_only=True)), 1)

    def test_date_and_duplicate_protection(self):
        from datetime import timedelta
        from tools.pilot_multidisciplinary_day import DAY, patient_rows
        self.assertFalse(patient_rows(schedule(), DAY + timedelta(days=1), {}))
        with self.assertRaises(ValueError):
            patient_rows(schedule() * 2, DAY, {})


class TestCommonMaster(unittest.TestCase):
    def test_same_day_and_no_working_fields(self):
        from tools.pilot_multidisciplinary_day import AccessRole, preview_for_role
        common = preview_for_role((), AccessRole.SUPERUSER)["master"]
        self.assertEqual(set(common[0]), {"clinic","room","patient","status","treatments"})
        cells = common[0]["treatments"]
        self.assertEqual(cells["ΦΘ"][0]["time"], "08:30")
        self.assertEqual(cells["Απογευματινό"][0]["time"], "16:00")
        for role in AccessRole:
            result = preview_for_role((), role)
            self.assertEqual(result["master"], common)
            if role in (AccessRole.OBSERVER, AccessRole.ADMINISTRATOR_OBSERVER):
                self.assertEqual(set(result), {"day", "master"})
        with self.assertRaises(PermissionError):
            preview_for_role((), "superuser")

    def test_matrix(self):
        from tools.pilot_multidisciplinary_day import AccessRole as R, preview_for_role
        scopes = {R.PHYSIOTHERAPIST: {"PT","RB","B1","B2","PM"},
                  R.OCCUPATIONAL_THERAPIST: {"OT"}, R.SPEECH_THERAPIST: {"SL"},
                  R.SPECIAL_PE_INSTRUCTOR: {"B3"}, R.PSYCHOLOGIST: {"B4"}}
        for role in R:
            visible = preview_for_role((), role).get("work", [])
            ids = {x["id"] for r in visible for cell in r["treatments"].values() for x in cell}
            allowed = {s.session_id for s in schedule()} if role is R.SUPERUSER else scopes.get(role, set())
            self.assertEqual(ids, allowed)
            for s in schedule():
                action = ((s.session_id, "DEPT", "HERE"),)
                if s.session_id in allowed:
                    self.assertIn(s.session_id, simulate(action, role=role)["affected"])
                else:
                    with self.assertRaises(PermissionError):
                        simulate(action, role=role)

    def test_cross_specialty_and_restore(self):
        from tools.pilot_multidisciplinary_day import AccessRole as R, preview_for_role
        for n in (3, 4):
            with self.assertRaises(PermissionError):
                preview_for_role(CASES[n][1], R.PHYSIOTHERAPIST)
        master = preview_for_role(CASES[4][1], R.SUPERUSER)["master"]
        self.assertFalse(any(master[0]["treatments"].values()))
        self.assertEqual(master[0]["status"], "Διακομισμένος")
        self.assertEqual(preview_for_role(CASES[8][1], R.SUPERUSER)["master"],
                         preview_for_role((), R.OBSERVER)["master"])

    def test_census_and_date(self):
        from datetime import timedelta
        from tools.pilot_multidisciplinary_day import DAY, AccessRole, master_rows
        roster = {"A": ("A", "01", "DEMO A", "παρών"), "B": ("A", "02", "DEMO B", "παρών")}
        rows = master_rows(schedule(), DAY + timedelta(days=1), {}, roster=roster,
                           role=AccessRole.OBSERVER)
        self.assertEqual(len(rows), 2)
        self.assertFalse(any(any(r["treatments"].values()) for r in rows))

    def test_existing_change_visible_without_replaying_edit(self):
        from tools.pilot_multidisciplinary_day import project_case
        case = simulate(CASES[1][1], role=AccessRole.PHYSIOTHERAPIST)
        result = project_case(case, AccessRole.OBSERVER)
        self.assertNotIn("work", result)
        self.assertFalse(result["master"][0]["treatments"]["Ρομποτικό"])
        self.assertEqual(result["master"], project_case(case, AccessRole.SUPERUSER)["master"])


class TestPatientIdentity(unittest.TestCase):
    def test_registry_identity_without_schedule_or_extra_metadata(self):
        from tools.pilot_multidisciplinary_day import DAY, Patient, master_rows
        roster = {pid: ("Α", "01", "DEMO", "παρών") for pid in ("A", "B")}
        registry = {"B": Patient("B", "DEMO", responsible_doctor=" Ιατρός Β ",
                                 hospital_mrn="PRIVATE"),
                    "A": Patient("A", "DEMO", responsible_doctor="  ")}
        for role in AccessRole:
            rows = master_rows([], DAY, {}, roster=roster, role=role, registry=registry)
            self.assertEqual([r["patient"] for r in rows], ["DEMO", "DEMO\n✚ Ιατρός Β"])
            self.assertNotIn("PRIVATE", str(rows))
        registry["A"] = registry["B"]
        with self.assertRaises(ValueError):
            master_rows([], DAY, {}, roster=roster, role=AccessRole.OBSERVER, registry=registry)

    def test_doctor_edit_keeps_same_slots(self):
        from tools.pilot_multidisciplinary_day import DAY, Patient, master_rows
        roster = {pid: ("Α", "01", "DEMO "+pid, "παρών") for pid in ("A", "B")}
        def render(doctor):
            return master_rows(schedule(), DAY, {}, roster=roster, role=AccessRole.OBSERVER,
                               registry={"A": Patient("A", "DEMO A", responsible_doctor=doctor)})
        before, after = render("Ιατρός 1"), render("Ιατρός 2")
        self.assertEqual(before[0]["patient"], "DEMO A\n✚ Ιατρός 1")
        self.assertEqual(after[0]["patient"], "DEMO A\n✚ Ιατρός 2")
        self.assertEqual(before[0]["treatments"], after[0]["treatments"])
        self.assertEqual(before[1], after[1])
        self.assertIsNone(after[1]["treatments"]["Ανακλινόμενο"][0]["therapist"])

    def test_all_scenarios_keep_doctor_line(self):
        from tools.pilot_multidisciplinary_day import preview_for_role
        for _, actions in CASES:
            rows = preview_for_role(actions, AccessRole.SUPERUSER)["master"]
            self.assertEqual(rows[0]["patient"], "DEMO A\n✚ Ιατρός A")
