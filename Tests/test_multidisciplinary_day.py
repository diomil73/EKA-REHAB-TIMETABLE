import unittest
from tools.pilot_multidisciplinary_day import CASES, simulate, schedule


class TestDayPreview(unittest.TestCase):
    def test_scopes_and_totals(self):
        expected = ("", "RB", "PT RB", "OT RB", "PT OT RB SL PM", "PM", "OT SL", "SL", "")
        self.assertEqual(len(expected), len(CASES))
        for (_, actions), ids in zip(CASES, expected):
            with self.subTest(actions=actions):
                result = simulate(actions)
                self.assertEqual(set(result["affected"]), set(ids.split()))
                counts = result["counts"]
                self.assertEqual(len(counts), 8)
                for kind, row in counts.items():
                    slots = [s.session_id for s in schedule() if s.treatment == kind]
                    self.assertEqual(row["planned"], len(slots))
                    self.assertEqual(row["affected"], len(set(slots) & set(ids.split())))

    def test_undo_preserves_other_reason(self):
        result = simulate(CASES[7][1])
        self.assertEqual(result["affected"], {"SL": "Δεν προσήλθε"})
        self.assertEqual(result["history"][-1], ("RESTORE", ["OT"]))
        self.assertEqual(len(simulate(CASES[8][1])["history"]), 2)

    def test_overlapping_changes_are_rejected(self):
        with self.assertRaises(ValueError):
            simulate(CASES[1][1] + CASES[4][1])
        self.assertFalse(simulate(())["affected"])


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
