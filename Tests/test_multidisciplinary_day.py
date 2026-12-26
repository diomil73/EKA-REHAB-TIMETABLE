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
