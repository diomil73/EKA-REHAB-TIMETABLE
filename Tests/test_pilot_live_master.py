import unittest
from dataclasses import replace
from tools.pilot_live_master import project, matrices, cover
try:
    from Tests import test_day_cover_withdraw_pilot as source
except ModuleNotFoundError:
    import test_day_cover_withdraw_pilot as source


class TestLiveMaster(unittest.TestCase):
    setUp = source.TestWithdraw.setUp

    def view(self, n=0, request=None):
        return project(self.path, self.facts, source.BASE + source.STEPS[:n], request)

    def test_cover_lifecycle(self):
        for i, times in enumerate([("08:30","10:45"), ("",""), ("","11:30"), ("10:00","11:30"),
                                   ("10:00",""), ("10:00",""), ("10:00","12:15"), ("08:30","10:45")]):
            grid, master = self.view(i)
            public, work = matrices(grid, master)
            self.assertEqual([r[2].split("\n")[0] for r in public[1:]], list(times))
            self.assertEqual([r[6].split("\n")[0] for r in public[1:]], ["09:15","10:00"])
            self.assertEqual(sum(r[2].endswith(cover.COVER) for r in public[1:]), grid.route_labels)
            self.assertEqual(sum(len(r[-1].splitlines()) for r in work if r[-1] != "Εκκρεμή"), times.count(""))
            self.assertNotIn("ΕΚΚΡΕΜΕΙ", str(public))
            if i:
                self.assertEqual(matrices(*self.view(i-1, source.release.STEPS[i-1])), (public, work))

    def test_transfer_and_restore(self):
        _, rows = self.view(request="TRANSFER|B2|DAY")
        self.assertEqual(rows[0]["status"], "Διακομισμένος")
        self.assertFalse(any(rows[0]["treatments"].values()))
        self.assertEqual(rows[1], self.view()[1][1])
        log = source.BASE + (source.event(1,"TRANSFER|B2|DAY",321),)
        self.assertEqual(project(self.path,self.facts,log,"RESTORE|B2|LAST")[1], self.view()[1])

    def test_move_and_medical_interval(self):
        _, rows = self.view(request="MOVE|B5|11:30")
        self.assertEqual(rows[1]["treatments"]["ΦΘ"][0]["time"], "11:30")
        _, rows = self.view(request="MEDICAL|B2|08:45-09:00")
        self.assertFalse(rows[0]["treatments"]["ΦΘ"])
        self.assertTrue(rows[0]["treatments"]["Εργο"])

    def test_navigation_and_date_guard(self):
        _, tomorrow = self.view(3,"TOMORROW")
        self.assertFalse(any(any(r["treatments"].values()) for r in tomorrow))
        log = source.BASE + source.STEPS[:3] + (source.event(2,"TOMORROW",333),)
        self.assertEqual(project(self.path,self.facts,log,"TODAY")[1],self.view(3)[1])
        with self.assertRaises((ValueError,RuntimeError)):
            self.view(3,"COVER|B2|11:30")

    def test_identity(self):
        people = tuple(replace(p, responsible_doctor="Doctor "+p.patient_id) for p in self.facts[0])
        self.facts = (people, *self.facts[1:])
        self.assertTrue(self.view()[1][0]["patient"].endswith("\n✚ Doctor P1"))

    def test_operator_session(self):
        from tools.start_fictional_live_master import advance
        rows = source.BASE
        for cmd in source.release.STEPS:
            rows, grid, master = advance(self.path, self.facts, rows, cmd)
        self.assertEqual(self.view()[1], master)
        rows, _, _ = advance(self.path,self.facts,rows,"THU")
        with self.assertRaises(ValueError):
            advance(self.path,self.facts,rows,"WINDOW|B1|09:00-10:30")
