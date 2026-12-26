"""Portable R07 projection, roster, checkpoint and toolbar checks."""
from pathlib import Path
import tempfile
import unittest
from tools import pilot_large_day as large
from tools.start_fictional_live_master import advance, project, matrices, accepted, checkpoint


class LargeTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / large.SEED
        self.evidence,self.raw,self.facts,_,_,self.base = large.bind(self.path.parent)
        self.rows = self.base

    def step(self, cmd):
        self.rows, grid, master = advance(self.path,self.facts,self.rows,cmd)
        return grid, master

    def test_scale_and_week(self):
        for cmd, count in (("TODAY",600),("TOMORROW",500),("WED",500),("THU",600),("FRI",500)):
            grid, master = self.step(cmd)
            self.assertEqual(len(master),100)
            self.assertEqual(grid.count,100)
            self.assertEqual(sum(bool(c.value) for c in grid.cells),100)
            self.assertEqual(sum(len(v) for row in master for v in row["treatments"].values()),count)
            self.assertTrue(all("✚ Ιατρός" in r["patient"] for r in master))
        with self.assertRaises(ValueError):
            self.step("WINDOW|B1|08:30-11:30")
        self.evidence.unchanged()

    def test_two_covers(self):
        initial = project(self.path,self.facts,self.base)
        for cmd, counts in zip(accepted.STEPS,[(2,0),(1,1),(0,2),(1,1),(1,1),(0,2),(0,0)],strict=True):
            grid,master = self.step(cmd)
            self.assertEqual((grid.pending_count,grid.route_labels),counts)
            self.assertEqual(master[2:],initial[1][2:])
            for r, old in zip(master[:2],initial[1][:2]):
                for k,v in old["treatments"].items():
                    if k != "ΦΘ":
                        self.assertEqual(r["treatments"][k],v)
            if cmd == "COVER|B5|12:15":
                data, daily = matrices(grid,master)
                self.assertIn("Ασθενής 002",daily[4][1])
                self.assertIn("12:15",daily[4][1])
                self.assertIn("12:15",data[2][2])
                self.assertEqual(daily[9][3],"Αναπλήρωση")
        self.assertEqual(master,initial[1])

    def test_lower_block(self):
        grid, _ = self.step("WINDOW|B11|08:30-09:15")
        self.assertEqual(grid.pending_count,1)
        grid, _ = self.step("COVER|B12|08:30")
        daily = matrices(grid,_)[1]
        self.assertIn("→",daily[11][1])
        self.assertIn("ΑΝΑΠΛ.",daily[1][3])
        self.assertNotIn("→",daily[1][1])
        self.assertEqual(self.step("WITHDRAW|D2")[0].pending_count,1)
        self.assertEqual(self.step("CLEAR|B11|DAY")[0].pending_count,0)

    def test_toolbar(self):
        step = large.toolbar_transition
        self.assertEqual(step(None,"D10"),("COVER",None))
        self.assertEqual(step("COVER","B12"),(None,"COVER"))
        self.assertEqual(step("COVER","B11"),(None,None))
        self.assertEqual(step("CLEAR","B11"),(None,"CLEAR"))
        self.assertEqual(step("CLEAR","K9"),(None,"CANCEL"))
        self.assertEqual(step(None,"B2"),(None,None))
        self.assertEqual(step(None,"F9"),(None,"TOMORROW"))

    def test_isolation(self):
        self.assertEqual(checkpoint.prefix(self.path),"EKA_R07_")
        self.path.write_bytes(b"changed")
        with self.assertRaises(RuntimeError):
            large.bind(self.path.parent)

    def test_master_initial_position_and_return(self):
        from tools.start_fictional_live_master import position_master
        from unittest.mock import MagicMock

        class Window:
            def __init__(self, fit):
                self.fit = fit

            @property
            def Zoom(self):
                return self.current

            @Zoom.setter
            def Zoom(self, value):
                self.current = self.fit if value is True else value

        for fit, expected in ((55,65),(73,73),(110,85)):
            sheet, window = MagicMock(), Window(fit)
            position_master(window, sheet, fit=True)
            self.assertEqual((window.Zoom,window.SplitColumn,window.SplitRow),(expected,2,2))
            self.assertTrue(window.FreezePanes)
            self.assertEqual((window.ScrollColumn,window.ScrollRow),(3,3))
            window.ScrollColumn,window.ScrollRow,window.Zoom = 5,66,92
            position_master(window,sheet)
            self.assertEqual((window.ScrollColumn,window.ScrollRow,window.Zoom),(3,66,92))
