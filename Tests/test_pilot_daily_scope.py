from datetime import date, timedelta
import unittest

from tools.pilot_daily_scope import check_daily_edit, check_pilot_request
from tools.pilot_day_check import ACTIONS, DATES
from tools.pilot_multidisciplinary_day import AccessRole, DAY, simulate


class DailyScope(unittest.TestCase):
    def test_friday_is_not_bookable_on_monday(self):
        monday = date(2026, 11, 23)
        friday = date(2026, 11, 27)
        for offset in range(7):
            today = monday + timedelta(days=offset)
            if offset in (3, 4):
                check_daily_edit(today, friday)
            else:
                with self.assertRaises(ValueError):
                    check_daily_edit(today, friday)

    def test_no_weekend_roll_forward(self):
        friday = date(2026, 11, 27)
        for offset in (1, 3):
            with self.assertRaises(ValueError):
                check_daily_edit(friday, friday + timedelta(days=offset))
        check_daily_edit(date(2026, 11, 29), date(2026, 11, 30))

    def test_clock_is_not_a_view_selection(self):
        def event(i, cmd):
            return (DATES[i].isoformat(), cmd, "fixture", "0")
        future = (event(0, "TODAY"), event(4, "FRI"))
        for cmd in (*ACTIONS, "REFRESH"):
            check_pilot_request(future, cmd, DATES, ACTIONS)
        for cmd in ("MOVE|B5|11:30", "WINDOW|B1|11:15-12:40", "MEDICAL|B5|DAY",
                    "COVER|B5|12:15", "UNDO|10000000", "OPTIONS|B5", "WITHDRAW|D6"):
            with self.assertRaises(ValueError):
                check_pilot_request(future, cmd, DATES, ACTIONS)
        moved = future + (event(1, "ASOF24"), event(2, "TOMORROW"))
        check_pilot_request(moved, "AWAY|B1", DATES, ACTIONS)
        with self.assertRaises(ValueError):
            check_pilot_request(moved + (event(0, "WED"),), "BACK|B1", DATES, ACTIONS)

    def test_r06_today_and_tomorrow(self):
        for delta in (-1, 0, 1, 2):
            def request():
                return simulate([("PT", "MEDICAL", "10:00")], role=AccessRole.SUPERUSER,
                                today=DAY - timedelta(days=delta))
            if delta in (0, 1):
                self.assertEqual(set(request()["affected"]), {"RB"})
            else:
                with self.assertRaises(ValueError):
                    request()

    def test_custom_times_and_boundary(self):
        for sid, target, expected in (("SL","10:45",{"SL"}), ("OT","10:37-10:45",{"RB"}),
                                      ("PT","10:37-11:13",{"RB","SL"}),
                                      ("PT","15:52-16:23",{"PM"}), ("PM","16:00",{"PM"})):
            result = simulate([(sid,"MEDICAL",target)], role=AccessRole.SUPERUSER)
            self.assertEqual(set(result["affected"]), expected)

    def test_invalid_or_empty_period(self):
        for value in ("12:00-11:30", "14:00-14:00", "25:00-25:10", "13:23-13:25"):
            with self.assertRaises(ValueError):
                simulate([("PT","MEDICAL",value)], role=AccessRole.SUPERUSER)
