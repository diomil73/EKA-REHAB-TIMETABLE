"""Regression: dated other-specialty recurrence must not leave MASTER stale."""
from dataclasses import replace
from datetime import date, time

import pytest
from openpyxl import Workbook

from rehab_core.base_schedule import materialize_sessions_for_date
from rehab_core.daily_state import build_daily_session_states
from rehab_core.models import AbsenceKind, BaseScheduleEntry, DailyAbsence, Patient
from rehab_excel.master_daily_projection import (
    MasterDailyProjectionError, build_master_daily_cells,
)
from rehab_excel.master_projection import MasterProjectionRow


def fixture(tmp_path):
    path = tmp_path / "fictional.xlsm"
    wb = Workbook()
    ws = wb.active
    ws.title = "MASTER_SCHEDULE"
    ws["B1"], ws["C1"], ws["K1"] = "Θάλαμος", "Ασθενής", "Κατάσταση"
    wb.save(path)
    wb.close()
    patient = Patient("P1", "FICTIONAL", "A01")
    projection = (MasterProjectionRow(2, 2, "P1", "A01", "FICTIONAL", False, None),)
    pt = BaseScheduleEntry("assignment:fictionalPT1", "P1", "ΦΘ", time(8, 30), "Δε-Τρ", "PT")
    ot = BaseScheduleEntry("assignment:fictionalOT1", "P1", "Εργο", time(9, 15), "Δε-Τρ", "OT")
    return path, patient, projection, pt, ot


def test_native_master_contract_uses_effective_other_specialty_clock(tmp_path):
    path, patient, projection, pt, ot = fixture(tmp_path)
    old_day, changed_day = date(2026, 11, 23), date(2026, 11, 24)
    baseline = (pt, ot)
    effective = (pt, replace(ot, start_time=time(10)))
    def build(day, entries, absences=()):
        sessions = materialize_sessions_for_date(entries, day)
        states = tuple(build_daily_session_states(sessions, absences=absences, target_date=day))
        return {c.column: c for c in build_master_daily_cells(path, service_date=day,
            projection=projection, entries=entries, states=states, patients=(patient,), stable_entries=baseline)}
    old = build(old_day, baseline)
    changed = build(changed_day, effective)
    assert old[8].formula == "=PATIENT_PLANNER!P2"
    assert changed[8].formula is None and changed[8].literal == "10:00\nΔε-Τρ\nOT"
    assert changed[8].effective_recurring and not changed[8].strike
    assert {k: v for k, v in old.items() if k != 8} == {k: v for k, v in changed.items() if k != 8}
    absent = build(changed_day, effective, (DailyAbsence(AbsenceKind.THERAPIST, "OT", changed_day),))
    assert absent[8].literal == changed[8].literal and absent[8].strike
    assert build(old_day, baseline) == old


def test_dated_master_does_not_collapse_multiple_recurring_entries(tmp_path):
    path, patient, projection, pt, ot = fixture(tmp_path)
    other = replace(ot, base_entry_id="assignment:fictionalOT2", day_pattern="Τε")
    with pytest.raises(MasterDailyProjectionError, match="multi-assignment"):
        build_master_daily_cells(path, service_date=date(2026, 11, 24), projection=projection,
            entries=(pt, replace(ot, start_time=time(10)), other), states=(),
            patients=(patient,), stable_entries=(pt, ot, other))
