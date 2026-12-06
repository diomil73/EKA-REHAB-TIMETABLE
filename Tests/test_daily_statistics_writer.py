from __future__ import annotations

from datetime import date
import inspect

from rehab_core.daily_statistics import DailyTreatmentStatistics
from rehab_excel.daily_statistics_writer import (
    REPORT_TITLE,
    build_daily_statistics_rows,
    clear_existing_daily_statistics_report,
)


def test_daily_statistics_rows_surface_suspension_and_finalization():
    statistics = DailyTreatmentStatistics(
        scheduled_sessions=12,
        performed_sessions=8,
        replaced_sessions=2,
        patient_absent_sessions=1,
        cancelled_sessions=3,
        department_postponed_sessions=1,
        patient_no_show_sessions=1,
        treatment_suspended_sessions=1,
        unresolved_sessions=0,
    )

    rows = build_daily_statistics_rows(date(2026, 10, 19), statistics)
    values = {row.key: row.value for row in rows}

    assert values["date"] == "19/10/2026"
    assert values["scheduled"] == 12
    assert values["performed"] == 8
    assert values["replaced"] == 2
    assert values["treatment_suspended"] == 1
    assert values["unresolved"] == 0
    assert values["finalized"] == "ΝΑΙ"


def test_daily_statistics_clear_requires_owned_report_title_and_is_bounded_to_columns_a_to_c():
    source = inspect.getsource(clear_existing_daily_statistics_report)
    assert 'ws.Range("A1").Value' in source
    assert "if title != REPORT_TITLE" in source
    assert 'ws.Range("A:C").Find(' in source
    assert 'ws.Range("A1:C" + str(last_row)).Clear()' in source
    assert 'ws.Cells.Clear()' not in source


def test_daily_statistics_report_title_is_the_ownership_marker():
    assert REPORT_TITLE == "ΗΜΕΡΗΣΙΑ ΣΤΑΤΙΣΤΙΚΑ ΘΕΡΑΠΕΙΩΝ"


def test_standalone_statistics_writer_uses_shared_bounded_clear_helper():
    from rehab_excel import daily_statistics_writer

    source = inspect.getsource(daily_statistics_writer.write_daily_statistics)
    assert "clear_existing_daily_statistics_report(ws)" in source
    assert "ws.Cells.Clear()" not in source
