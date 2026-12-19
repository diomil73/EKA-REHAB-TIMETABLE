from openpyxl import load_workbook
import pytest

from rehab_core.base_schedule import materialize_sessions_for_date
from rehab_excel.reader import read_base_schedule
from rehab_excel.stable_recurring_ids import bind_stable_assignment_ids
from tools.build_fictional_open_day_application_native import create_seed, TODAY, TOMORROW, PT, OT


def test_full_demo_fictional_seed_has_two_dated_specialties_and_no_history(tmp_path):
    seed=tmp_path/"fictional-seed.xlsx"
    create_seed(seed)
    entries=bind_stable_assignment_ids(seed,tuple(read_base_schedule(seed)))
    assert {e.treatment for e in entries}=={"ΦΘ","Εργο"}
    for day in (TODAY,TOMORROW):
        sessions=materialize_sessions_for_date(entries,day)
        assert len(sessions)==2
        assert {s.therapist_id for s in sessions}=={PT,OT}
    wb=load_workbook(seed,read_only=True)
    try:
        assert wb["_DIOMIL_SYNTHETIC_PROVENANCE"]["B1"].value=="NO_CLINICAL_SOURCE"
        assert not {"DAILY_INPUT_APPLIED","DAILY_INPUT_DRAFTS","DAILY_CHANGE_LEDGER","DAILY_INPUT_JOURNAL"}.intersection(wb.sheetnames)
    finally:
        wb.close()
    before=seed.read_bytes()
    with pytest.raises(RuntimeError,match="seed_already_exists"):
        create_seed(seed)
    assert seed.read_bytes()==before
