from dataclasses import replace
from datetime import date, time

import pytest
from pathlib import Path

from openpyxl import Workbook

from rehab_core.daily_state import DailySessionState, DailySessionStatus
from rehab_core.models import BaseScheduleEntry, Patient, PatientType
from rehab_excel.master_daily_overlay import build_master_daily_overlay_plan
from rehab_excel.master_projection import MasterProjectionRow
from rehab_excel.writeback import WriteIntent


DAY = date(2026, 10, 19)


def _book(tmp_path: Path) -> Path:
    path = tmp_path / "daily_master.xlsm"
    wb = Workbook()
    ws = wb.active
    ws.title = "MASTER_SCHEDULE"
    ws.append([
        "Μολυσματικός",
        "Θάλαμος",
        "Ασθενής",
        "ΦΘ",
        "Ρομποτικό",
        "Πισίνα",
        "Ανακλ/μενο",
        "Εργο",
        "Λογο",
        "ΕΦΑ",
        "ΨΥΧΟΛΟΓΟΙ",
        "ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ",
        "Κατάσταση",
    ])
    wb.save(path)
    wb.close()
    return path


def _replacement_state() -> DailySessionState:
    return DailySessionState(
        session_id="base-1@2026-10-19",
        patient_id="P1",
        session_date=DAY,
        status=DailySessionStatus.REPLACED,
        original_therapist_id="Σκαρώνης",
        original_time=time(9, 15),
        effective_therapist_id="Μηλιδάκης",
        effective_time=time(10, 45),
        replacement_id="R1",
    )


def _cancelled_state(reason: str = "Διακομιστήριο") -> DailySessionState:
    return DailySessionState(
        session_id="base-1@2026-10-19",
        patient_id="P1",
        session_date=DAY,
        status=DailySessionStatus.CANCELLED,
        original_therapist_id="Σκαρώνης",
        original_time=time(9, 15),
        effective_therapist_id=None,
        effective_time=None,
        cancellation_id="C1",
        reason=reason,
    )


def _patient() -> Patient:
    return Patient(
        "P1",
        "ΜΕΝΤΗΣ",
        room="A01",
        infectious=True,
        patient_type=PatientType.INPATIENT,
    )


def _entry() -> BaseScheduleEntry:
    return BaseScheduleEntry(
        base_entry_id="base-1",
        patient_id="P1",
        treatment="ΦΘ",
        start_time=time(9, 15),
        day_pattern="Δε-Τε-Πα",
        therapist_id="Σκαρώνης",
    )


def _projection():
    return (
        MasterProjectionRow(7, 2, "P1", "A01", "ΜΕΝΤΗΣ", True, "παρών"),
    )


def test_replacement_overlays_master_with_effective_time_and_provider(tmp_path, monkeypatch):
    path = _book(tmp_path)
    monkeypatch.setattr(
        "rehab_excel.master_daily_overlay.build_master_projection",
        lambda *_args, **_kwargs: _projection(),
    )
    result = build_master_daily_overlay_plan(
        path, base_entries=[_entry()], states=[_replacement_state()], patients=[_patient()]
    )
    assert len(result.write_plan.patches) == 1
    patch = result.write_plan.patches[0]
    assert patch.cell == "D7"
    assert patch.value == "10:45\nΔε-Τε-Πα\nΜηλιδάκης"
    assert result.bindings[0].master_cell == "D7"


def test_cancelled_session_keeps_recurring_text_and_marks_red_strike(tmp_path, monkeypatch):
    path = _book(tmp_path)
    monkeypatch.setattr(
        "rehab_excel.master_daily_overlay.build_master_projection",
        lambda *_args, **_kwargs: _projection(),
    )
    result = build_master_daily_overlay_plan(
        path, base_entries=[_entry()], states=[_cancelled_state()], patients=[_patient()]
    )
    by_cell = {patch.cell: patch for patch in result.write_plan.patches}
    treatment = by_cell["D7"]
    assert treatment.intent == WriteIntent.PRESENTATION
    assert treatment.value is None
    assert treatment.strike_through is True
    assert treatment.source_tag == "master_daily_non_active_overlay"
    assert by_cell["M7"].value == "Διακομιστήριο"
    assert by_cell["M7"].source_tag == "master_daily_patient_status_overlay"


def test_patient_absence_uses_status_reason_and_strikes_treatment(tmp_path, monkeypatch):
    path = _book(tmp_path)
    monkeypatch.setattr(
        "rehab_excel.master_daily_overlay.build_master_projection",
        lambda *_args, **_kwargs: _projection(),
    )
    state = DailySessionState(
        session_id="base-1@2026-10-19",
        patient_id="P1",
        session_date=DAY,
        status=DailySessionStatus.PATIENT_ABSENT,
        original_therapist_id="Σκαρώνης",
        original_time=time(9, 15),
        effective_therapist_id=None,
        effective_time=None,
        reason="Απουσία",
    )
    result = build_master_daily_overlay_plan(
        path, base_entries=[_entry()], states=[state], patients=[_patient()]
    )
    by_cell = {patch.cell: patch for patch in result.write_plan.patches}
    assert by_cell["D7"].intent == WriteIntent.PRESENTATION
    assert by_cell["D7"].strike_through is True
    assert by_cell["M7"].value == "Απουσία"


def test_patient_status_stays_base_when_another_session_is_active(tmp_path, monkeypatch):
    path = _book(tmp_path)
    monkeypatch.setattr(
        "rehab_excel.master_daily_overlay.build_master_projection",
        lambda *_args, **_kwargs: _projection(),
    )
    second_entry = BaseScheduleEntry(
        base_entry_id="base-2", patient_id="P1", treatment="Εργο",
        start_time=time(10, 0), day_pattern="Δε-Τε-Πα", therapist_id="Άλλος",
    )
    active = DailySessionState(
        session_id="base-2@2026-10-19", patient_id="P1", session_date=DAY,
        status=DailySessionStatus.ACTIVE, original_therapist_id="Άλλος",
        original_time=time(10, 0), effective_therapist_id="Άλλος", effective_time=time(10, 0),
    )
    result = build_master_daily_overlay_plan(
        path,
        base_entries=[_entry(), second_entry],
        states=[_cancelled_state(), active],
        patients=[_patient()],
    )
    assert "M7" not in {patch.cell for patch in result.write_plan.patches}
    assert any(
        patch.cell == "D7" and patch.intent == WriteIntent.PRESENTATION and patch.strike_through
        for patch in result.write_plan.patches
    )


def test_precomputed_projection_avoids_second_master_read(tmp_path, monkeypatch):
    path = _book(tmp_path)
    projection = (MasterProjectionRow(7, 2, "P1", "A01", "ΜΕΝΤΗΣ", False, "παρών"),)
    monkeypatch.setattr(
        "rehab_excel.master_daily_overlay.build_master_projection",
        lambda *_args, **_kwargs: (_ for _ in ()).throw(AssertionError("unexpected rebuild")),
    )
    result = build_master_daily_overlay_plan(
        path,
        base_entries=[_entry()],
        states=[_replacement_state()],
        patients=[_patient()],
        master_projection_rows=projection,
    )
    assert result.write_plan.patches[0].cell == "D7"


def test_outpatient_replacement_does_not_write_inpatient_master(tmp_path, monkeypatch):
    path = _book(tmp_path)
    patient = Patient("P1", "ΕΞΩΤΕΡΙΚΟΣ", patient_type=PatientType.OUTPATIENT)
    monkeypatch.setattr(
        "rehab_excel.master_daily_overlay.build_master_projection",
        lambda *_args, **_kwargs: (),
    )
    result = build_master_daily_overlay_plan(
        path, base_entries=[_entry()], states=[_replacement_state()], patients=[patient]
    )
    assert result.write_plan.patches == ()
    assert result.bindings == ()

def _same_treatment_second_session():
    return BaseScheduleEntry(
        base_entry_id="base-2",
        patient_id="P1",
        treatment="ΦΘ",
        start_time=time(11, 0),
        day_pattern="Δε-Τε-Πα",
        therapist_id="Άλλος",
    )


def _active_second_session():
    return DailySessionState(
        session_id="base-2@2026-10-19",
        patient_id="P1",
        session_date=DAY,
        status=DailySessionStatus.ACTIVE,
        original_therapist_id="Άλλος",
        original_time=time(11, 0),
        effective_therapist_id="Άλλος",
        effective_time=time(11, 0),
    )


def test_cancelled_and_active_same_treatment_cell_do_not_strike_active_session(tmp_path):
    path = _book(tmp_path)
    initial = path.read_bytes()
    with pytest.raises(
        Exception, match="Multiple daily sessions target one MASTER treatment cell"
    ):
        build_master_daily_overlay_plan(
            path,
            base_entries=[_entry(), _same_treatment_second_session()],
            states=[_cancelled_state(), _active_second_session()],
            patients=[_patient()],
            master_projection_rows=_projection(),
        )
    assert path.read_bytes() == initial


def test_replaced_and_cancelled_same_treatment_cell_cannot_overwrite_each_other(tmp_path):
    path = _book(tmp_path)
    cancelled_second = replace(
        _cancelled_state(), session_id="base-2@2026-10-19",
        original_time=time(11, 0), original_therapist_id="Άλλος",
        cancellation_id="C2",
    )
    with pytest.raises(
        Exception, match="Multiple daily sessions target one MASTER treatment cell"
    ):
        build_master_daily_overlay_plan(
            path,
            base_entries=[_entry(), _same_treatment_second_session()],
            states=[_replacement_state(), cancelled_second],
            patients=[_patient()],
            master_projection_rows=_projection(),
        )


def test_two_active_same_treatment_sessions_need_no_daily_overlay(tmp_path):
    path = _book(tmp_path)
    active_first = replace(
        _replacement_state(),
        status=DailySessionStatus.ACTIVE,
        effective_therapist_id="Σκαρώνης",
        effective_time=time(9, 15),
        replacement_id=None,
    )
    result = build_master_daily_overlay_plan(
        path,
        base_entries=[_entry(), _same_treatment_second_session()],
        states=[active_first, _active_second_session()],
        patients=[_patient()],
        master_projection_rows=_projection(),
    )
    assert result.write_plan.patches == ()
    assert result.bindings == ()


def test_mixed_service_dates_fail_before_any_workbook_write(tmp_path):
    path = _book(tmp_path)
    other = replace(
        _active_second_session(),
        session_date=date(2026, 10, 20),
        session_id="base-2@2026-10-20",
    )
    before = path.read_bytes()
    with pytest.raises(Exception, match="mixes service dates"):
        build_master_daily_overlay_plan(
            path,
            base_entries=[_entry(), _same_treatment_second_session()],
            states=[_cancelled_state(), other],
            patients=[_patient()],
            master_projection_rows=_projection(),
        )
    assert path.read_bytes() == before


def test_daily_session_cannot_use_other_patients_master_treatment_entry(tmp_path):
    path = _book(tmp_path)
    wrong = replace(_entry(), patient_id="OTHER_PATIENT")
    before = path.read_bytes()
    with pytest.raises(Exception, match="patient does not match"):
        build_master_daily_overlay_plan(
            path,
            base_entries=[wrong],
            states=[_replacement_state()],
            patients=[_patient()],
            master_projection_rows=_projection(),
        )
    assert path.read_bytes() == before


@pytest.mark.parametrize(
    "duplicate",
    ["base", "patient", "session"],
)
def test_duplicate_source_identifiers_cannot_silently_replace_authoritative_facts(
    tmp_path, duplicate,
):
    path = _book(tmp_path)
    entries = [_entry()]
    patients = [_patient()]
    states = [_replacement_state()]
    if duplicate == "base":
        entries.append(replace(_entry(), treatment="Εργο"))
    elif duplicate == "patient":
        patients.append(replace(_patient(), display_name="WRONG SECOND NAME"))
    else:
        states.append(_cancelled_state())
    before = path.read_bytes()
    with pytest.raises(Exception, match="Duplicate"):
        build_master_daily_overlay_plan(
            path,
            base_entries=entries, states=states, patients=patients,
            master_projection_rows=_projection(),
        )
    assert path.read_bytes() == before


def test_full_master_daily_contract_returns_original_formula_on_active_or_pending(tmp_path):
    from rehab_excel.master_daily_projection import build_master_daily_cells

    path = _book(tmp_path)
    replacement = _replacement_state()
    common = dict(service_date=DAY, projection=_projection(), entries=(_entry(),),
                  patients=(_patient(),))
    covered = {c.address: c for c in build_master_daily_cells(path, states=(replacement,), **common)}
    pending_state = replace(replacement, status=DailySessionStatus.THERAPIST_ABSENT,
                            effective_time=None, effective_therapist_id=None, replacement_id=None)
    pending = {c.address: c for c in build_master_daily_cells(path, states=(pending_state,), **common)}
    active = {c.address: c for c in build_master_daily_cells(
        path, states=(replace(replacement, status=DailySessionStatus.ACTIVE,
                              effective_time=replacement.original_time,
                              effective_therapist_id=replacement.original_therapist_id,
                              replacement_id=None),), **common)}
    assert covered["D7"].literal == "10:45\nΔε-Τε-Πα\nΜηλιδάκης"
    assert covered["D7"].formula is None
    assert pending["D7"].formula == "=PATIENT_PLANNER!F2" and pending["D7"].strike
    assert pending["M7"].literal
    assert active["D7"].formula == "=PATIENT_PLANNER!F2" and not active["D7"].strike
    assert active["M7"].formula == "=PATIENT_PLANNER!E2"
    assert set(covered) == set(pending) == set(active) == {"D7","E7","F7","G7","H7","I7","J7","M7"}


def test_active_psychology_commitment_retained_during_other_specialty_overlay(tmp_path):
    from rehab_excel.master_daily_projection import build_master_daily_cells
    path = _book(tmp_path)
    psych_entry = BaseScheduleEntry("psych", "P1", "Ψυχ", time(11, 30), "Δε", "PSYCHOLOGIST")
    psych_state = DailySessionState(
        session_id="psych@2026-10-19", patient_id="P1", session_date=DAY,
        status=DailySessionStatus.ACTIVE, original_therapist_id="PSYCHOLOGIST",
        original_time=time(11, 30), effective_therapist_id="PSYCHOLOGIST",
        effective_time=time(11, 30),
    )
    cells = {c.address:c for c in build_master_daily_cells(
        path, service_date=DAY, projection=_projection(), entries=(_entry(), psych_entry),
        states=(_cancelled_state(), psych_state), patients=(_patient(),),
    )}
    assert cells["D7"].strike
    assert cells["M7"].formula == "=PATIENT_PLANNER!E2"
    assert "K7" not in cells  # psychology stays with its own canonical renderer
