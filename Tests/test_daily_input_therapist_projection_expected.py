"""Synthetic expected-grid builder tests using fictional schedule identities."""
from datetime import date, time

import pytest
from openpyxl import Workbook

from rehab_core.base_schedule import materialize_sessions_for_date
from rehab_core.daily_state import build_daily_session_states
from rehab_core.models import (
    AbsenceKind, BaseScheduleEntry, DailyAbsence, Patient,
    ReplacementAssignment, ReplacementProviderKind, Student,
)
from rehab_excel.daily_input_therapist_projection_expected import (
    TherapistDailyExpectedGridError,
    build_therapist_daily_expected_grid,
)
from rehab_excel.layout_contract import THERAPIST_DAILY_BLOCKS, THERAPIST_DAILY_TIMES


SERVICE_DATE = date(2026, 11, 23)  # Monday


def _headers():
    return tuple(f"THERAPIST {i}" for i in range(1, 10)) + tuple(
        f"THERAPIST {i}" for i in range(10, 19)
    )


def _workbook(path, headers=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "THERAPIST_DAILY"
    headers = _headers() if headers is None else headers
    index = 0
    for header_row, first, last in THERAPIST_DAILY_BLOCKS:
        for col in range(2, 11):
            ws.cell(header_row, col).value = headers[index]
            index += 1
        for row, slot in zip(range(first, last + 1), THERAPIST_DAILY_TIMES, strict=True):
            ws.cell(row, 1).value = slot
    wb.save(path)
    wb.close()
    return headers


def _base_entries():
    return (
        BaseScheduleEntry("assignment:00000001", "P1", "ΦΘ", time(8, 30), "Δε", "THERAPIST 1"),
        BaseScheduleEntry("assignment:00000002", "P2", "ΦΘ", time(8, 30), "Δε", "THERAPIST 1"),
        BaseScheduleEntry("assignment:00000003", "P3", "Ρομποτικό", time(9, 15), "Δε", "THERAPIST 2", True),
    )


def _patients(*, duplicate=False):
    return (
        Patient("P1", "ALPHA"),
        Patient("P2", "ALPHA" if duplicate else "BETA"),
        Patient("P3", "GAMMA"),
    )


def _grid(path, *, entries=None, patients=None, states=None, sessions=None, headers=None, students=()):
    entries = _base_entries() if entries is None else entries
    patients = _patients() if patients is None else patients
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE)) if sessions is None else sessions
    states = tuple(build_daily_session_states(
        sessions,
        absences=(DailyAbsence(
            AbsenceKind.PATIENT, "P1", SERVICE_DATE, reason="fictional absence",
        ),),
        target_date=SERVICE_DATE,
    )) if states is None else states
    headers = _workbook(path) if headers is None else headers
    return build_therapist_daily_expected_grid(
        path,
        service_date=SERVICE_DATE,
        expected_provider_headers=headers,
        base_entries=tuple(entries),
        sessions=tuple(sessions),
        states=tuple(states),
        patients=tuple(patients),
        students=tuple(students),
    )


def test_expected_grid_covers_all_126_cells_and_exact_active_assignment_ids(tmp_path):
    path = tmp_path / "expected-grid.xlsm"
    _workbook(path)
    result = _grid(path)
    cells = {item.cell: item.value for item in result.cells}

    assert len(result.cells) == 126
    assert result.occupied_cells == 2
    assert cells["B2"] == "ALPHA [Δε]\nBETA [Δε]"
    assert cells["C3"] == "GAMMA"
    assert {item.assignment_id for item in result.expected_assignments} == {
        "assignment:00000002", "assignment:00000003",
    }
    assert {item.patient_id for item in result.expected_assignments} == {"P2", "P3"}


def test_expected_grid_uses_effective_therapist_replacement_destination(tmp_path):
    path = tmp_path / "replacement-grid.xlsm"
    headers = _workbook(path)
    entries = _base_entries()
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE))
    replacement = ReplacementAssignment(
        replacement_id="replacement:00000001",
        target_session_id=sessions[0].session_id,
        patient_id="P1",
        original_therapist_id="THERAPIST 1",
        replacement_therapist_id="THERAPIST 2",
        replacement_date=SERVICE_DATE,
        replacement_time=time(10, 0),
        reason="fictional replacement",
        replacement_provider_kind=ReplacementProviderKind.THERAPIST,
    )
    states = tuple(build_daily_session_states(
        sessions, replacements=(replacement,), target_date=SERVICE_DATE,
    ))
    result = _grid(
        path, entries=entries, patients=_patients(), sessions=sessions,
        states=states, headers=headers,
    )
    cells = {item.cell: item.value for item in result.cells}

    assert "→ THERAPIST 2 10:00" in cells["B2"]
    assert cells["C4"] == "ALPHA [Δε 23/11]"
    assignments = {item.assignment_id: item for item in result.expected_assignments}
    assert assignments["assignment:00000001"].provider == "THERAPIST 2"
    assert assignments["assignment:00000001"].start_time == time(10, 0)


def test_expected_grid_rejects_ambiguous_duplicate_patient_display_names(tmp_path):
    path = tmp_path / "ambiguous-grid.xlsm"
    _workbook(path)
    with pytest.raises(TherapistDailyExpectedGridError):
        _grid(path, patients=_patients(duplicate=True))


def test_expected_grid_rejects_unstable_recurring_identity(tmp_path):
    path = tmp_path / "unstable-grid.xlsm"
    headers = _workbook(path)
    entries = (
        BaseScheduleEntry("planner:2:ΦΘ", "P1", "ΦΘ", time(8, 30), "Δε", "THERAPIST 1"),
    )
    patients = (Patient("P1", "ALPHA"),)
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE))
    states = tuple(build_daily_session_states(
        sessions,
        absences=(DailyAbsence(AbsenceKind.PATIENT, "P1", SERVICE_DATE),),
        target_date=SERVICE_DATE,
    ))
    with pytest.raises(TherapistDailyExpectedGridError):
        _grid(path, entries=entries, patients=patients, sessions=sessions,
              states=states, headers=headers)


def test_expected_grid_rejects_provider_roster_drift(tmp_path):
    path = tmp_path / "header-drift.xlsm"
    headers = list(_workbook(path))
    headers[0] = "WRONG PROVIDER"
    with pytest.raises(TherapistDailyExpectedGridError):
        _grid(path, headers=tuple(headers))


def test_expected_grid_handles_student_replacement_with_canonical_student_id(tmp_path):
    path = tmp_path / "student-grid.xlsm"
    headers = list(_headers())
    headers[-1] = "STUDENT A"
    _workbook(path, tuple(headers))
    entries = _base_entries()
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE))
    student = Student(
        "S001", "STUDENT A", date(2026, 1, 1), date(2027, 1, 1),
    )
    replacement = ReplacementAssignment(
        replacement_id="replacement:student:0001",
        target_session_id=sessions[0].session_id,
        patient_id="P1",
        original_therapist_id="THERAPIST 1",
        replacement_therapist_id="S001",
        replacement_date=SERVICE_DATE,
        replacement_time=time(10, 0),
        reason="fictional student cover",
        replacement_provider_kind=ReplacementProviderKind.STUDENT,
    )
    states = tuple(build_daily_session_states(
        sessions, replacements=(replacement,), target_date=SERVICE_DATE,
    ))
    result = _grid(
        path, entries=entries, patients=_patients(), sessions=sessions,
        states=states, headers=tuple(headers), students=(student,),
    )
    cells = {item.cell: item.value for item in result.cells}
    assert cells["J14"] == "ALPHA [Δε 23/11]"
    assert "→ STUDENT A 10:00" in cells["B2"]
    assert {item.assignment_id for item in result.expected_assignments} == {
        "assignment:00000002", "assignment:00000003",
    }

 
 
def test_expected_grid_rejects_student_and_therapist_id_collision(tmp_path):
    path = tmp_path / "student-id-collision.xlsm"
    headers = _workbook(path)
    entries = (
        BaseScheduleEntry("assignment:00000001", "P1", "ΦΘ", time(8, 30), "Δε", "S001"),
    )
    patients = (Patient("P1", "ALPHA"),)
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE))
    states = tuple(build_daily_session_states(
        sessions,
        absences=(DailyAbsence(AbsenceKind.PATIENT, "P1", SERVICE_DATE),),
        target_date=SERVICE_DATE,
    ))
    student = Student("S001", "STUDENT A", date(2026, 1, 1), date(2027, 1, 1))
    with pytest.raises(TherapistDailyExpectedGridError):
        _grid(path, entries=entries, patients=patients, sessions=sessions,
              states=states, headers=headers, students=(student,))


def test_expected_grid_binds_to_exact_source_workbook_bytes(tmp_path):
    from hashlib import sha256

    path = tmp_path / "expected-grid-hash.xlsm"
    _workbook(path)
    result = _grid(path)
    assert result.source_workbook_sha256 == sha256(path.read_bytes()).hexdigest()


def test_expected_grid_accepts_blank_unused_provider_column(tmp_path):
    path = tmp_path / "blank-provider-grid.xlsm"
    headers = list(_headers())
    headers[-1] = ""
    _workbook(path, tuple(headers))
    result = _grid(path, headers=tuple(headers))
    cells = {item.cell: item.value for item in result.cells}
    assert result.cells and len(result.cells) == 126
    assert cells["J18"] is None
    assert result.provider_headers[-1] == ""


def test_expected_grid_after_last_replacement_restore_uses_clean_base_and_clears_old_destination(tmp_path):
    path = tmp_path / "restored-clean-grid.xlsm"
    headers = _workbook(path)
    entries = _base_entries()
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE))
    states = tuple(build_daily_session_states(sessions, target_date=SERVICE_DATE))
    result = _grid(path, entries=entries, sessions=sessions, states=states, headers=headers)
    cells = {item.cell: item.value for item in result.cells}
    assert len(cells) == 126
    assert cells["B2"] == "ALPHA [Δε]\nBETA [Δε]"
    assert cells["C4"] is None
    assert {item.assignment_id for item in result.expected_assignments} == {
        "assignment:00000001", "assignment:00000002", "assignment:00000003",
    }


def test_restore_view_plan_rebuilds_only_selected_source_destination(tmp_path, monkeypatch):
    from types import SimpleNamespace
    from openpyxl import load_workbook
    from rehab_excel import daily_input_parent_restore_views as rv
    from rehab_excel.master_projection import MasterProjectionRow
    from rehab_excel.daily_input_master_projection_readback import SOURCE_COLUMNS
    from rehab_excel.writeback import WriteIntent

    path = tmp_path / "restore-view-plan.xlsm"
    headers = _workbook(path)
    entries = (
        BaseScheduleEntry("assignment:00000001", "P1", "ΦΘ", time(8, 30), "Δε", "THERAPIST 1"),
        BaseScheduleEntry("assignment:00000002", "P2", "ΦΘ", time(9, 15), "Δε", "THERAPIST 2"),
    )
    patients = _patients()[:2]
    sessions = tuple(materialize_sessions_for_date(entries, SERVICE_DATE))
    covers = (
        ReplacementAssignment("R1", sessions[0].session_id, "P1", "THERAPIST 1", "THERAPIST 3", SERVICE_DATE, time(10, 0)),
        ReplacementAssignment("R2", sessions[1].session_id, "P2", "THERAPIST 2", "THERAPIST 4", SERVICE_DATE, time(10, 45)),
    )
    absences = tuple(DailyAbsence(AbsenceKind.THERAPIST, provider, SERVICE_DATE)
                     for provider in ("THERAPIST 1", "THERAPIST 2"))
    old_states = tuple(build_daily_session_states(sessions, absences=absences,
                       replacements=covers, target_date=SERVICE_DATE))
    new_states = tuple(build_daily_session_states(sessions, absences=absences,
                       replacements=covers[1:], target_date=SERVICE_DATE))
    projection = tuple(MasterProjectionRow(r, r, p.patient_id, "A01", p.display_name, False, None, psychology_display="SYNTHETIC PSYCH")
                       for r, p in enumerate(patients, 2))
    wb = load_workbook(path)
    ws = wb.create_sheet("MASTER_SCHEDULE")
    ws["B1"], ws["C1"], ws["M1"] = "Θάλαμος", "Ασθενής", "Κατάσταση"
    ws["K1"], ws["L1"] = "ΨΥΧΟΛΟΓΟΙ", "ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ"
    for item in projection:
        ws.cell(item.target_row, 11).value = item.psychology_display
        for column, source in {**SOURCE_COLUMNS, 13:"E"}.items():
            ws.cell(item.target_row, column).value = f"=PATIENT_PLANNER!{source}{item.planner_row}"
    wb.save(path)
    wb.close()
    old_grid = _grid(path, entries=entries, sessions=sessions, patients=patients,
                     states=old_states, headers=headers)
    new_grid = _grid(path, entries=entries, sessions=sessions, patients=patients,
                     states=new_states, headers=headers)
    old_values = {c.cell:c.value for c in old_grid.cells}
    changed = tuple(c.cell for c in new_grid.cells if c.value != old_values[c.cell])
    facts = SimpleNamespace(service_date=SERVICE_DATE, effective_base_entries=entries, sessions=sessions,
                            patients=patients, students=(), settings=None, states=old_states,
                            expected_projection=projection)
    cp = SimpleNamespace(checkpoint_path=path)
    expectation = SimpleNamespace(states=new_states, therapist_grid=new_grid, changed_therapist_cells=changed)
    plan = SimpleNamespace(selected_ids=("R1",), before_rows=covers)
    monkeypatch.setattr(rv, "_require_checkpoint", lambda cp: facts)
    monkeypatch.setattr(rv, "_provider_roster", lambda *_: (set(), {}))
    monkeypatch.setattr(rv, "build_parent_restored_projection_expectations", lambda *a, **k: expectation)
    result = rv.prepare_parent_restore_views(cp, plan=plan)
    by_address = {patch.cell: patch for patch in result.therapist_plan.patches}
    assert set(by_address) == {"B2", "D4"}
    assert by_address["D4"].intent == WriteIntent.CLEAR
    assert by_address["B2"].text_runs[0].strike_through
    assert "→" not in by_address["B2"].value
    master = {item.address:item for item in result.master_after}
    assert master["D2"].formula == "=PATIENT_PLANNER!F2" and master["D2"].strike
    assert master["D3"].literal == "10:45\nΔε\nTHERAPIST 4"
