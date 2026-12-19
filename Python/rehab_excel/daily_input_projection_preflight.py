"""Independent OOXML preflight assembly for one DAILY_INPUT projection date.

This assembles existing canonical readers; it never writes the workbook. The
native COM diagnostics run separately and bind to this exact source digest.
No phase report, receipt, trust attestation or Apply authorization is created.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, time
from pathlib import Path

from rehab_core.base_schedule import materialize_sessions_for_date
from rehab_core.daily_state import DailySessionState, DailySessionStatus, build_daily_session_states
from rehab_core.patient_schedule import validate_daily_replacement_patient_slot
from rehab_core.lifecycle import active_entries_on
from rehab_core.models import (
    BaseScheduleEntry, Patient, ReplacementProviderKind, ReplacementAssignment,
    Session, Student,
)
from rehab_core.recurring_therapy_changes import (
    RecurringTherapyChange, recurring_entries_on_date,
    validate_effective_weekly_patient_slots,
)

from .authoritative_commit import file_sha256
from .daily_input_reader import DailyInputReadResult, read_daily_input
from .daily_replacement_facts import read_daily_replacement_facts
from .daily_input_therapist_assignment_membership import TherapistAssignmentFact
from .daily_input_therapist_projection_expected import (
    TherapistDailyExpectedGrid, build_therapist_daily_expected_grid,
)
from .master_projection import MasterProjectionRow, build_master_projection
from .outpatient_schedule_source import read_unified_base_schedule
from .package_probe import WorkbookPackageProbe
from .patient_exit_source import read_patient_exits
from .patient_registry_source import read_patient_registry
from .reader import WorkbookSettings, read_settings
from .recurring_change_event_source import read_recurring_change_events
from .stable_recurring_ids import bind_stable_assignment_ids, is_stable_assignment_id
from .student_registry import read_students
from .daily_input_therapist_projection_readback import _name
from rehab_core.recurring_conflicts import _provider_key


class DailyInputProjectionPreflightError(RuntimeError):
    """The independent source preflight is incomplete or inconsistent."""


@dataclass(frozen=True)
class DailyInputProjectionPreflight:
    service_date: date
    baseline_date: date
    source_workbook_sha256: str
    patients: tuple[Patient, ...] = field(repr=False)
    settings: WorkbookSettings = field(repr=False)
    stable_base_entries: tuple[BaseScheduleEntry, ...] = field(repr=False)
    effective_base_entries: tuple[BaseScheduleEntry, ...] = field(repr=False)
    recurring_changes: tuple[RecurringTherapyChange, ...] = field(repr=False)
    patient_exits: tuple = field(repr=False)
    sessions: tuple[Session, ...] = field(repr=False)
    daily_input: DailyInputReadResult = field(repr=False)
    replacements: tuple[ReplacementAssignment, ...] = field(repr=False)
    states: tuple[DailySessionState, ...] = field(repr=False)
    students: tuple[Student, ...] = field(repr=False)
    expected_projection: tuple[MasterProjectionRow, ...] = field(repr=False)
    expected_therapist_grid: TherapistDailyExpectedGrid = field(repr=False)
    approved_shared_memberships: tuple[tuple[str, time, frozenset[str]], ...] = field(repr=False)

    allow_empty_day: bool = False
    allow_reconciliation_pending: bool = False
    pending_reconciliation_clocks: tuple = field(default=(), repr=False)

    @property
    def validated_changes(self) -> tuple:
        return self.daily_input.source_changes

    @property
    def patient_count(self) -> int:
        return len(self.patients)

    @property
    def base_assignment_count(self) -> int:
        return len(self.stable_base_entries)

    @property
    def session_count(self) -> int:
        return len(self.sessions)

    @property
    def daily_change_count(self) -> int:
        return len(self.daily_input.source_changes)

    @property
    def replacement_count(self) -> int:
        return len(self.replacements)

    @property
    def therapist_assignment_count(self) -> int:
        return len(self.expected_therapist_grid.expected_assignments)

    @property
    def approved_shared_clock_count(self) -> int:
        return len(self.approved_shared_memberships)


def _provider_headers(path: Path) -> tuple[str, ...]:
    try:
        cells = WorkbookPackageProbe(path).cell_values("THERAPIST_DAILY")
        return tuple(
            str(cells.get(f"{chr(ord('B') + col)}{row}") or "").strip()
            for row in (1, 11)
            for col in range(9)
        )
    except Exception as exc:
        raise DailyInputProjectionPreflightError("THERAPIST_DAILY provider layout unavailable") from exc


def _provider_roster(settings: WorkbookSettings, students: tuple[Student, ...]) -> tuple[set[str], dict[str, str]]:
    labels = (
        *settings.therapist_names,
        *settings.psychologist_names,
        *settings.occupational_therapist_names,
        *settings.speech_therapist_names,
    )
    allowed = { _name(value) for value in labels if str(value).strip() }
    for student in students:
        allowed.update({
            _name(student.display_name),
            _name(student.student_id),
            _name(f"φοιτ {student.student_id}"),
            _name(f"φοιτητής {student.student_id}"),
        })
    provider_labels = {str(value): str(value) for value in labels if str(value).strip()}
    return allowed, provider_labels



def _validate_shared_slot_approvals(
    assignments: tuple[TherapistAssignmentFact, ...],
    approvals: tuple[tuple[str, time, frozenset[str]], ...],
    *,
    service_date: date,
    reconciliation_clocks: tuple = (),
) -> None:
    if type(approvals) is not tuple:
        raise DailyInputProjectionPreflightError("Immutable explicit prior shared-slot approvals required")
    provider_slots: dict[tuple[str, time], set[str]] = {}
    patient_slots: dict[tuple[str, time], set[str]] = {}
    assignment_ids: set[str] = set()
    for item in assignments:
        if type(item) is not TherapistAssignmentFact:
            raise DailyInputProjectionPreflightError("Invalid expected therapist assignment fact")
        provider = _provider_key(item.provider)
        if (not provider or type(item.assignment_id) is not str
                or not is_stable_assignment_id(item.assignment_id)
                or item.assignment_id in assignment_ids
                or type(item.patient_id) is not str or not item.patient_id.strip()
                or type(item.treatment) is not str or not item.treatment.strip()
                or type(item.provider) is not str or not item.provider.strip()
                or item.service_date != service_date
                or type(item.start_time) is not time
                or item.start_time.second or item.start_time.microsecond):
            raise DailyInputProjectionPreflightError("Malformed expected therapist assignment fact")
        assignment_ids.add(item.assignment_id)
        patient_slot = (item.patient_id.casefold(), item.start_time)
        patient_slots.setdefault(patient_slot, set()).add(item.assignment_id)
        provider_slots.setdefault((provider, item.start_time), set()).add(item.patient_id)

    duplicates = {key: frozenset(ids) for key, ids in patient_slots.items() if len(ids) > 1}
    permitted = {key: ids for key, ids in reconciliation_clocks}
    if len(permitted) != len(reconciliation_clocks) or duplicates != permitted:
        raise DailyInputProjectionPreflightError("Duplicate patient clock in expected therapist assignments")

    required = {
        key: frozenset(patient_ids)
        for key, patient_ids in provider_slots.items()
        if len(patient_ids) > 1
    }
    approved: dict[tuple[str, time], frozenset[str]] = {}
    for item in approvals:
        if (type(item) is not tuple or len(item) != 3
                or type(item[0]) is not str or not _provider_key(item[0])
                or type(item[1]) is not time or item[1].second or item[1].microsecond
                or type(item[2]) is not frozenset or len(item[2]) < 2
                or any(type(pid) is not str or not pid.strip() or pid != pid.strip()
                       for pid in item[2])
                or len({pid.casefold() for pid in item[2]}) != len(item[2])):
            raise DailyInputProjectionPreflightError("Malformed shared-slot approval")
        key = (_provider_key(item[0]), item[1])
        if key in approved:
            raise DailyInputProjectionPreflightError("Duplicate shared-slot approval")
        approved[key] = item[2]
    if required != approved:
        raise DailyInputProjectionPreflightError("Expected shared-slot membership lacks exact independent approval")



def _pending_reconciliation_clocks(states, sessions, entries, grid):
    """Recognize only overlaps already attributed to a dated retained cover.

    A provisional initial checkpoint can carry an exact conflict inventory for
    reconciliation; a final projection must use the strict default with none.
    Base/base collisions, provider sharing and unknown assignment identities
    are never permitted by this provisional scope.
    """
    by_session = {s.session_id: s for s in sessions}
    by_assignment = {s.session_id.rsplit("@", 1)[0]: s for s in states}
    groups = {}
    for item in grid.expected_assignments:
        groups.setdefault((item.patient_id.casefold(), item.start_time), []).append(item.assignment_id)
    exact = []
    for key, ids in groups.items():
        if len(ids) < 2:
            continue
        members = [by_assignment.get(identifier) for identifier in ids]
        if any(s is None for s in members):
            raise DailyInputProjectionPreflightError("Unknown reconciliation clock identity")
        covers = [s for s in members if s.status == DailySessionStatus.REPLACED]
        if not covers or sum(s.status == DailySessionStatus.ACTIVE for s in members) != 1:
            raise DailyInputProjectionPreflightError("Unsupported provisional conflict membership")
        for state in covers:
            try:
                validate_daily_replacement_patient_slot(
                    entries=entries, target_session=by_session[state.session_id],
                    replacement_time=state.effective_time,
                )
            except ValueError:
                continue
            raise DailyInputProjectionPreflightError("Provisional clock not independently attributed to a conflicting cover")
        exact.append((key, frozenset(ids)))
    return tuple(exact)



def read_dated_recurring_source(path, *, patients, baseline_date, service_dates):
    """One canonical date-effective recurring source for Apply and date switch.

    Explicit baseline; stable identity, effective recurring changes and exits
    are resolved independently for every requested date from the same source.
    """
    dates=tuple(service_dates)
    if (type(baseline_date) is not date or not dates or len(set(dates))!=len(dates)
            or any(type(day) is not date or day<baseline_date for day in dates)):
        raise DailyInputProjectionPreflightError("Explicit unique service dates and programme baseline required")
    patients=tuple(patients)
    raw_entries=tuple(read_unified_base_schedule(path,patients=patients))
    if not raw_entries:
        raise DailyInputProjectionPreflightError("Unified recurring programme is empty")
    stable_entries=tuple(bind_stable_assignment_ids(path,raw_entries,require_complete=True))
    if (len(stable_entries)!=len(raw_entries)
            or any(not is_stable_assignment_id(item.base_entry_id) for item in stable_entries)
            or len({item.base_entry_id for item in stable_entries})!=len(stable_entries)):
        raise DailyInputProjectionPreflightError("Recurring assignment identity is incomplete or duplicated")
    recurring_changes=tuple(read_recurring_change_events(path,entries=stable_entries,baseline_date=baseline_date))
    exits=tuple(read_patient_exits(path,patients=patients))
    known_patient_ids={patient.patient_id for patient in patients}
    result=[]
    for day in dates:
        effective=tuple(recurring_entries_on_date(stable_entries,baseline_date=baseline_date,
                                                   target_date=day,changes=recurring_changes))
        effective=tuple(active_entries_on(effective,day,exits))
        if (any(not is_stable_assignment_id(item.base_entry_id) for item in effective)
                or len({item.base_entry_id for item in effective})!=len(effective)):
            raise DailyInputProjectionPreflightError("Effective recurring assignment identity is invalid")
        if any(item.patient_id not in known_patient_ids for item in effective):
            raise DailyInputProjectionPreflightError("Effective recurring entry references an unknown patient")
        validate_effective_weekly_patient_slots(effective)
        sessions=tuple(materialize_sessions_for_date(effective,day))
        result.append((day,effective,sessions))
    return stable_entries,recurring_changes,exits,tuple(result)

def build_daily_input_projection_preflight(
    workbook_path: str | Path,
    *,
    service_date: date,
    baseline_date: date,
    approved_shared_memberships: tuple[tuple[str, time, frozenset[str]], ...] = (),
    allow_empty_day: bool = False,
    allow_reconciliation_pending: bool = False,
) -> DailyInputProjectionPreflight:
    """Assemble canonical source facts for native read-only verification.

    baseline_date is explicit because recurring change history is only valid
    relative to a known programme baseline; it is never inferred from workbook
    filenames or the current date. If a therapist/time has multiple patients,
    approved_shared_memberships must come from an independent earlier operator
    decision source; this builder never invents approvals from the collision.
    The resulting facts remain non-authorizing.
    """
    if type(service_date) is not date or type(baseline_date) is not date or type(allow_empty_day) is not bool or type(allow_reconciliation_pending) is not bool:
        raise DailyInputProjectionPreflightError("Explicit service and programme baseline dates required")
    if service_date < baseline_date:
        raise DailyInputProjectionPreflightError("Service date predates programme baseline")

    try:
        source = Path(workbook_path).resolve(strict=True)
        if not source.is_file() or source.suffix.casefold() != ".xlsm":
            raise DailyInputProjectionPreflightError("Existing saved XLSM required")
        before_hash = file_sha256(source)

        patients = tuple(read_patient_registry(source))
        patient_ids = [patient.patient_id.casefold() for patient in patients]
        if not patients or len(set(patient_ids)) != len(patient_ids):
            raise DailyInputProjectionPreflightError("Patient registry is empty or has duplicate identities")

        settings = read_settings(source)
        if not settings.therapist_names:
            raise DailyInputProjectionPreflightError("Therapist roster is empty")

        stable_entries, recurring_changes, exits, dated = read_dated_recurring_source(
            source, patients=patients, baseline_date=baseline_date, service_dates=(service_date,),
        )
        _, effective, sessions = dated[0]
        if not sessions:
            raise DailyInputProjectionPreflightError("No provider-owned sessions exist for this service date")

        daily_input = read_daily_input(
            source,
            patients=patients,
            sessions=sessions,
            therapist_names=settings.therapist_names,
            allow_empty=allow_empty_day,
        )
        if daily_input.target_date != service_date or (not daily_input.source_changes and not allow_empty_day):
            raise DailyInputProjectionPreflightError("DAILY_INPUT date or validated change set is invalid")

        replacements = tuple(read_daily_replacement_facts(
            source, sessions=sessions, target_date=service_date,
        ))
        states = tuple(build_daily_session_states(
            sessions,
            absences=daily_input.absences,
            replacements=replacements,
            cancellations=daily_input.cancellations,
            target_date=service_date,
        ))
        if len(states) != len(sessions) or {s.session_id for s in states} != {s.session_id for s in sessions}:
            raise DailyInputProjectionPreflightError("Daily session state does not cover exact dated session set")

        students = tuple(read_students(source))
        allowed_providers, provider_labels = _provider_roster(settings, students)
        provider_headers = _provider_headers(source)
        for header in provider_headers:
            if header and _name(header) not in allowed_providers:
                raise DailyInputProjectionPreflightError("THERAPIST_DAILY header is outside the approved provider roster")
        for entry in effective:
            if entry.therapist_id is not None and _name(entry.therapist_id) not in allowed_providers:
                raise DailyInputProjectionPreflightError("Recurring entry references a provider outside the approved roster")
        for replacement in replacements:
            if replacement.replacement_provider_kind == ReplacementProviderKind.THERAPIST:
                if _name(replacement.replacement_therapist_id) not in allowed_providers:
                    raise DailyInputProjectionPreflightError("Replacement references an unknown therapist")
            elif replacement.replacement_provider_kind == ReplacementProviderKind.STUDENT:
                if replacement.replacement_therapist_id not in {s.student_id for s in students}:
                    raise DailyInputProjectionPreflightError("Replacement references an unknown student")

        expected_grid = build_therapist_daily_expected_grid(
            source,
            service_date=service_date,
            expected_provider_headers=provider_headers,
            base_entries=effective,
            sessions=sessions,
            states=states,
            patients=patients,
            provider_labels=provider_labels,
            students=students,
        )
        pending_clocks = (_pending_reconciliation_clocks(states, sessions, effective, expected_grid)
                          if allow_reconciliation_pending else ())
        _validate_shared_slot_approvals(
            expected_grid.expected_assignments, approved_shared_memberships,
            service_date=service_date, reconciliation_clocks=pending_clocks,
        )
        expected_projection = tuple(build_master_projection(
            source, patients=patients, target_date=service_date,
        ))
        if file_sha256(source) != before_hash:
            raise DailyInputProjectionPreflightError("Workbook bytes changed during source preflight")

        return DailyInputProjectionPreflight(
            service_date=service_date,
            baseline_date=baseline_date,
            source_workbook_sha256=before_hash,
            patients=patients,
            settings=settings,
            stable_base_entries=stable_entries,
            effective_base_entries=effective,
            recurring_changes=recurring_changes,
            patient_exits=exits,
            sessions=sessions,
            daily_input=daily_input,
            replacements=replacements,
            states=states,
            students=students,
            expected_projection=expected_projection,
            expected_therapist_grid=expected_grid,
            approved_shared_memberships=approved_shared_memberships,
            allow_empty_day=allow_empty_day,
            allow_reconciliation_pending=allow_reconciliation_pending,
            pending_reconciliation_clocks=pending_clocks,
        )
    except DailyInputProjectionPreflightError:
        raise
    except Exception as exc:
        raise DailyInputProjectionPreflightError("Independent DAILY_INPUT projection preflight failed closed") from exc
