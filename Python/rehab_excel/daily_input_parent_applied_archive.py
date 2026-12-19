"""Parent-only applied archive stage for the existing date-keyed contract.

No draft promotion by Save Day. Only an independently checked replacement-
resolved checkpoint and the exact previously validated raw form may be
recorded. This noninstalled component stages on the parent's existing workbook
and captures evidence without committing or authorizing a journal phase.
"""
from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel, WINDOWS_EPOCH, MAC_EPOCH
from rehab_core.daily_state import DailySessionStatus

from .authoritative_commit import file_sha256
from .daily_input_applied_archive import (
    APPLIED_SHEET, AppliedArchiveUpdate, applied_archive_rows, read_applied_archive,
    plan_applied_archive_update,
)
from .daily_input_applied_archive_native import _rows_from_native, _literal
from .daily_input_applied_archive_phase_adapter import create_applied_archive_phase_report
from .daily_input_applied_state import verify_day_input
from .daily_input_day_switch import DailyInputDayDraft
from .daily_input_draft_archive import (
    ARCHIVE_SHEET, archive_rows, capture_daily_input, read_archive_sheet, _area,
)
from .daily_input_reader import _parse_date
from .daily_input_input_ledger_native import _source_date, _snapshot_native_ledger
from .daily_input_full_rollback_audit import _read_journal, _package_members
from .package_probe import WorkbookPackageProbe
from .daily_input_journal import JOURNAL_SHEET, decode_operation_journal
from .daily_input_journal_sheet import (
    read_native_journal_rows, require_phase_authorization,
    stage_evidence_bound_native_operation_revision,
)
from .daily_input_phase_verifier_contract import DailyInputPhaseVerifierReport
from .daily_input_phase_evidence import EvidenceKind
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase, advance_daily_input_operation
from .daily_input_projection_preflight_native import DailyInputProjectionPreflightNativeReadback
from .finalized_day_snapshots import read_finalized_day_snapshots, SHEET_NAME as FINALIZED_SHEET


class ParentAppliedArchiveError(RuntimeError):
    """The parent must retain evidence and recover; do not retry an uncertain write."""


@dataclass(frozen=True)
class ParentAppliedArchivePlan:
    source: Path
    source_sha256: str
    operation: DailyInputOperation
    prior_rows: tuple = field(repr=False)
    update: AppliedArchiveUpdate = field(repr=False)
    candidate: DailyInputDayDraft = field(repr=False)
    therapist_area: tuple[int, int]
    patient_area: tuple[int, int]
    finalized_history: tuple = field(repr=False)
    drafts: tuple | None = field(repr=False)
    prepared_snapshot: Path | None = None
    prepared_snapshot_sha256: str | None = None

    @property
    def parent_disk_sha256(self):
        return self.prepared_snapshot_sha256 or self.source_sha256


def prepare_parent_applied_archive(source, *, readback, operation, candidate, expected_previous,
                                   prepared_snapshot=None, prepared_snapshot_sha256=None):
    """Reuse the existing archive planner, exact source capture and finalized guard.

    The caller must be the authenticated transaction owner. A readback object
    alone is not trust or permission to apply. Missing archive is a provisioning
    issue; never infer older applied records from the current raw form.
    """
    if (type(readback) is not DailyInputProjectionPreflightNativeReadback
            or type(operation) is not DailyInputOperation
            or operation.phase != DailyInputOperationPhase.REPLACEMENTS_RESOLVED
            or type(candidate) is not DailyInputDayDraft):
        raise ParentAppliedArchiveError("Replacement-resolved evidence and validated literal grid required")
    raw = Path(source)
    if raw.is_symlink():
        raise ParentAppliedArchiveError("Symbolic link evidence refused")
    source = raw.resolve(strict=True)
    digest = file_sha256(source)
    facts = readback.preflight
    if (source.suffix.casefold() != ".xlsm"
            or readback.source_workbook_sha256 != digest or facts.source_workbook_sha256 != digest
            or facts.service_date != candidate.service_date
            or operation.service_date != candidate.service_date.isoformat()
            or facts.pending_reconciliation_clocks
            or any(state.status == DailySessionStatus.THERAPIST_ABSENT for state in facts.states)):
        raise ParentAppliedArchiveError("Unresolved or stale archive source")
    prior = _read_journal(source)
    history = decode_operation_journal(prior)
    if not history or history[-1] != operation:
        raise ParentAppliedArchiveError("Archive source journal differs")
    if (prepared_snapshot is None) != (prepared_snapshot_sha256 is None):
        raise ParentAppliedArchiveError("Prepared snapshot and digest must be supplied together")
    if prepared_snapshot is not None:
        raw_prepared = Path(prepared_snapshot)
        if raw_prepared.is_symlink():
            raise ParentAppliedArchiveError("Symbolic link PREPARED evidence refused")
        prepared_snapshot = raw_prepared.resolve(strict=True)
        if (prepared_snapshot.samefile(source) or prepared_snapshot.suffix.casefold() != ".xlsm"
                or file_sha256(prepared_snapshot) != prepared_snapshot_sha256):
            raise ParentAppliedArchiveError("Original PREPARED snapshot differs")
        prepared_rows = _read_journal(prepared_snapshot)
        prepared_history = decode_operation_journal(prepared_rows)
        if (not prepared_history or prior[:len(prepared_rows)] != prepared_rows
                or prepared_history[-1].phase != DailyInputOperationPhase.PREPARED
                or prepared_history[-1].operation_id != operation.operation_id):
            raise ParentAppliedArchiveError("Archive journal is not a continuation of original PREPARED evidence")
    final_history = read_finalized_day_snapshots(source)
    finals = tuple(item.service_date for item in final_history if item.status.value == "CURRENT_FINAL")
    wb = load_workbook(source, data_only=False, read_only=False, keep_vba=False)
    try:
        if APPLIED_SHEET not in wb.sheetnames:
            raise ParentAppliedArchiveError("Applied archive not provisioned")
        ws = wb["DAILY_INPUT"]
        actual = capture_daily_input(ws, parse_date=_parse_date)
        if archive_rows((actual,)) != archive_rows((candidate,)):
            raise ParentAppliedArchiveError("Validated raw form differs from saved source")
        existing = read_applied_archive(wb[APPLIED_SHEET])
        drafts = read_archive_sheet(wb[ARCHIVE_SHEET]) if ARCHIVE_SHEET in wb.sheetnames else None
        update = plan_applied_archive_update(
            existing=existing, expected_previous=expected_previous, candidate=candidate,
            ledger_sheet=wb["DAILY_CHANGE_LEDGER"], finalized_dates=finals,
            patients=facts.patients, sessions=facts.sessions, therapist_names=facts.settings.therapist_names,
        )
        areas = (_area(ws, "PY_THERAPISTS"), _area(ws, "PY_PATIENTS"))
    finally:
        wb.close()
    if file_sha256(source) != digest:
        raise ParentAppliedArchiveError("Archive planning source changed")
    return ParentAppliedArchivePlan(source, digest, operation, prior, update, candidate,
                                   areas[0], areas[1], final_history, drafts, prepared_snapshot, prepared_snapshot_sha256)


def stage_applied_archive_rows(workbook, *, update: AppliedArchiveUpdate):
    """Write only differing A:E archive cells; keep all dates and protection.

    No Save, no journal append. Canonical row encoding comes from the existing
    archive contract. A failed stage is handled by the outer transaction.
    """
    if type(update) is not AppliedArchiveUpdate or bool(workbook.ReadOnly):
        raise ParentAppliedArchiveError("Writable parent and exact archive plan required")
    before = applied_archive_rows(update.before)
    after = update.expected_rows
    return _stage_archive_rows(workbook, sheet_name=APPLIED_SHEET, before=before, after=after)


def _stage_archive_rows(workbook, *, sheet_name, before, after):
    """Common verified A:E writer for the two private date-keyed archives."""
    if sheet_name not in (APPLIED_SHEET, ARCHIVE_SHEET) or bool(workbook.ReadOnly):
        raise ParentAppliedArchiveError("Known writable archive required")
    if max(len(before), len(after)) >= 10000:
        raise ParentAppliedArchiveError("Archive row bound exceeded")
    ws = workbook.Worksheets(sheet_name)
    used = ws.UsedRange
    if int(used.Column) != 1 or int(used.Columns.Count) != 5:
        raise ParentAppliedArchiveError("Applied archive uses cells outside exact A:E scope")
    if _rows_from_native(ws, max_rows=10000, sheet_name=sheet_name) != before:
        raise ParentAppliedArchiveError("Live applied archive changed before staging")
    if before == after:
        return ()
    app = workbook.Application
    events, updating = app.EnableEvents, app.ScreenUpdating
    changed = []
    try:
        app.EnableEvents = False
        app.ScreenUpdating = False
        ws.Unprotect()
        for row, values in enumerate(after, 2):
            prior = before[row - 2] if row - 2 < len(before) else (None,) * 5
            for col, value in enumerate(values, 1):
                if prior[col - 1] == value:
                    continue
                cell = ws.Cells(row, col)
                # ISO service dates and digest/payload must remain literal text.
                if col in (1, 4, 5):
                    cell.NumberFormat = "@"
                cell.Value2 = value
                changed.append((row, col))
        if len(after) < len(before):
            # Private archive is checked to have exactly A:E; delete only the
            # obsolete terminal rows so a subsequent reopen has no blank chunks.
            ws.Range(f"A{len(after) + 2}:E{len(before) + 1}").Delete(Shift=-4162)
        ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
    finally:
        try:
            if not bool(ws.ProtectContents):
                ws.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
        finally:
            app.ScreenUpdating = updating
            app.EnableEvents = events
    if _rows_from_native(ws, max_rows=10000, sheet_name=sheet_name) != after:
        raise ParentAppliedArchiveError("Live applied archive differs after staging")
    return tuple(changed)


def _require_live_raw_form(workbook, plan):
    ws = workbook.Worksheets("DAILY_INPUT")
    if _source_date(_literal(ws, 2, 2)) != plan.candidate.service_date:
        raise ParentAppliedArchiveError("Selected date changed before archive")
    epoch = MAC_EPOCH if bool(workbook.Date1904) else WINDOWS_EPOCH
    for area, grid in ((plan.therapist_area, plan.candidate.therapist_rows),
                       (plan.patient_area, plan.candidate.patient_rows)):
        if area[1] - area[0] + 1 != len(grid):
            raise ParentAppliedArchiveError("Raw form layout drift")
        for row, values in enumerate(grid, area[0]):
            for col, expected in enumerate(values, 1):
                actual = _literal(ws, row, col)
                if type(expected) in (date, datetime, time):
                    expected = to_excel(expected, epoch=epoch)
                if type(expected) is bool or type(actual) is bool:
                    equal = type(expected) is type(actual) and expected == actual
                elif isinstance(expected, (int, float)):
                    equal = isinstance(actual, (int, float)) and abs(float(actual) - float(expected)) < 1e-10
                else:
                    equal = type(expected) is type(actual) and expected == actual
                if not equal:
                    raise ParentAppliedArchiveError("Live raw form differs from validated applied candidate")


def stage_parent_applied_archive(workbook, *, plan, readback, evidence_root=None):
    if type(plan) is not ParentAppliedArchivePlan:
        raise ParentAppliedArchiveError("Exact parent archive plan required")
    expected_previous = next((grid for grid in plan.update.before
                              if grid.service_date == plan.candidate.service_date), None)
    if prepare_parent_applied_archive(
        plan.source, readback=readback, operation=plan.operation,
        candidate=plan.candidate, expected_previous=expected_previous,
        prepared_snapshot=plan.prepared_snapshot, prepared_snapshot_sha256=plan.prepared_snapshot_sha256,
    ) != plan:
        raise ParentAppliedArchiveError("Stale applied archive plan")
    live = Path(str(workbook.FullName)).resolve(strict=True)
    if (bool(workbook.ReadOnly) or live.samefile(plan.source)
            or file_sha256(live) != plan.parent_disk_sha256
            or (plan.prepared_snapshot is None and not bool(workbook.Saved))
            or (plan.prepared_snapshot is not None and (bool(workbook.Saved) or live.samefile(plan.prepared_snapshot)))):
        raise ParentAppliedArchiveError("Separate durable parent workbook before archive required")
    journal = workbook.Worksheets(JOURNAL_SHEET)
    if (int(journal.Visible) != 2 or not bool(journal.ProtectContents)
            or read_native_journal_rows(journal) != plan.prior_rows):
        raise ParentAppliedArchiveError("Live journal changed before archive")
    _require_live_raw_form(workbook, plan)
    facts = readback.preflight
    scratch = _snapshot_native_ledger(workbook.Worksheets("DAILY_CHANGE_LEDGER"), limit=10000)
    try:
        verify_day_input(draft=plan.candidate, applied_grid=plan.candidate,
                         ledger_sheet=scratch.active, patients=facts.patients,
                         sessions=facts.sessions, therapist_names=facts.settings.therapist_names)
    finally:
        scratch.close()
    if plan.prepared_snapshot is not None:
        # The live file remains the original PREPARED bytes, but the live
        # in-memory parent contains the independently checked resolved stage.
        # Before any archive write, take a fresh retained parent witness and
        # compare against the resolved checkpoint including the archive.
        root = Path(evidence_root) if evidence_root is not None else None
        if root is None or root.is_symlink() or not root.is_dir():
            raise ParentAppliedArchiveError("Dirty parent requires a fresh evidence witness directory")
        folder = root.resolve(strict=True) / ("archive-before-stage-" + uuid4().hex)
        folder.mkdir(exist_ok=False)
        witness = folder / "before-archive.xlsm"
        workbook.SaveCopyAs(str(witness))
        _require_same_nonarchive_facts(plan.source, witness, excluded_sheet=None)
        if (_read_journal(witness) != plan.prior_rows or bool(workbook.Saved)
                or file_sha256(live) != plan.parent_disk_sha256 or file_sha256(plan.source) != plan.source_sha256
                or file_sha256(plan.prepared_snapshot) != plan.prepared_snapshot_sha256):
            raise ParentAppliedArchiveError("Dirty parent archive witness changed")
    result = stage_applied_archive_rows(workbook, update=plan.update)
    if (file_sha256(live) != plan.parent_disk_sha256 or file_sha256(plan.source) != plan.source_sha256
            or (plan.prepared_snapshot is not None and file_sha256(plan.prepared_snapshot) != plan.prepared_snapshot_sha256)
            or read_native_journal_rows(journal) != plan.prior_rows):
        raise ParentAppliedArchiveError("Archive stage unexpectedly persisted or changed journal")
    return result


def _require_parent_disk_binding(live, plan):
    if (live.samefile(plan.source) or file_sha256(live) != plan.parent_disk_sha256
            or file_sha256(plan.source) != plan.source_sha256):
        raise ParentAppliedArchiveError("Parent or resolved checkpoint identity changed")
    if plan.prepared_snapshot is not None and (
            live.samefile(plan.prepared_snapshot)
            or file_sha256(plan.prepared_snapshot) != plan.prepared_snapshot_sha256):
        raise ParentAppliedArchiveError("Original PREPARED evidence changed")


def _sheet_style_contract(ws):
    """Compare style meanings, not workbook-local style IDs."""
    cache = {}
    result = {}
    for cell in ws._cells.values():
        if not cell.has_style:
            continue
        style_id = cell.style_id
        if style_id not in cache:
            cache[style_id] = (
                copy(cell.font), copy(cell.fill), copy(cell.border),
                copy(cell.alignment), copy(cell.protection), cell.number_format,
            )
        result[cell.coordinate] = cache[style_id]
    return result


def _require_same_nonarchive_structure(source, saved, excluded_sheet):
    old = load_workbook(source, data_only=False, read_only=False, keep_vba=False)
    try:
        new = load_workbook(saved, data_only=False, read_only=False, keep_vba=False)
        try:
            if old.defined_names != new.defined_names or old.epoch != new.epoch:
                raise ParentAppliedArchiveError("Archive checkpoint changed workbook named ranges or date system")
            for name in old.sheetnames:
                if name == excluded_sheet:
                    continue
                a, b = old[name], new[name]
                if (a.sheet_state != b.sheet_state or a.protection != b.protection
                        or a.data_validations != b.data_validations
                        or a.merged_cells != b.merged_cells
                        or a.defined_names != b.defined_names):
                    raise ParentAppliedArchiveError("Archive checkpoint changed nonarchive worksheet structure")
                if _sheet_style_contract(a) != _sheet_style_contract(b):
                    raise ParentAppliedArchiveError("Archive checkpoint changed nonarchive cell presentation")
        finally:
            new.close()
    finally:
        old.close()


def _require_same_nonarchive_facts(source, saved, *, excluded_sheet=APPLIED_SHEET):
    """Compare every other worksheet's literal and formula contents.

    Native SaveCopyAs can rewrite XML serialization and calculation caches.
    Neither an archive-only operation nor that serialization may alter any
    other worksheet business literal, formula, error or macro resource.
    """
    before = WorkbookPackageProbe(source)
    after = WorkbookPackageProbe(saved)
    if before.sheet_names != after.sheet_names:
        raise ParentAppliedArchiveError("Archive checkpoint changed worksheet membership")
    for name in before.sheet_names:
        if name == excluded_sheet:
            continue
        old_formulas, new_formulas = before.formula_cells(name), after.formula_cells(name)
        if old_formulas != new_formulas or before.error_cells(name) != after.error_cells(name):
            raise ParentAppliedArchiveError("Archive checkpoint changed a nonarchive formula or error")
        def literals(probe, formulas):
            return {k: (type(v), v) for k, v in probe.typed_cell_values(name).items()
                    if k not in formulas}
        if literals(before, old_formulas) != literals(after, new_formulas):
            raise ParentAppliedArchiveError("Archive checkpoint changed nonarchive business literals")
    _require_same_nonarchive_structure(source, saved, excluded_sheet)
    old_parts, _ = _package_members(source, require_vba=True)
    new_parts, _ = _package_members(saved, require_vba=True)
    if {n:v for n,v in old_parts.items() if n.casefold().endswith((".bin",".vba"))} != {
            n:v for n,v in new_parts.items() if n.casefold().endswith((".bin",".vba"))}:
        raise ParentAppliedArchiveError("Archive checkpoint changed workbook binary resources")


def capture_parent_applied_archive(workbook, *, plan, evidence_root, excel_factory=None):
    """Capture a new evidence copy; invoke the previously native-tested comparator.

    The returned report is not trusted phase authorization. The live workbook
    remains under sole parent ownership. No existing evidence is overwritten.
    """
    if type(plan) is not ParentAppliedArchivePlan:
        raise ParentAppliedArchiveError("Exact archive plan required")
    live = Path(str(workbook.FullName)).resolve(strict=True)
    _require_parent_disk_binding(live, plan)
    root = Path(evidence_root)
    if (root.is_symlink() or not root.is_dir() or live.samefile(plan.source)
            or bool(workbook.ReadOnly) or file_sha256(live) != plan.parent_disk_sha256
            or file_sha256(plan.source) != plan.source_sha256
            or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != plan.prior_rows
            or _rows_from_native(workbook.Worksheets(APPLIED_SHEET), max_rows=10000) != plan.update.expected_rows):
        raise ParentAppliedArchiveError("Live archive not bound to staged operation")
    _require_live_raw_form(workbook, plan)
    folder = root.resolve(strict=True) / ("applied-archive-" + uuid4().hex)
    folder.mkdir(exist_ok=False)
    saved = folder / "applied-staged.xlsm"
    workbook.SaveCopyAs(str(saved))
    digest = file_sha256(saved)
    _require_same_nonarchive_facts(plan.source, saved)
    if (_read_journal(saved) != plan.prior_rows
            or read_finalized_day_snapshots(saved) != plan.finalized_history):
        raise ParentAppliedArchiveError("Archive checkpoint changed journal or finalization history")
    wb = load_workbook(saved, data_only=False, read_only=False, keep_vba=False)
    try:
        drafts = read_archive_sheet(wb[ARCHIVE_SHEET]) if ARCHIVE_SHEET in wb.sheetnames else None
        if drafts != plan.drafts or archive_rows((capture_daily_input(wb["DAILY_INPUT"], parse_date=_parse_date),)) != archive_rows((plan.candidate,)):
            raise ParentAppliedArchiveError("Applied archive changed draft history or raw form")
    finally:
        wb.close()
    operation = advance_daily_input_operation(plan.operation, DailyInputOperationPhase.APPLIED_ARCHIVE_VERIFIED)
    report = create_applied_archive_phase_report(
        saved, previous_operation=plan.operation, operation=operation,
        expected_update=plan.update, evidence_root=root,
        report_path=folder / "archive-report.json", report_id="archive-" + uuid4().hex,
        excel_factory=excel_factory,
    )
    if (file_sha256(saved) != digest or file_sha256(live) != plan.parent_disk_sha256
            or file_sha256(plan.source) != plan.source_sha256
            or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != plan.prior_rows):
        raise ParentAppliedArchiveError("Archive evidence changed during native readback")
    _require_parent_disk_binding(live, plan)
    return saved, report


def stage_and_capture_parent_applied_archive(workbook, *, plan, readback, evidence_root,
                                            excel_factory=None):
    """The parent's archive stage and evidence capture form a single handoff.

    There is no inner Save and no automatic retry after mutation. A failure
    retains existing files for the enclosing operation recovery path.
    """
    stage_parent_applied_archive(workbook, plan=plan, readback=readback, evidence_root=evidence_root)
    return capture_parent_applied_archive(
        workbook, plan=plan, evidence_root=evidence_root, excel_factory=excel_factory,
    )


def stage_verified_parent_archive_revision(workbook, *, plan, saved, report, claim,
                                           evidence_root):
    """Authenticated archive-to-journal handoff, never a workbook Save.

    Verify the exact independently reopened artifact and current parent
    workbook again before appending. The existing pinned gate refuses the
    transition today (no trusted environment). No substitute report, bool,
    operator flag or synthetic signer can authorize the live journal.
    """
    if type(plan) is not ParentAppliedArchivePlan or type(report) is not DailyInputPhaseVerifierReport:
        raise ParentAppliedArchiveError("Exact parent archive plan and report required")
    op = advance_daily_input_operation(plan.operation, DailyInputOperationPhase.APPLIED_ARCHIVE_VERIFIED)
    if report.evidence_kind != EvidenceKind.APPLIED_ARCHIVE_REOPEN.value:
        raise ParentAppliedArchiveError("Wrong archive evidence kind")
    # Deny before any workbook access or extra checkpoint if authorization
    # is unavailable. The same gate will be invoked again at journal staging.
    require_phase_authorization(op, expected_prior_rows=plan.prior_rows,
                                reports=(report,), claims=(claim,))
    root = Path(evidence_root).resolve(strict=True)
    artifact = Path(saved)
    if artifact.is_symlink() or artifact.resolve(strict=True) != root / report.evidence_artifact:
        raise ParentAppliedArchiveError("Archive evidence path differs from verified report")
    artifact = artifact.resolve(strict=True)
    if (artifact.suffix.casefold() != ".xlsm"
            or file_sha256(artifact) != report.evidence_sha256
            or file_sha256(plan.source) != plan.source_sha256
            or _read_journal(artifact) != plan.prior_rows):
        raise ParentAppliedArchiveError("Archive evidence digest or journal differs")
    _require_same_nonarchive_facts(plan.source, artifact)
    live = Path(str(workbook.FullName)).resolve(strict=True)
    _require_parent_disk_binding(live, plan)
    if (bool(workbook.ReadOnly) or live.samefile(artifact) or live.samefile(plan.source)
            or file_sha256(live) != plan.parent_disk_sha256
            or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != plan.prior_rows
            or _rows_from_native(workbook.Worksheets(APPLIED_SHEET), max_rows=10000) != plan.update.expected_rows):
        raise ParentAppliedArchiveError("Live parent no longer matches archive stage")
    _require_live_raw_form(workbook, plan)
    # A report about an older copy cannot authorize an otherwise altered
    # live workbook. Retain the fresh witness, then compare every sheet
    # (including the applied archive) without ignoring any business literals.
    folder = root / ("archive-journal-witness-" + uuid4().hex)
    folder.mkdir(exist_ok=False)
    witness = folder / "pre-journal.xlsm"
    workbook.SaveCopyAs(str(witness))
    _require_same_nonarchive_facts(artifact, witness, excluded_sheet=None)
    if (_read_journal(witness) != plan.prior_rows
            or file_sha256(artifact) != report.evidence_sha256
            or file_sha256(live) != plan.parent_disk_sha256
            or file_sha256(plan.source) != plan.source_sha256):
        raise ParentAppliedArchiveError("Archive handoff evidence changed before journal staging")
    _require_parent_disk_binding(live, plan)
    return stage_evidence_bound_native_operation_revision(
        workbook, op, expected_prior_rows=plan.prior_rows,
        reports=(report,), claims=(claim,),
    )
