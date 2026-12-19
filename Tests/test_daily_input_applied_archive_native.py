"""Fictional OOXML + fake-COM applied archive verifier safety tests."""
from datetime import date
from types import SimpleNamespace

import pytest
from openpyxl import Workbook, load_workbook

from rehab_excel.daily_input_applied_archive import (
    APPLIED_SHEET, HEADERS, AppliedArchiveUpdate,
)
from rehab_excel.daily_input_applied_archive_native import (
    AppliedArchiveNativeReadbackError, verify_applied_archive_native_readonly,
)
from rehab_excel.daily_input_day_switch import DailyInputDayDraft


def _fixture(tmp_path):
    draft = DailyInputDayDraft(date(2026, 12, 17), ((None,) * 6,), ((None,) * 5,))
    plan = AppliedArchiveUpdate((), (draft,))
    path = tmp_path / "fictional-archive.xlsm"
    book = Workbook()
    sheet = book.create_sheet(APPLIED_SHEET)
    for col, value in enumerate(HEADERS, 1):
        sheet.cell(1, col).value = value
    for row, values in enumerate(plan.expected_rows, 2):
        for col, value in enumerate(values, 1):
            sheet.cell(row, col).value = value
    sheet.protection.sheet = True
    sheet.sheet_state = "veryHidden"
    book.save(path)
    book.close()
    return path, plan


class FakeCell:
    def __init__(self, value):
        self.Value2 = value
        self.HasFormula = False


class FakeSheet:
    Name = APPLIED_SHEET
    Visible = 2
    ProtectContents = True

    def __init__(self, rows):
        self.rows = rows
        self.UsedRange = SimpleNamespace(
            Row=1, Rows=SimpleNamespace(Count=len(rows)),
        )

    def Cells(self, row, col):
        return FakeCell(self.rows[row - 1][col - 1])


class FakeBook:
    ReadOnly = True

    def __init__(self, rows):
        self.sheet = FakeSheet(rows)
        self.closed = False

    def Worksheets(self, name):
        assert name == APPLIED_SHEET
        return self.sheet

    def Close(self, SaveChanges):
        assert SaveChanges is False
        self.closed = True


class FakeApp:
    Version = "16.0"

    def __init__(self, rows):
        self.book = FakeBook(rows)
        self.Workbooks = SimpleNamespace(Open=self.open)
        self.quit_calls = 0

    def open(self, filename, **kwargs):
        assert kwargs["ReadOnly"] is True
        assert kwargs["UpdateLinks"] == 0
        assert self.AutomationSecurity == 3
        assert self.EnableEvents is False
        return self.book

    def Quit(self):
        self.quit_calls += 1


def _factory(plan, *, mutate=None):
    rows = (HEADERS, *plan.expected_rows)
    rows = [list(row) for row in rows]
    if mutate:
        mutate(rows)
    apps = []

    def factory():
        app = FakeApp(rows)
        apps.append(app)
        return app
    return factory, apps


def test_native_archive_verifies_full_fictional_saved_history(tmp_path):
    path, plan = _fixture(tmp_path)
    original = path.read_bytes()
    factory, apps = _factory(plan)
    report = verify_applied_archive_native_readonly(
        path, expected_update=plan, excel_factory=factory,
    )
    assert report.archive_dates == 1
    assert report.archive_rows == len(plan.expected_rows)
    assert report.native_excel_version == "16.0"
    assert path.read_bytes() == original
    assert apps[0].book.closed and apps[0].quit_calls == 1


@pytest.mark.parametrize("mutate", [
    lambda rows: rows[0].__setitem__(0, "WRONG_HEADER"),
    lambda rows: rows[1].__setitem__(4, "TAMPERED"),
    lambda rows: rows.append([None] * 5),
])
def test_native_archive_rejects_mismatches_without_mutation(tmp_path, mutate):
    path, plan = _fixture(tmp_path)
    original = path.read_bytes()
    factory, apps = _factory(plan, mutate=mutate)
    with pytest.raises(AppliedArchiveNativeReadbackError):
        verify_applied_archive_native_readonly(
            path, expected_update=plan, excel_factory=factory,
        )
    assert path.read_bytes() == original
    assert apps[0].book.closed and apps[0].quit_calls == 1


def test_archive_rejects_changed_ooxml_before_launching_excel(tmp_path):
    path, plan = _fixture(tmp_path)
    book = load_workbook(path)
    book[APPLIED_SHEET]["E2"] = "TAMPERED"
    book.save(path)
    book.close()
    with pytest.raises(AppliedArchiveNativeReadbackError, match="OOXML"):
        verify_applied_archive_native_readonly(
            path, expected_update=plan,
            excel_factory=lambda: pytest.fail("Native Excel must not launch"),
        )


def test_archive_rejects_non_plan_and_wrong_file_without_excel(tmp_path):
    missing = tmp_path / "missing.xlsm"
    for plan in (None, {}, "VERIFIED"):
        with pytest.raises(AppliedArchiveNativeReadbackError, match="plan"):
            verify_applied_archive_native_readonly(
                missing, expected_update=plan,
                excel_factory=lambda: pytest.fail("Excel started"),
            )


def _archive_operation_chain():
    from rehab_excel.daily_input_operation import (
        DailyInputOperation, DailyInputOperationPhase as Phase,
        advance_daily_input_operation,
    )
    prepared = DailyInputOperation("FICTIONAL-ARCHIVE", "a" * 64, "2026-12-17")
    committed = advance_daily_input_operation(prepared, Phase.INPUT_AND_LEDGER_COMMITTED)
    projected = advance_daily_input_operation(committed, Phase.PROJECTIONS_VERIFIED)
    replacements = advance_daily_input_operation(projected, Phase.REPLACEMENTS_RESOLVED)
    applied = advance_daily_input_operation(replacements, Phase.APPLIED_ARCHIVE_VERIFIED)
    return replacements, applied


def test_applied_archive_report_is_bound_to_readback_but_cannot_authorize(tmp_path):
    from rehab_excel.daily_input_applied_archive_phase_adapter import (
        create_applied_archive_phase_report,
    )
    from rehab_excel.daily_input_phase_verifier_contract import (
        decode_phase_verifier_report, validate_phase_verifier_report,
        PhaseVerifierNotImplementedError,
    )
    path, plan = _fixture(tmp_path)
    before, after = _archive_operation_chain()
    factory, _ = _factory(plan)
    report_path = tmp_path / "archive-report.json"
    report = create_applied_archive_phase_report(
        path, previous_operation=before, operation=after,
        expected_update=plan, evidence_root=tmp_path,
        report_path=report_path, report_id="FICTIONAL-REPORT",
        excel_factory=factory,
    )
    assert decode_phase_verifier_report(report_path.read_text().strip()) == report
    assert report.journal_phase == "APPLIED_ARCHIVE_VERIFIED"
    assert report.evidence_artifact == "fictional-archive.xlsm"
    with pytest.raises(PhaseVerifierNotImplementedError):
        validate_phase_verifier_report(report, after, previous_operation=before)


def test_archive_phase_rejects_replayed_or_wrong_phase_before_excel(tmp_path):
    from rehab_excel.daily_input_applied_archive_phase_adapter import (
        AppliedArchivePhaseReportAdapterError, create_applied_archive_phase_report,
    )
    path, plan = _fixture(tmp_path)
    previous, applied = _archive_operation_chain()
    for before, after in ((applied, applied), (previous, previous)):
        with pytest.raises(AppliedArchivePhaseReportAdapterError):
            create_applied_archive_phase_report(
                path, previous_operation=before, operation=after,
                expected_update=plan, evidence_root=tmp_path,
                report_path=tmp_path / "blocked.json", report_id="FICTIONAL-REPORT",
                excel_factory=lambda: pytest.fail("Excel must not be opened"),
            )
    assert not (tmp_path / "blocked.json").exists()


def test_archive_phase_rejects_existing_report_before_excel(tmp_path):
    from rehab_excel.daily_input_applied_archive_phase_adapter import (
        AppliedArchivePhaseReportAdapterError, create_applied_archive_phase_report,
    )
    path, plan = _fixture(tmp_path)
    previous, applied = _archive_operation_chain()
    report_path = tmp_path / "existing.json"
    report_path.write_text("PRESERVE", encoding="utf-8")
    with pytest.raises(AppliedArchivePhaseReportAdapterError):
        create_applied_archive_phase_report(
            path, previous_operation=previous, operation=applied,
            expected_update=plan, evidence_root=tmp_path,
            report_path=report_path, report_id="FICTIONAL-REPORT",
            excel_factory=lambda: pytest.fail("Excel must not be opened"),
        )
    assert report_path.read_text() == "PRESERVE"


class StagingCell:
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col
        self.HasFormula = False
        self.NumberFormat = None

    @property
    def Value2(self):
        return self.sheet.values.get((self.row, self.col))

    @Value2.setter
    def Value2(self, value):
        assert not self.sheet.ProtectContents
        self.sheet.values[(self.row, self.col)] = value
        self.sheet.writes.append((self.row, self.col, value))


class StagingSheet:
    Name = APPLIED_SHEET
    Visible = 2
    ProtectContents = True

    def __init__(self, rows):
        self.values = {(r,c):value for r, row in enumerate(rows,1)
                       for c,value in enumerate(row,1)}
        self.writes = []
        self.deletes = []

    @property
    def UsedRange(self):
        return SimpleNamespace(Row=1, Column=1, Columns=SimpleNamespace(Count=5),
                               Rows=SimpleNamespace(Count=max(r for r,c in self.values)))

    def Cells(self, row, col):
        return StagingCell(self, row, col)

    def Unprotect(self):
        self.ProtectContents = False

    def Protect(self, **kw):
        self.ProtectContents = True

    def Range(self, address):
        def delete(*, Shift):
            assert not self.ProtectContents and Shift == -4162
            start, end = [int(x[1:]) for x in address.split(":")]
            assert end == max(r for r,c in self.values)
            self.deletes.append((start,end))
            self.values = {k:v for k,v in self.values.items() if not start <= k[0] <= end}
        return SimpleNamespace(Delete=delete)


class StagingBook:
    ReadOnly = False

    def __init__(self, rows):
        self.sheet = StagingSheet(rows)
        self.Application = SimpleNamespace(EnableEvents=True, ScreenUpdating=True)

    def Worksheets(self, name):
        assert name == APPLIED_SHEET
        return self.sheet

    def Save(self):
        pytest.fail("Nested Save forbidden")

    def SaveCopyAs(self, path):
        pytest.fail("Nested SaveCopyAs forbidden")


@pytest.mark.parametrize("large_prior", [False, True])
def test_parent_archive_stage_preserves_other_day_and_only_writes_changed_cells(large_prior):
    from dataclasses import replace
    from rehab_excel.daily_input_applied_archive import applied_archive_rows
    from rehab_excel.daily_input_parent_applied_archive import stage_applied_archive_rows

    today = DailyInputDayDraft(date(2026, 12, 17), ((None,) * 6,), ((None,) * 5,))
    tomorrow = today.empty_for(date(2026, 12, 18))
    new_tomorrow = replace(tomorrow, patient_rows=(("fictional", None, None, None, "draft comment"),))
    old_tomorrow = replace(tomorrow, patient_rows=((None, None, None, None, "x" * 23000),)) if large_prior else tomorrow
    update = AppliedArchiveUpdate((today, old_tomorrow), (today, new_tomorrow))
    before = applied_archive_rows(update.before)
    live = StagingBook((HEADERS, *before))
    result = stage_applied_archive_rows(live, update=update)
    assert result
    assert all(row > 2 for row, col, value in live.sheet.writes)
    assert live.sheet.ProtectContents and live.sheet.Visible == 2
    assert live.Application.EnableEvents and live.Application.ScreenUpdating
    assert tuple(live.sheet.values[(2,c)] for c in range(1,6)) == before[0]
    assert bool(live.sheet.deletes) is large_prior
    assert tuple(tuple(live.sheet.values[(r,c)] for c in range(1,6))
                 for r in range(2,len(update.expected_rows)+2)) == update.expected_rows
    assert stage_applied_archive_rows(live, update=AppliedArchiveUpdate(update.after,update.after)) == ()


def test_parent_archive_stage_refuses_stale_other_date_before_mutation():
    from rehab_excel.daily_input_applied_archive import applied_archive_rows
    from rehab_excel.daily_input_parent_applied_archive import (
        ParentAppliedArchiveError, stage_applied_archive_rows,
    )
    today = DailyInputDayDraft(date(2026, 12, 17), ((None,) * 6,), ((None,) * 5,))
    tomorrow = today.empty_for(date(2026, 12, 18))
    update = AppliedArchiveUpdate((today,), (today, tomorrow))
    live = StagingBook((HEADERS, *applied_archive_rows(update.before)))
    live.sheet.values[(2,5)] = "altered"
    with pytest.raises(ParentAppliedArchiveError, match="changed"):
        stage_applied_archive_rows(live, update=update)
    assert not live.sheet.writes and not live.sheet.deletes
    assert live.sheet.ProtectContents


def test_parent_archive_plan_uses_exact_validated_raw_grid_and_prior_day_history(tmp_path):
    from dataclasses import replace
    from types import SimpleNamespace
    from openpyxl.worksheet.datavalidation import DataValidation
    from rehab_excel.authoritative_commit import file_sha256
    from rehab_excel.application_contract import DAILY_CHANGE_LEDGER_HEADERS
    from rehab_excel.daily_input_applied_archive import applied_archive_rows
    from rehab_excel.daily_input_journal import JOURNAL_SHEET, JOURNAL_HEADERS, append_operation_journal
    from rehab_excel.daily_input_operation import (
        DailyInputOperation, DailyInputOperationPhase as Phase, advance_daily_input_operation,
    )
    from rehab_excel.daily_input_projection_preflight_native import DailyInputProjectionPreflightNativeReadback
    from rehab_excel.daily_input_parent_applied_archive import (
        ParentAppliedArchiveError, prepare_parent_applied_archive,
    )
    from rehab_core.models import Patient, Session
    from rehab_core.daily_state import build_daily_session_states
    from datetime import time

    day = date(2026,12,17)
    candidate = DailyInputDayDraft(day, ((None,)*6,), ((None,)*5,))
    another = candidate.empty_for(date(2026,12,18))
    prepared = DailyInputOperation("FICT-ARCHIVE-PARENT","a"*64,day.isoformat())
    history = ()
    op = prepared
    history = append_operation_journal(history,op)
    for phase in (Phase.INPUT_AND_LEDGER_COMMITTED, Phase.PROJECTIONS_VERIFIED, Phase.REPLACEMENTS_RESOLVED):
        op = advance_daily_input_operation(op,phase)
        history = append_operation_journal(history,op)
    path = tmp_path / "fictional-parent-archive.xlsm"
    wb = Workbook()
    ws = wb.active
    ws.title = "DAILY_INPUT"
    ws["B2"] = day
    for row, labels, name in ((6,("Θεραπευτής","Όλη ημέρα","Από","Έως","Αιτία","Σχόλιο"),"PY_THERAPISTS"),
                              (11,("Ασθενής","Όλη ημέρα","Ώρα","Κατάσταση","Σχόλιο"),"PY_PATIENTS")):
        for col,label in enumerate(labels,1):
            ws.cell(row,col).value=label
        validation = DataValidation(type="list",formula1=name)
        ws.add_data_validation(validation)
        validation.add(f"A{row+1}")
    ledger=wb.create_sheet("DAILY_CHANGE_LEDGER")
    ledger.append(DAILY_CHANGE_LEDGER_HEADERS)
    ledger.sheet_state="veryHidden"
    ledger.protection.sheet=True
    journal=wb.create_sheet(JOURNAL_SHEET)
    journal.append(JOURNAL_HEADERS)
    for row in history:
        journal.append(row)
    journal.sheet_state="veryHidden"
    journal.protection.sheet=True
    archive=wb.create_sheet(APPLIED_SHEET)
    archive.append(HEADERS)
    for row in applied_archive_rows((another,)):
        archive.append(row)
    archive.sheet_state="veryHidden"
    archive.protection.sheet=True
    wb.save(path)
    wb.close()
    original=path.read_bytes()
    patients=(Patient("P1","FICTIONAL"),)
    sessions=(Session("S1","P1","T1",day,time(8,30),"ΦΘ"),)
    digest=file_sha256(path)
    facts=SimpleNamespace(source_workbook_sha256=digest,service_date=day,
        pending_reconciliation_clocks=(),states=tuple(build_daily_session_states(sessions,target_date=day)),
        patients=patients,sessions=sessions,settings=SimpleNamespace(therapist_names=("T1",)))
    readback=DailyInputProjectionPreflightNativeReadback(facts,SimpleNamespace(workbook_sha256=digest),None)
    plan=prepare_parent_applied_archive(path,readback=readback,operation=op,
                                       candidate=candidate,expected_previous=None)
    assert plan.update.before==(another,)
    assert plan.update.after==(candidate,another)
    assert path.read_bytes()==original
    # A parent can still hold the resolved business state in memory while
    # its durable file is exactly the original PREPARED bytes.
    baseline=tmp_path/"fictional-prepared.xlsm"
    wb=load_workbook(path)
    wb[JOURNAL_SHEET].delete_rows(3,3)
    wb.save(baseline)
    wb.close()
    baseline_digest=file_sha256(baseline)
    dirty_plan=prepare_parent_applied_archive(
        path,readback=readback,operation=op,candidate=candidate,expected_previous=None,
        prepared_snapshot=baseline,prepared_snapshot_sha256=baseline_digest,
    )
    assert dirty_plan.parent_disk_sha256==baseline_digest
    assert dirty_plan.source_sha256==digest and dirty_plan.update==plan.update
    with pytest.raises(ParentAppliedArchiveError,match="snapshot differs"):
        prepare_parent_applied_archive(
            path,readback=readback,operation=op,candidate=candidate,expected_previous=None,
            prepared_snapshot=baseline,prepared_snapshot_sha256="b"*64,
        )
    with pytest.raises(ParentAppliedArchiveError,match="supplied together"):
        prepare_parent_applied_archive(
            path,readback=readback,operation=op,candidate=candidate,expected_previous=None,
            prepared_snapshot=baseline,
        )
    assert file_sha256(baseline)==baseline_digest

    forged=replace(candidate,patient_rows=((None,None,None,None,"NOT VALIDATED"),))
    with pytest.raises(ParentAppliedArchiveError,match="raw form"):
        prepare_parent_applied_archive(path,readback=readback,operation=op,
                                       candidate=forged,expected_previous=None)
    with pytest.raises(ParentAppliedArchiveError,match="Replacement-resolved"):
        prepare_parent_applied_archive(path,readback=readback,operation=prepared,
                                       candidate=candidate,expected_previous=None)


def test_parent_archive_handoff_denies_untrusted_report_before_workbook_access(tmp_path):
    from rehab_excel.daily_input_applied_archive_phase_adapter import create_applied_archive_phase_report
    from rehab_excel.daily_input_parent_applied_archive import (
        ParentAppliedArchivePlan, stage_verified_parent_archive_revision,
    )
    from rehab_excel.daily_input_journal import append_operation_journal
    from rehab_excel.daily_input_operation import (
        DailyInputOperation, DailyInputOperationPhase as Phase, advance_daily_input_operation,
    )
    from rehab_excel.daily_input_journal_sheet import DailyInputJournalSheetError
    from rehab_excel.authoritative_commit import file_sha256

    source, update = _fixture(tmp_path)
    previous, applied = _archive_operation_chain()
    op = DailyInputOperation(previous.operation_id, previous.source_sha256, previous.service_date)
    history = append_operation_journal((), op)
    for phase in (Phase.INPUT_AND_LEDGER_COMMITTED, Phase.PROJECTIONS_VERIFIED, Phase.REPLACEMENTS_RESOLVED):
        op = advance_daily_input_operation(op, phase)
        history = append_operation_journal(history, op)
    factory, _ = _factory(update)
    report = create_applied_archive_phase_report(
        source, previous_operation=previous, operation=applied, expected_update=update,
        evidence_root=tmp_path, report_path=tmp_path/"report.json",
        report_id="archive-handoff-test", excel_factory=factory,
    )
    plan = ParentAppliedArchivePlan(source, file_sha256(source), previous, history,
                                   update, update.after[0], (7,7), (12,12), (), None)
    class NoAccess:
        def __getattribute__(self, attr):
            pytest.fail("Workbook accessed before trusted authorization")
    before = tuple(sorted(tmp_path.iterdir()))
    with pytest.raises(DailyInputJournalSheetError, match="authorization"):
        stage_verified_parent_archive_revision(NoAccess(), plan=plan, saved=source,
                                              report=report, claim=None, evidence_root=tmp_path)
    assert tuple(sorted(tmp_path.iterdir())) == before


def test_parent_archive_stage_capture_handoff_never_captures_after_failed_stage(monkeypatch):
    from rehab_excel import daily_input_parent_applied_archive as mod
    calls = []
    def stage(*args, **kwargs):
        calls.append("stage")
        raise mod.ParentAppliedArchiveError("fictional failure")
    def capture(*args, **kwargs):
        calls.append("capture")
        return "unexpected"
    monkeypatch.setattr(mod, "stage_parent_applied_archive", stage)
    monkeypatch.setattr(mod, "capture_parent_applied_archive", capture)
    with pytest.raises(mod.ParentAppliedArchiveError):
        mod.stage_and_capture_parent_applied_archive(object(), plan=object(), readback=object(),
                                                    evidence_root=object())
    assert calls == ["stage"]
    monkeypatch.setattr(mod, "stage_parent_applied_archive", lambda *a, **k: calls.append("stage"))
    assert mod.stage_and_capture_parent_applied_archive(object(), plan=object(), readback=object(),
                                                      evidence_root=object()) == "unexpected"
    assert calls == ["stage","stage","capture"]


def test_archive_checkpoint_comparison_only_excludes_archive(tmp_path):
    from zipfile import ZipFile
    from rehab_excel.daily_input_journal import JOURNAL_SHEET, JOURNAL_HEADERS
    from rehab_excel.daily_input_parent_applied_archive import (
        ParentAppliedArchiveError, _require_same_nonarchive_facts,
    )
    def create(name, *, archive="old", business="KEEP", formula="=1+1", binary=b"fictional", styled=False, protected=False):
        path = tmp_path / name
        wb = Workbook()
        wb.active["A1"] = business
        wb.active["A2"] = formula
        if styled:
            from openpyxl.styles import Font
            wb.active["A1"].font=Font(strike=True)
        wb.active.protection.sheet=protected
        wb.create_sheet(APPLIED_SHEET)["A1"] = archive
        wb.create_sheet(JOURNAL_SHEET).append(JOURNAL_HEADERS)
        wb.save(path)
        wb.close()
        # Package comparison only; these fictional bytes are not executable VBA.
        with ZipFile(path,"a") as z:
            z.writestr("xl/vbaProject.bin",binary)
        return path
    old = create("old.xlsm")
    new = create("new.xlsm",archive="new")
    _require_same_nonarchive_facts(old,new)
    with pytest.raises(ParentAppliedArchiveError,match="literals"):
        _require_same_nonarchive_facts(old,new,excluded_sheet=None)
    for name, changes, error in (
        ("changed.xlsm",dict(business="WRONG"),"literals"),
        ("formula.xlsm",dict(formula="=2+2"),"formula"),
        ("binary.xlsm",dict(binary=b"wrong"),"binary"),
        ("style.xlsm",dict(styled=True),"presentation"),
        ("protected.xlsm",dict(protected=True),"structure"),
    ):
        with pytest.raises(ParentAppliedArchiveError,match=error):
            _require_same_nonarchive_facts(old,create(name,**changes))


def test_final_checkpoint_history_requires_exact_archive_then_optional_complete(tmp_path):
    from rehab_excel.daily_input_parent_applied_archive import ParentAppliedArchivePlan
    from rehab_excel.daily_input_parent_final_checkpoint import (
        _require_exact_final_history, ParentFinalCheckpointError,
    )
    from rehab_excel.daily_input_journal import append_operation_journal
    from rehab_excel.daily_input_operation import (
        DailyInputOperation, DailyInputOperationPhase as Phase, advance_daily_input_operation,
    )
    from rehab_excel.authoritative_commit import file_sha256
    source, update = _fixture(tmp_path)
    previous, applied = _archive_operation_chain()
    op = DailyInputOperation(previous.operation_id, previous.source_sha256, previous.service_date)
    history = append_operation_journal((), op)
    for phase in (Phase.INPUT_AND_LEDGER_COMMITTED, Phase.PROJECTIONS_VERIFIED, Phase.REPLACEMENTS_RESOLVED):
        op = advance_daily_input_operation(op, phase)
        history = append_operation_journal(history, op)
    plan=ParentAppliedArchivePlan(source,file_sha256(source),previous,history,
                                 update,update.after[0],(7,7),(12,12),(),None)
    archive=append_operation_journal(history,applied)
    complete=append_operation_journal(archive,advance_daily_input_operation(applied,Phase.COMPLETE))
    assert _require_exact_final_history(plan,Phase.APPLIED_ARCHIVE_VERIFIED,archive)==archive
    assert _require_exact_final_history(plan,Phase.COMPLETE,complete)==complete
    for phase, rows in ((Phase.COMPLETE,archive),(Phase.APPLIED_ARCHIVE_VERIFIED,complete),
                        (Phase.APPLIED_ARCHIVE_VERIFIED,history)):
        with pytest.raises(ParentFinalCheckpointError,match="history"):
            _require_exact_final_history(plan,phase,rows)


def test_final_checkpoint_ancillary_package_refuses_changed_controls(tmp_path):
    from zipfile import ZipFile
    from rehab_excel.daily_input_journal import JOURNAL_SHEET, JOURNAL_HEADERS
    from rehab_excel.daily_input_parent_final_checkpoint import (
        _require_same_ancillary_parts, ParentFinalCheckpointError,
    )
    import shutil
    original=tmp_path/"archive.xlsm"
    wb=Workbook()
    wb.create_sheet(JOURNAL_SHEET).append(JOURNAL_HEADERS)
    wb.save(original)
    wb.close()
    with ZipFile(original,"a") as z:
        z.writestr("xl/vbaProject.bin",b"fictional")
        z.writestr("xl/drawings/fixture-control.xml",b"original")
    same=tmp_path/"same.xlsm"
    shutil.copyfile(original,same)
    _require_same_ancillary_parts(original,same)
    changed=tmp_path/"changed.xlsm"
    with ZipFile(original) as src, ZipFile(changed,"w") as out:
        for name in src.namelist():
            out.writestr(name,b"changed" if name.endswith("fixture-control.xml") else src.read(name))
    with pytest.raises(ParentFinalCheckpointError,match="ancillary"):
        _require_same_ancillary_parts(original,changed)


def test_complete_handoff_and_reconstruction_refuse_untrusted_final_report(tmp_path):
    from rehab_excel.daily_input_parent_applied_archive import ParentAppliedArchivePlan
    from rehab_excel.daily_input_parent_final_checkpoint import (
        ParentFinalCheckpointReadback, stage_verified_parent_complete, reconstruct_parent_complete_candidate,
    )
    from rehab_excel.daily_input_journal import append_operation_journal
    from rehab_excel.daily_input_operation import (
        DailyInputOperation, DailyInputOperationPhase as Phase, advance_daily_input_operation,
    )
    from rehab_excel.daily_input_phase_evidence import EvidenceKind
    from rehab_excel.daily_input_phase_verifier_contract import VERIFIER_CONTRACTS, create_phase_verifier_report
    from rehab_excel.daily_input_journal_sheet import DailyInputJournalSheetError
    from rehab_excel.authoritative_commit import file_sha256
    source, update = _fixture(tmp_path)
    previous, applied = _archive_operation_chain()
    op = DailyInputOperation(previous.operation_id, previous.source_sha256, previous.service_date)
    history = append_operation_journal((), op)
    for phase in (Phase.INPUT_AND_LEDGER_COMMITTED, Phase.PROJECTIONS_VERIFIED, Phase.REPLACEMENTS_RESOLVED):
        op = advance_daily_input_operation(op, phase)
        history = append_operation_journal(history, op)
    plan=ParentAppliedArchivePlan(source,file_sha256(source),previous,history,
                                 update,update.after[0],(7,7),(12,12),(),None)
    prefix=append_operation_journal(history,applied)
    candidate=advance_daily_input_operation(applied,Phase.COMPLETE)
    contract=VERIFIER_CONTRACTS[EvidenceKind.FINAL_WORKBOOK_REOPEN]
    report=create_phase_verifier_report(
        report_id="FINAL-FICT",operation_id=candidate.operation_id,
        source_workbook_sha256=candidate.source_sha256,service_date=candidate.service_date,
        journal_revision=candidate.revision,journal_phase=candidate.phase.value,
        evidence_kind=contract.evidence_kind.value,verifier_id=contract.verifier_id,
        contract_version=contract.contract_version,verification_method=contract.verification_method,
        verification_result="VERIFIED",evidence_artifact=source.name,evidence_sha256=file_sha256(source),
        inspected_scope=list(contract.required_scope),native_excel_version="16.0",
        package_audit_sha256=None,prepared_snapshot_sha256=None,verified_at_utc="2026-12-19T10:00:00Z",
    )
    readback=ParentFinalCheckpointReadback(source,file_sha256(source),"16.0",prefix,None)
    class NoAccess:
        def __getattribute__(self, attr):
            pytest.fail("Workbook accessed before authorization")
    with pytest.raises(DailyInputJournalSheetError,match="authorization"):
        stage_verified_parent_complete(NoAccess(),plan=plan,final_readback=readback,
                                       report=report,claim=None,evidence_root=tmp_path)
    output=tmp_path/"not-created.xlsm"
    with pytest.raises(DailyInputJournalSheetError,match="authorization"):
        reconstruct_parent_complete_candidate(
            plan=plan,final_readback=readback,final_report=report,claim=None,
            native_witness=tmp_path/"not-created-witness.xlsm",output_path=output,
            evidence_root=tmp_path,resolved_readback=None,archive_path=source,archive_report=None,
        )
    assert not output.exists()
