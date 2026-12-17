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
