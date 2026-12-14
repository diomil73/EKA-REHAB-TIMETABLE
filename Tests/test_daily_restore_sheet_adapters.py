from __future__ import annotations

from types import SimpleNamespace

import pytest

from rehab_excel.daily_restore_sheet_adapters import (
    DailyChangeLedgerRestoreAdapter,
    DailyReplacementFactsRestoreAdapter,
    MasterScheduleRestoreAdapter,
    TherapistDailyRestoreAdapter,
    RestoreAdapterPreflightError,
)
from rehab_excel.daily_replacement_facts import HEADERS as FACT_HEADERS
from rehab_excel.daily_change_ledger_in_place_vba import HEADERS as MODERN_LEDGER_HEADERS
from tools.restore_daily_replacement_fact import LEGACY_DAILY_CHANGE_LEDGER_HEADERS


class FakeCell:
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col

    @property
    def Column(self):
        return self.col

    def End(self, direction):
        if direction != -4159 or self.row != 1:
            raise AssertionError("Unexpected fake Range.End direction")
        last = max(
            (col for (row, col), value in self.sheet.data.items()
             if row == 1 and value not in (None, "")),
            default=1,
        )
        return FakeCell(self.sheet, 1, last)

    @property
    def Value2(self):
        return self.sheet.data.get((self.row, self.col))

    @Value2.setter
    def Value2(self, value):
        self.sheet.data[(self.row, self.col)] = value

    @property
    def HasFormula(self):
        value = self.Value2
        return isinstance(value, str) and value.startswith("=")


class FakeSheet:
    def __init__(self, name, rows, *, visible=0, protected=False):
        self.Name = name
        self.data = {}
        self.Visible = visible
        self.ProtectContents = protected
        for row, values in enumerate(rows, start=1):
            for col, value in enumerate(values, start=1):
                self.data[(row, col)] = value
        self.UsedRange = SimpleNamespace(Row=1, Rows=SimpleNamespace(Count=max(1, len(rows))))
        self.Rows = SimpleNamespace(Count=100)
        self.Columns = SimpleNamespace(Count=20)

    def Cells(self, row, col):
        return FakeCell(self, row, col)


class FakeWorkbook:
    def __init__(self, sheets, marker="MODERN_A_L"):
        self.sheets = {sheet.Name: sheet for sheet in sheets}
        self.Name = "FICTIONAL.xlsm"
        self.Application = SimpleNamespace(Run=lambda _: marker)

    def Worksheets(self, name):
        return self.sheets[name]


def _facts_pair():
    source_rows = [list(FACT_HEADERS), ["RID-1", "SID-1", "PID-1", "OLD", "NEW", "2026-12-13", "08:00", "reason", "THERAPIST", "RESTORED"]]
    target_rows = [list(FACT_HEADERS), ["RID-1", "SID-1", "PID-1", "OLD", "NEW", "2026-12-13", "08:00", "reason", "THERAPIST", "ACTIVE"]]
    return FakeWorkbook([FakeSheet("DAILY_REPLACEMENT_FACTS", source_rows, visible=2)]), FakeWorkbook([FakeSheet("DAILY_REPLACEMENT_FACTS", target_rows, visible=2)])


def test_facts_adapter_only_commits_status_and_restores_visibility_on_rollback():
    source, target = _facts_pair()
    adapter = DailyReplacementFactsRestoreAdapter(source, target, ("RID-1",))
    adapter.preflight()
    snapshot = adapter.snapshot_owned_state()
    adapter.commit_owned_state()
    adapter.verify_committed_state()
    sheet = target.sheets["DAILY_REPLACEMENT_FACTS"]
    assert sheet.Cells(2, 10).Value2 == "RESTORED"
    assert sheet.Visible == 2
    adapter.restore_snapshot(snapshot)
    adapter.verify_restored_snapshot(snapshot)
    assert sheet.Cells(2, 10).Value2 == "ACTIVE"


def test_facts_adapter_rejects_identity_mismatch_before_snapshot_or_write():
    source, target = _facts_pair()
    target.sheets["DAILY_REPLACEMENT_FACTS"].Cells(2, 3).Value2 = "OTHER"
    adapter = DailyReplacementFactsRestoreAdapter(source, target, ("RID-1",))
    with pytest.raises(RestoreAdapterPreflightError, match="identity/content mismatch"):
        adapter.preflight()
    assert target.sheets["DAILY_REPLACEMENT_FACTS"].Cells(2, 10).Value2 == "ACTIVE"


def _ledger_pair(schema, *, legacy=False, target_marker=None):
    source_headers = list(schema)
    target_headers = list(schema)
    width = len(schema)
    source_row = [None] * width
    target_row = [None] * width
    source_row[0] = target_row[0] = "CID-1"
    status_col, restored_col, display_col = ((12, 17, 19) if legacy else (10, 11, 12))
    source_row[status_col - 1] = "RESTORED"
    source_row[restored_col - 1] = "2026-12-13T13:00:00"
    source_row[display_col - 1] = target_row[display_col - 1] = 77
    target_row[status_col - 1] = "ACTIVE"
    target_row[restored_col - 1] = None
    source = FakeWorkbook([FakeSheet("DAILY_CHANGE_LEDGER", [source_headers, source_row])], marker="LEGACY_A_S" if legacy else "MODERN_A_L")
    target = FakeWorkbook([FakeSheet("DAILY_CHANGE_LEDGER", [target_headers, target_row])], marker=target_marker or ("LEGACY_A_S" if legacy else "MODERN_A_L"))
    return source, target, status_col, restored_col, display_col


@pytest.mark.parametrize(
    ("schema", "legacy"),
    [(MODERN_LEDGER_HEADERS, False), (LEGACY_DAILY_CHANGE_LEDGER_HEADERS, True)],
)
def test_ledger_adapter_maps_owned_columns_and_preserves_display_row(schema, legacy):
    source, target, status_col, restored_col, display_col = _ledger_pair(schema, legacy=legacy)
    source.sheets["DAILY_CHANGE_LEDGER"].Cells(2, display_col).Value2 = 88
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    adapter.preflight()
    snapshot = adapter.snapshot_owned_state()
    adapter.commit_owned_state()
    adapter.verify_committed_state()
    sheet = target.sheets["DAILY_CHANGE_LEDGER"]
    assert sheet.Cells(2, status_col).Value2 == "RESTORED"
    assert sheet.Cells(2, restored_col).Value2 == "2026-12-13T13:00:00"
    assert sheet.Cells(2, display_col).Value2 == 77
    # The THERAPIST_DAILY renderer may reassign DisplayRow during commit.
    sheet.Cells(2, display_col).Value2 = 99
    adapter.restore_snapshot(snapshot)
    adapter.verify_restored_snapshot(snapshot)
    assert sheet.Cells(2, status_col).Value2 == "ACTIVE"
    assert sheet.Cells(2, display_col).Value2 == 77


def test_ledger_adapter_rejects_renderer_marker_mismatch_before_write():
    source, target, *_ = _ledger_pair(MODERN_LEDGER_HEADERS, target_marker="LEGACY_A_S")
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    with pytest.raises(RestoreAdapterPreflightError, match="marker mismatch"):
        adapter.preflight()
    assert target.sheets["DAILY_CHANGE_LEDGER"].Cells(2, 10).Value2 == "ACTIVE"


def test_ledger_adapter_rejects_mixed_schema_before_write():
    source, target, *_ = _ledger_pair(MODERN_LEDGER_HEADERS)
    target.sheets["DAILY_CHANGE_LEDGER"].Cells(1, 12).Value2 = "WRONG"
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    with pytest.raises(RestoreAdapterPreflightError):
        adapter.preflight()
    assert target.sheets["DAILY_CHANGE_LEDGER"].Cells(2, 10).Value2 == "ACTIVE"


def test_ledger_adapter_rejects_preview_target_row_presence_mismatch():
    source, target, *_ = _ledger_pair(MODERN_LEDGER_HEADERS)
    del source.sheets["DAILY_CHANGE_LEDGER"].data[(2, 1)]
    adapter = DailyChangeLedgerRestoreAdapter(source, target, ("CID-1",))
    with pytest.raises(RestoreAdapterPreflightError, match="row presence differs"):
        adapter.preflight()
    assert target.sheets["DAILY_CHANGE_LEDGER"].Cells(2, 10).Value2 == "ACTIVE"


class FakeStatsMergeArea:
    Address = "$A$1:$C$1"


class FakeStatsFont:
    def __init__(self):
        self.Name = "Calibri"
        self.Size = 11
        self.Bold = False
        self.Underline = 0
        self.Strikethrough = False
        self.Italic = False
        self.Color = 0
        self.ColorIndex = 1


class FakeStatsInterior:
    def __init__(self):
        self.Pattern = -4142
        self.Color = 0
        self.PatternColor = 0


class FakeStatsBorder:
    def __init__(self):
        self.LineStyle = 0
        self.Weight = 0
        self.Color = 0


class FakeStatsCell:
    def __init__(self, sheet, row, column):
        self.sheet, self.row, self.column = sheet, row, column
        self.style = sheet.styles.setdefault(
            (row, column),
            {
                "NumberFormat": "General",
                "WrapText": False,
                "HorizontalAlignment": -4108,
                "VerticalAlignment": -4108,
                "Orientation": 0,
                "ShrinkToFit": False,
                "IndentLevel": 0,
                "ReadingOrder": 0,
                "Locked": True,
                "FormulaHidden": False,
                "Font": FakeStatsFont(),
                "Interior": FakeStatsInterior(),
            },
        )
        self.Font = self.style["Font"]
        self.Interior = self.style["Interior"]

    @property
    def Value2(self):
        return self.sheet.data.get((self.row, self.column))

    @Value2.setter
    def Value2(self, value):
        self.sheet.data[(self.row, self.column)] = value
        self.sheet.formulas.pop((self.row, self.column), None)

    @property
    def Value(self):
        return self.Value2

    @Value.setter
    def Value(self, value):
        self.Value2 = value

    @property
    def Formula(self):
        return self.sheet.formulas.get((self.row, self.column), self.Value2)

    @Formula.setter
    def Formula(self, value):
        self.sheet.formulas[(self.row, self.column)] = value
        self.sheet.data[(self.row, self.column)] = value

    @property
    def HasFormula(self):
        return (self.row, self.column) in self.sheet.formulas

    @property
    def NumberFormat(self):
        return self.style["NumberFormat"]

    @NumberFormat.setter
    def NumberFormat(self, value):
        self.style["NumberFormat"] = value

    @property
    def WrapText(self):
        return self.style["WrapText"]

    @WrapText.setter
    def WrapText(self, value):
        self.style["WrapText"] = value

    @property
    def HorizontalAlignment(self):
        return self.style["HorizontalAlignment"]

    @HorizontalAlignment.setter
    def HorizontalAlignment(self, value):
        self.style["HorizontalAlignment"] = value

    @property
    def VerticalAlignment(self):
        return self.style["VerticalAlignment"]

    @VerticalAlignment.setter
    def VerticalAlignment(self, value):
        self.style["VerticalAlignment"] = value

    @property
    def Orientation(self):
        return self.style["Orientation"]

    @Orientation.setter
    def Orientation(self, value):
        self.style["Orientation"] = value

    @property
    def ShrinkToFit(self):
        return self.style["ShrinkToFit"]

    @ShrinkToFit.setter
    def ShrinkToFit(self, value):
        self.style["ShrinkToFit"] = value

    @property
    def IndentLevel(self):
        return self.style["IndentLevel"]

    @IndentLevel.setter
    def IndentLevel(self, value):
        self.style["IndentLevel"] = value

    @property
    def ReadingOrder(self):
        return self.style["ReadingOrder"]

    @ReadingOrder.setter
    def ReadingOrder(self, value):
        self.style["ReadingOrder"] = value

    @property
    def Locked(self):
        return self.style["Locked"]

    @Locked.setter
    def Locked(self, value):
        self.style["Locked"] = value

    @property
    def FormulaHidden(self):
        return self.style["FormulaHidden"]

    @FormulaHidden.setter
    def FormulaHidden(self, value):
        self.style["FormulaHidden"] = value

    def Borders(self, edge):
        return self.sheet.borders.setdefault((self.row, self.column, edge), FakeStatsBorder())

    def Characters(self, start, length):
        font = self.sheet.char_fonts.setdefault((self.row, self.column, start), FakeStatsFont())
        return SimpleNamespace(Font=font)

    @property
    def MergeCells(self):
        return self.sheet.title_merged and self.row == 1 and self.column in (1, 2, 3)

    @property
    def MergeArea(self):
        return FakeStatsMergeArea()


class FakeStatsColumn:
    def __init__(self, sheet, key):
        self.sheet, self.key = sheet, key

    @property
    def ColumnWidth(self):
        return self.sheet.widths[self.key]

    @ColumnWidth.setter
    def ColumnWidth(self, value):
        self.sheet.widths[self.key] = float(value)


class FakeStatsRange:
    def __init__(self, sheet, address):
        self.sheet, self.address = sheet, address

    def _bounds(self):
        import re
        match = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", self.address.upper())
        if match:
            def col_number(value):
                total = 0
                for char in value:
                    total = total * 26 + ord(char) - 64
                return total
            r1, c1 = int(match.group(2)), col_number(match.group(1))
            r2 = int(match.group(4) or r1)
            c2 = col_number(match.group(3) or match.group(1))
            return r1, c1, r2, c2
        if self.address.upper() == "A:C":
            return 1, 1, max(self.sheet.max_row, 13), 3
        raise AssertionError(f"Unsupported fake stats range: {self.address}")

    @property
    def Value(self):
        return self.sheet.Cells(1, 1).Value2

    @property
    def MergeCells(self):
        return self.sheet.title_merged

    @property
    def MergeArea(self):
        return FakeStatsMergeArea()

    def Find(self, **kwargs):
        rows = [
            row for (row, column), value in self.sheet.data.items()
            if 1 <= column <= 3 and value not in (None, "")
        ]
        return SimpleNamespace(Row=max(rows)) if rows else None

    def UnMerge(self):
        self.sheet.title_merged = False

    def Clear(self):
        r1, c1, r2, c2 = self._bounds()
        for key in list(self.sheet.data):
            row, column = key
            if r1 <= row <= r2 and c1 <= column <= c2:
                self.sheet.data.pop(key, None)
        if c1 <= 1 and c2 >= 3 and r1 <= 1 <= r2:
            self.sheet.title_merged = False
        for key in list(self.sheet.styles):
            row, column = key
            if r1 <= row <= r2 and c1 <= column <= c2:
                self.sheet.styles.pop(key, None)
        for key in list(self.sheet.borders):
            row, column, _edge = key
            if r1 <= row <= r2 and c1 <= column <= c2:
                self.sheet.borders.pop(key, None)
        for key in list(self.sheet.char_fonts):
            row, column, _start = key
            if r1 <= row <= r2 and c1 <= column <= c2:
                self.sheet.char_fonts.pop(key, None)

    def Merge(self):
        self.sheet.title_merged = True

    def Copy(self, destination):
        r1, c1, r2, c2 = self._bounds()
        for row in range(r1, r2 + 1):
            for column in range(c1, c2 + 1):
                destination.sheet.Cells(row, column).Value2 = self.sheet.Cells(row, column).Value2
        if r1 == 1 and c1 == 1 and c2 >= 3 and self.sheet.title_merged:
            destination.sheet.title_merged = True


class FakeStatsSheet:
    def __init__(self, rows, *, widths=None, merged=True):
        self.Name = "DAILY_STATISTICS"
        self.data = {}
        self.formulas = {}
        self.styles = {}
        self.borders = {}
        self.char_fonts = {}
        self.title_merged = merged
        self.widths = dict(widths or {"A": 24.0, "B": 34.0, "C": 18.0})
        for row, values in enumerate(rows, start=1):
            for column, value in enumerate(values, start=1):
                self.data[(row, column)] = value
        self.ProtectContents = False
        self.ListObjects = SimpleNamespace(Count=0)
        self.Shapes = SimpleNamespace(Count=0)

    @property
    def max_row(self):
        return max((row for row, _column in self.data), default=1)

    def Cells(self, row, column):
        return FakeStatsCell(self, row, column)

    def Range(self, address):
        return FakeStatsRange(self, address)

    def Columns(self, column):
        return FakeStatsColumn(self, column)


class FakeStatsWorkbookCollection:
    def Add(self):
        sheet = FakeStatsSheet([])
        workbook = FakeStatsWorkbook([sheet], self.app)
        self.app.created.append(workbook)
        return workbook


class FakeStatsApplication:
    def __init__(self):
        self.created = []
        self.Workbooks = FakeStatsWorkbookCollection()
        self.Workbooks.app = self


class FakeStatsWorkbook:
    def __init__(self, sheets, app):
        self.sheets = {sheet.Name: sheet for sheet in sheets}
        self.Application = app

    def Worksheets(self, name_or_index):
        if isinstance(name_or_index, int):
            return list(self.sheets.values())[name_or_index - 1]
        return self.sheets[name_or_index]

    def Close(self, SaveChanges=False):
        self.closed = True


def _stats_rows():
    return [
        ["ΗΜΕΡΗΣΙΑ ΣΤΑΤΙΣΤΙΚΑ ΘΕΡΑΠΕΙΩΝ", None, None],
        [None, None, None],
        ["Δείκτης", "Περιγραφή", "Τιμή"],
        ["date", "Ημερομηνία", "13/12/2026"],
        ["scheduled", "Προγραμματισμένες συνεδρίες", 10],
        ["performed", "Πραγματοποιήθηκαν", 9],
        ["replaced", "Με ανακατανομή", 1],
        ["patient_absent", "Απουσία ασθενούς", 0],
        ["department_postponed", "Αναβολή τμήματος", 0],
        ["patient_no_show", "Δεν προσήλθε", 0],
        ["treatment_suspended", "Αναστολή θεραπείας", 0],
        ["unresolved", "Ορφανοί χωρίς τελική απόφαση", 0],
        ["finalized", "Ημέρα οριστικοποιημένη", "ΝΑΙ"],
    ]


def test_daily_statistics_adapter_commits_a_c_only_and_can_restore_snapshot():
    from rehab_excel.daily_restore_sheet_adapters import DailyStatisticsRestoreAdapter

    app = FakeStatsApplication()
    source_sheet = FakeStatsSheet(_stats_rows())
    target_rows = _stats_rows()
    target_rows[4][2] = 7
    target_rows.append(["STALE", "OLD", "ROW"])
    target_sheet = FakeStatsSheet(target_rows, widths={"A": 30.0, "B": 40.0, "C": 20.0})
    source = FakeStatsWorkbook([source_sheet], app)
    target = FakeStatsWorkbook([target_sheet], app)

    adapter = DailyStatisticsRestoreAdapter(source, target)
    adapter.preflight()
    snapshot = adapter.snapshot_owned_state()
    adapter.commit_owned_state()
    adapter.verify_committed_state()
    assert target_sheet.Cells(5, 3).Value2 == 10
    assert target_sheet.Cells(6, 3).Value2 == 9
    assert target_sheet.Cells(14, 1).Value2 is None
    assert target_sheet.widths == source_sheet.widths

    adapter.restore_snapshot(snapshot)
    adapter.verify_restored_snapshot(snapshot)
    assert target_sheet.Cells(5, 3).Value2 == 7
    assert target_sheet.Cells(14, 1).Value2 == "STALE"
    assert target_sheet.widths == {"A": 30.0, "B": 40.0, "C": 20.0}
    adapter.release_snapshot(snapshot)
    assert app.created == []


def test_daily_statistics_adapter_rejects_wrong_report_identity_before_snapshot():
    from rehab_excel.daily_restore_sheet_adapters import (
        DailyStatisticsRestoreAdapter,
        RestoreAdapterPreflightError,
    )

    app = FakeStatsApplication()
    source = FakeStatsWorkbook([FakeStatsSheet(_stats_rows())], app)
    wrong = _stats_rows()
    wrong[0][0] = "OTHER REPORT"
    target = FakeStatsWorkbook([FakeStatsSheet(wrong)], app)
    adapter = DailyStatisticsRestoreAdapter(source, target)
    with pytest.raises(RestoreAdapterPreflightError, match="title identity mismatch"):
        adapter.preflight()
    assert not app.created


class FakeMasterCell:
    def __init__(self, sheet, row, column):
        self.sheet, self.row, self.column = sheet, row, column

    @property
    def Formula(self):
        return self.sheet.formulas.get((self.row, self.column), self.sheet.values.get((self.row, self.column)))

    @property
    def Value(self):
        return self.sheet.values.get((self.row, self.column))


class FakeMasterSheet:
    def __init__(self, formulas, values):
        self.formulas = formulas
        self.values = values

    def Cells(self, row, column):
        return FakeMasterCell(self, row, column)


def test_master_adapter_verifies_rendered_doctor_identity_without_expect_formula_in_c():
    from rehab_excel.daily_restore_sheet_adapters import MasterScheduleRestoreAdapter
    from rehab_excel.master_projection import MasterProjectionRow

    adapter = MasterScheduleRestoreAdapter.__new__(MasterScheduleRestoreAdapter)
    adapter.header_row = 1
    adapter.total_columns = 11
    adapter.clear_last_row = 3
    adapter._templates = {
        1: "=PATIENT_PLANNER!D2",
        2: "=PATIENT_PLANNER!B2",
        3: "=PATIENT_PLANNER!C2",
        4: "=PATIENT_PLANNER!F2",
        11: "=PATIENT_PLANNER!E2",
    }
    adapter.projection = (
        MasterProjectionRow(
            target_row=2,
            planner_row=4,
            patient_id="P-4",
            room="A01",
            display_name="FICTIONAL PATIENT",
            infectious=False,
            status="ACTIVE",
            responsible_doctor="FICTIONAL DOCTOR",
        ),
    )
    formulas = {
        (2, 1): "=PATIENT_PLANNER!D4",
        (2, 2): "=PATIENT_PLANNER!B4",
        (2, 4): "=PATIENT_PLANNER!F4",
        (2, 11): "=PATIENT_PLANNER!E4",
    }
    values = {(2, 3): "FICTIONAL PATIENT\n✚ FICTIONAL DOCTOR"}
    adapter._verify_projection_on_sheet(FakeMasterSheet(formulas, values))


def test_master_adapter_rejects_noncontiguous_projection_rows():
    from rehab_excel.daily_restore_sheet_adapters import (
        MasterScheduleRestoreAdapter,
        RestoreAdapterPreflightError,
    )
    from rehab_excel.master_projection import MasterProjectionRow

    rows = (
        MasterProjectionRow(2, 3, "P-1", "A01", "ONE", False, "ACTIVE"),
        MasterProjectionRow(4, 4, "P-2", "A02", "TWO", False, "ACTIVE"),
    )
    with pytest.raises(RestoreAdapterPreflightError, match="unique and contiguous"):
        MasterScheduleRestoreAdapter._validate_projection_rows(1, rows)


class FakePlannerCell:
    def __init__(self, value=None, last_column=1):
        self.Value = value
        self.Column = last_column

    def End(self, direction):
        if direction != -4159:
            raise AssertionError("Unexpected planner header End direction")
        return self


class FakePlannerSheet:
    def __init__(self, rows):
        self.rows = rows
        self.Columns = SimpleNamespace(Count=12)

    def Cells(self, row, column):
        if row == 1 and column == self.Columns.Count:
            last = max(
                (index for index, value in enumerate(self.rows[0], start=1) if value not in (None, "")),
                default=1,
            )
            return FakePlannerCell(last_column=last)
        values = self.rows[row - 1] if row - 1 < len(self.rows) else ()
        value = values[column - 1] if column - 1 < len(values) else None
        return FakePlannerCell(value=value, last_column=column)


class FakePlannerWorkbook:
    def __init__(self, sheet):
        self.sheet = sheet

    def Worksheets(self, name):
        if name != "PATIENT_PLANNER":
            raise KeyError(name)
        return self.sheet


def test_master_planner_identity_is_checked_for_eleven_column_schema_too():
    from types import SimpleNamespace

    source = FakePlannerWorkbook(
        FakePlannerSheet([["PatientID", "Θάλαμος"], ["P-1", "A01"]])
    )
    target = FakePlannerWorkbook(
        FakePlannerSheet([["PatientID", "Θάλαμος"], ["P-1", "A01"]])
    )
    projection = (SimpleNamespace(planner_row=2, patient_id="P-1"),)

    source_sheet, target_sheet = MasterScheduleRestoreAdapter._validate_planner_identity(
        source, target, projection
    )
    assert source_sheet is source.sheet
    assert target_sheet is target.sheet

    mismatched_target = FakePlannerWorkbook(
        FakePlannerSheet([["PatientID", "Θάλαμος"], ["P-2", "A01"]])
    )
    with pytest.raises(RestoreAdapterPreflightError, match="row identity mismatch"):
        MasterScheduleRestoreAdapter._validate_planner_identity(
            source, mismatched_target, projection
        )


def test_therapist_adapter_binds_manifest_patches_to_preview_and_both_renderers():
    import inspect

    preflight = inspect.getsource(TherapistDailyRestoreAdapter.preflight)
    verify = inspect.getsource(TherapistDailyRestoreAdapter.verify_committed_state)

    assert "source_cell.Value2 != patch.value" in preflight
    assert "source_cell.Value2 not in (None, \"\")" in preflight
    assert "source_cell.Value2 != cell.Value2" in preflight
    assert "self._verify_embedded_renderer(self.source_workbook)" in preflight
    assert "self._verify_embedded_renderer(self.target_workbook)" in preflight
    assert "self._expected_patch_cells" in verify
    assert "self._cell_matches(self.target.Range(address), expected_snapshot)" in verify


def test_therapist_panel_adapter_supports_replacement_fact_restore_controls():
    assert "replacement" in TherapistDailyRestoreAdapter._SUPPORTED_RESTORE_TYPES


def test_restore_adapter_module_imports_path_for_therapist_preflight():
    from pathlib import Path as StandardPath

    import rehab_excel.daily_restore_sheet_adapters as restore_adapters

    assert restore_adapters.Path is StandardPath
    assert restore_adapters.Path("preview.xlsm").name == "preview.xlsm"


def test_therapist_owned_ledger_controls_accept_workbook_qualified_excel_actions():
    qualified = "'FICTIONAL_RESTORE_TEMPLATE.xlsm'!RestoreDailyChangeRow"
    row_restore = (
        "ekaLedger_Restore_2", 8, qualified, "$G$23", 23,
        10.0, 20.0, 30.0, 15.0, 2, 1, 0, None, "Επαναφορά",
    )
    bulk_restore = (
        "ekaLedger_RestoreSelected", 8,
        "'FICTIONAL_RESTORE_TEMPLATE.xlsm'!RestoreSelectedDailyChanges",
        "$G$25", 25, 10.0, 20.0, 30.0, 15.0, 2, 1, 0, None, "Επιλεγμένα",
    )
    checkbox = (
        "ekaLedger_Select_2", 8, "", "$A$23", 23,
        10.0, 20.0, 15.0, 15.0, 2, 1, 1, 1, "",
    )

    assert TherapistDailyRestoreAdapter._is_owned_shape(row_restore)
    assert TherapistDailyRestoreAdapter._is_owned_shape(bulk_restore)
    assert TherapistDailyRestoreAdapter._is_owned_shape(checkbox)
    assert not TherapistDailyRestoreAdapter._is_owned_shape(
        row_restore[:2] + ("'FICTIONAL_RESTORE_TEMPLATE.xlsm'!ForeignMacro",) + row_restore[3:]
    )


def test_therapist_control_contract_normalizes_workbook_qualified_action_names():
    assert TherapistDailyRestoreAdapter._macro_action_name(
        "'FICTIONAL_RESTORE_TEMPLATE.xlsm'!RestoreDailyChangeRow"
    ) == "RestoreDailyChangeRow"
    assert TherapistDailyRestoreAdapter._macro_action_name("RestoreDailyChangeRow") == "RestoreDailyChangeRow"


def test_cell_snapshot_match_uses_resolved_font_color_not_excel_palette_alias(monkeypatch):
    from dataclasses import replace
    from rehab_excel.daily_restore_sheet_adapters import (
        CellVisualSnapshot,
        TherapistDailyRestoreAdapter,
    )

    snapshot = CellVisualSnapshot(
        formula="title", has_formula=False, value="title",
        number_format="General", wrap_text=False,
        horizontal_alignment=1, vertical_alignment=1, orientation=0,
        shrink_to_fit=False, indent_level=0, reading_order=0,
        locked=True, formula_hidden=False, font_name="Calibri",
        font_size=11, font_bold=True, font_underline=0,
        font_strikethrough=False, font_italic=False,
        font_color=0, font_color_index=1,
        interior_pattern=-4142, interior_color=0,
        interior_pattern_color=0, borders=(), character_fonts=(),
    )
    equivalent = replace(snapshot, font_color_index=-4105)
    monkeypatch.setattr(
        TherapistDailyRestoreAdapter,
        "_snapshot_cell",
        classmethod(lambda cls, cell: equivalent),
    )

    assert TherapistDailyRestoreAdapter._cell_matches(object(), snapshot)

    different_rgb = replace(equivalent, font_color=255)
    monkeypatch.setattr(
        TherapistDailyRestoreAdapter,
        "_snapshot_cell",
        classmethod(lambda cls, cell: different_rgb),
    )
    assert not TherapistDailyRestoreAdapter._cell_matches(object(), snapshot)

    palette_only_snapshot = replace(snapshot, font_color=None)
    palette_only_current = replace(equivalent, font_color=None)
    monkeypatch.setattr(
        TherapistDailyRestoreAdapter,
        "_snapshot_cell",
        classmethod(lambda cls, cell: palette_only_current),
    )
    assert not TherapistDailyRestoreAdapter._cell_matches(object(), palette_only_snapshot)


def test_restore_cell_sets_interior_pattern_after_colors_to_preserve_no_fill():
    from types import SimpleNamespace
    from rehab_excel.daily_restore_sheet_adapters import (
        CellVisualSnapshot,
        TherapistDailyRestoreAdapter,
    )

    writes = []

    class RecordingObject:
        def __init__(self, prefix):
            object.__setattr__(self, "_prefix", prefix)

        def __setattr__(self, name, value):
            if name != "_prefix":
                writes.append((self._prefix, name, value))
            object.__setattr__(self, name, value)

    class RecordingCell(RecordingObject):
        def __init__(self):
            super().__init__("cell")
            object.__setattr__(self, "Font", RecordingObject("font"))
            object.__setattr__(self, "Interior", RecordingObject("interior"))

    snapshot = CellVisualSnapshot(
        formula=None, has_formula=False, value=None,
        number_format="General", wrap_text=False,
        horizontal_alignment=1, vertical_alignment=-4107, orientation=0,
        shrink_to_fit=False, indent_level=0, reading_order=0,
        locked=True, formula_hidden=False, font_name="Aptos Narrow",
        font_size=11, font_bold=False, font_underline=-4142,
        font_strikethrough=False, font_italic=False,
        font_color=0, font_color_index=1,
        interior_pattern=-4142, interior_color=16777215,
        interior_pattern_color=0, borders=(), character_fonts=(),
    )
    cell = RecordingCell()

    TherapistDailyRestoreAdapter._restore_cell(cell, snapshot)

    interior_writes = [entry for entry in writes if entry[0] == "interior"]
    assert interior_writes == [
        ("interior", "Color", 16777215),
        ("interior", "PatternColor", 0),
        ("interior", "Pattern", -4142),
    ]


def test_restore_cell_sets_border_line_style_after_weight_and_color():
    from rehab_excel.daily_restore_sheet_adapters import (
        CellVisualSnapshot,
        TherapistDailyRestoreAdapter,
    )

    writes = []

    class RecordingObject:
        def __init__(self, prefix):
            object.__setattr__(self, "_prefix", prefix)

        def __setattr__(self, name, value):
            if name != "_prefix":
                writes.append((self._prefix, name, value))
            object.__setattr__(self, name, value)

    class RecordingCell(RecordingObject):
        def __init__(self):
            super().__init__("cell")
            object.__setattr__(self, "Font", RecordingObject("font"))
            object.__setattr__(self, "Interior", RecordingObject("interior"))
            object.__setattr__(self, "_borders", {})

        def Borders(self, edge):
            if edge not in self._borders:
                self._borders[edge] = RecordingObject(f"border_{edge}")
            return self._borders[edge]

    snapshot = CellVisualSnapshot(
        formula=None, has_formula=False, value=None,
        number_format="General", wrap_text=False,
        horizontal_alignment=1, vertical_alignment=-4107, orientation=0,
        shrink_to_fit=False, indent_level=0, reading_order=0,
        locked=True, formula_hidden=False, font_name="Aptos Narrow",
        font_size=11, font_bold=False, font_underline=-4142,
        font_strikethrough=False, font_italic=False,
        font_color=0, font_color_index=1,
        interior_pattern=-4142, interior_color=16777215,
        interior_pattern_color=0,
        borders=(
            (7, -4142, 2, 0),
            (8, -4142, 2, 0),
            (9, -4142, 2, 0),
            (10, -4142, 2, 0),
        ),
        character_fonts=(),
    )
    TherapistDailyRestoreAdapter._restore_cell(RecordingCell(), snapshot)

    for edge in (7, 8, 9, 10):
        prefix = f"border_{edge}"
        assert [entry for entry in writes if entry[0] == prefix] == [
            (prefix, "Weight", 2),
            (prefix, "Color", 0),
            (prefix, "LineStyle", -4142),
        ]


def test_therapist_panel_rollback_uses_same_strict_visual_match_as_patch_cells():
    import inspect
    from dataclasses import replace
    from rehab_excel.daily_restore_sheet_adapters import (
        CellVisualSnapshot,
        TherapistDailyRestoreAdapter,
    )

    original = CellVisualSnapshot(
        formula=None, has_formula=False, value="Αλλαγές ημέρας",
        number_format="General", wrap_text=False,
        horizontal_alignment=1, vertical_alignment=-4107, orientation=0,
        shrink_to_fit=False, indent_level=0, reading_order=0,
        locked=True, formula_hidden=False, font_name="Aptos Narrow",
        font_size=11, font_bold=False, font_underline=-4142,
        font_strikethrough=False, font_italic=False,
        font_color=0, font_color_index=1,
        interior_pattern=-4142, interior_color=16777215,
        interior_pattern_color=0,
        borders=((7, -4142, 2, 0), (8, -4142, 2, 0)),
        character_fonts=((False, False, 0, False),),
    )
    matcher = TherapistDailyRestoreAdapter._snapshots_match
    automatic_index = replace(original, font_color_index=-4105)
    assert matcher(automatic_index, original)
    assert matcher(original, automatic_index)
    assert not matcher(replace(automatic_index, font_color=255), original)
    assert not matcher(replace(automatic_index, value="WRONG"), original)
    assert not matcher(
        replace(automatic_index, borders=((7, 1, 2, 0), (8, -4142, 2, 0))),
        original,
    )
    assert not matcher(
        replace(automatic_index, character_fonts=((False, True, 0, False),)),
        original,
    )
    no_resolved_color = replace(original, font_color=None)
    assert not matcher(
        replace(no_resolved_color, font_color_index=-4105),
        no_resolved_color,
    )

    code = inspect.getsource(TherapistDailyRestoreAdapter.verify_restored_snapshot)
    assert "len(current_panel.panel_cells) != len(snapshot.panel.panel_cells)" in code
    assert "(row, column) != (expected_row, expected_column)" in code
    assert "self._snapshots_match(current_cell, expected_cell)" in code
    assert "current_panel.panel_cells != snapshot.panel.panel_cells" not in code
