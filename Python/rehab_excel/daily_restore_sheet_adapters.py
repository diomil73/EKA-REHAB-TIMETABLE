from __future__ import annotations

from dataclasses import dataclass
from typing import Callable
import re

from rehab_excel.master_projection import MasterProjectionRow, remap_master_formula
from rehab_excel.master_projection_writer import (
    Win32ComMasterProjectionBackend,
    _PSYCHOLOGY_HEADERS,
    _build_psychology_display,
    _header_column,
    _patient_id_text,
)

from rehab_excel.daily_replacement_facts import (
    HEADERS as REPLACEMENT_FACT_HEADERS,
    RESTORED_STATUS,
)
from tools.restore_daily_replacement_fact import (
    DailyChangeLedgerSchema,
    AuthoritativeDailyRestoreError,
    classify_daily_change_ledger_headers,
)


class RestoreAdapterPreflightError(RuntimeError):
    """Raised when a production Restore sheet is not safe to synchronize."""


def _worksheet(workbook, name: str):
    try:
        return workbook.Worksheets(name)
    except Exception as exc:
        raise RestoreAdapterPreflightError(f"Missing required sheet {name}") from exc


def _value(sheet, row: int, column: int):
    return sheet.Cells(row, column).Value2


def _has_formula(sheet, row: int, column: int) -> bool:
    return bool(sheet.Cells(row, column).HasFormula)


def _last_used_row(sheet) -> int:
    used = sheet.UsedRange
    return max(1, int(used.Row) + int(used.Rows.Count) - 1)


def _headers(sheet, width: int) -> tuple[str, ...]:
    return tuple(str(_value(sheet, 1, col) or "").strip() for col in range(1, width + 1))


def _selected_rows(sheet, selected_ids: tuple[str, ...]) -> dict[str, int]:
    wanted = set(selected_ids)
    found: dict[str, list[int]] = {item: [] for item in wanted}
    for row in range(2, _last_used_row(sheet) + 1):
        key = str(_value(sheet, row, 1) or "").strip()
        if key in found:
            found[key].append(row)
    duplicates = [key for key, rows in found.items() if len(rows) > 1]
    if duplicates:
        raise RestoreAdapterPreflightError(f"Duplicate selected identifiers: {duplicates!r}")
    return {key: rows[0] for key, rows in found.items() if rows}


def _require_unprotected(sheet, name: str) -> None:
    if bool(sheet.ProtectContents):
        raise RestoreAdapterPreflightError(
            f"{name} is protected; integrated Restore adapter has no approved protection transition"
        )


@dataclass(frozen=True)
class FactsSnapshot:
    statuses: tuple[tuple[int, object], ...]
    visibility: int


class DailyReplacementFactsRestoreAdapter:
    """Synchronize only selected replacement-fact J/Status cells."""

    sheet_name = "DAILY_REPLACEMENT_FACTS"

    def __init__(self, source_workbook, target_workbook, replacement_ids: tuple[str, ...]):
        self.source_workbook = source_workbook
        self.target_workbook = target_workbook
        self.replacement_ids = tuple(dict.fromkeys(str(item).strip() for item in replacement_ids if str(item).strip()))
        self.source = None
        self.target = None
        self._rows: tuple[tuple[int, int], ...] = ()

    def preflight(self) -> None:
        if not self.replacement_ids:
            raise RestoreAdapterPreflightError("No replacement IDs supplied to facts adapter")
        self.source = _worksheet(self.source_workbook, self.sheet_name)
        self.target = _worksheet(self.target_workbook, self.sheet_name)
        _require_unprotected(self.target, self.sheet_name)
        if _headers(self.source, len(REPLACEMENT_FACT_HEADERS)) != REPLACEMENT_FACT_HEADERS:
            raise RestoreAdapterPreflightError("Preview replacement-facts A:J headers mismatch")
        if _headers(self.target, len(REPLACEMENT_FACT_HEADERS)) != REPLACEMENT_FACT_HEADERS:
            raise RestoreAdapterPreflightError("Target replacement-facts A:J headers mismatch")

        source_rows = _selected_rows(self.source, self.replacement_ids)
        target_rows = _selected_rows(self.target, self.replacement_ids)
        missing = [key for key in self.replacement_ids if key not in source_rows or key not in target_rows]
        if missing:
            raise RestoreAdapterPreflightError(f"Missing selected replacement fact IDs: {missing!r}")

        pairs: list[tuple[int, int]] = []
        for replacement_id in self.replacement_ids:
            source_row, target_row = source_rows[replacement_id], target_rows[replacement_id]
            for column in range(1, 10):
                if _value(self.source, source_row, column) != _value(self.target, target_row, column):
                    raise RestoreAdapterPreflightError(
                        f"Replacement fact identity/content mismatch for {replacement_id!r}, column {column}"
                    )
            if _has_formula(self.source, source_row, 10) or _has_formula(self.target, target_row, 10):
                raise RestoreAdapterPreflightError(f"Formula found in owned Status cell for {replacement_id!r}")
            source_status = str(_value(self.source, source_row, 10) or "").strip().upper()
            target_status = str(_value(self.target, target_row, 10) or "ACTIVE").strip().upper()
            if source_status != RESTORED_STATUS or target_status != "ACTIVE":
                raise RestoreAdapterPreflightError(
                    f"Unexpected replacement fact status for {replacement_id!r}: preview={source_status!r}, target={target_status!r}"
                )
            pairs.append((source_row, target_row))
        self._rows = tuple(pairs)

    def snapshot_owned_state(self) -> FactsSnapshot:
        if self.target is None or not self._rows:
            raise RestoreAdapterPreflightError("Facts adapter must preflight before snapshot")
        return FactsSnapshot(
            statuses=tuple((target_row, _value(self.target, target_row, 10)) for _, target_row in self._rows),
            visibility=int(self.target.Visible),
        )

    def commit_owned_state(self) -> None:
        if self.source is None or self.target is None or not self._rows:
            raise RestoreAdapterPreflightError("Facts adapter must preflight before commit")
        for source_row, target_row in self._rows:
            self.target.Cells(target_row, 10).Value2 = _value(self.source, source_row, 10)
        self.target.Visible = 2  # xlSheetVeryHidden, matching the authoritative facts worker.

    def verify_committed_state(self) -> None:
        if self.source is None or self.target is None:
            raise RestoreAdapterPreflightError("Facts adapter must preflight before verification")
        for source_row, target_row in self._rows:
            if _value(self.target, target_row, 10) != _value(self.source, source_row, 10):
                raise RestoreAdapterPreflightError(f"Replacement-facts Status verification failed at row {target_row}")
        if int(self.target.Visible) != 2:
            raise RestoreAdapterPreflightError("Replacement-facts sheet did not remain VeryHidden")

    def restore_snapshot(self, snapshot: FactsSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("Facts adapter must preflight before rollback")
        for row, value in snapshot.statuses:
            self.target.Cells(row, 10).Value2 = value
        self.target.Visible = snapshot.visibility

    def verify_restored_snapshot(self, snapshot: FactsSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("Facts adapter must preflight before rollback verification")
        actual = tuple((row, _value(self.target, row, 10)) for row, _ in snapshot.statuses)
        if actual != snapshot.statuses or int(self.target.Visible) != snapshot.visibility:
            raise RestoreAdapterPreflightError("Replacement-facts rollback verification failed")


@dataclass(frozen=True)
class LedgerSnapshot:
    cells: tuple[tuple[int, int, object], ...]
    display_rows: tuple[tuple[int, object], ...]


class DailyChangeLedgerRestoreAdapter:
    """Synchronize only schema-mapped Status/RestoredAt cells; preserve DisplayRow."""

    sheet_name = "DAILY_CHANGE_LEDGER"

    def __init__(
        self,
        source_workbook,
        target_workbook,
        replacement_ids: tuple[str, ...],
        *,
        marker_reader: Callable[[object], str] | None = None,
    ):
        self.source_workbook = source_workbook
        self.target_workbook = target_workbook
        self.replacement_ids = tuple(dict.fromkeys(str(item).strip() for item in replacement_ids if str(item).strip()))
        self.marker_reader = marker_reader or self._read_marker
        self.source = None
        self.target = None
        self.schema: DailyChangeLedgerSchema | None = None
        self._rows: tuple[tuple[int, int], ...] = ()
        self._all_ledger_rows: tuple[int, ...] = ()

    @staticmethod
    def _read_marker(workbook) -> str:
        try:
            return str(workbook.Application.Run(
                f"'{workbook.Name}'!DailyChangeLedgerSchemaVersion"
            )).strip()
        except Exception as exc:
            raise RestoreAdapterPreflightError(
                "Embedded DailyChangeLedgerSchemaVersion marker is missing or unreadable"
            ) from exc

    @staticmethod
    def _classify(sheet) -> DailyChangeLedgerSchema:
        last_column = int(sheet.Cells(1, sheet.Columns.Count).End(-4159).Column)
        actual = tuple(_value(sheet, 1, col) for col in range(1, last_column + 1))
        try:
            return classify_daily_change_ledger_headers(actual)
        except AuthoritativeDailyRestoreError as exc:
            raise RestoreAdapterPreflightError(str(exc)) from exc

    def preflight(self) -> None:
        if not self.replacement_ids:
            raise RestoreAdapterPreflightError("No replacement IDs supplied to ledger adapter")
        self.source = _worksheet(self.source_workbook, self.sheet_name)
        self.target = _worksheet(self.target_workbook, self.sheet_name)
        _require_unprotected(self.target, self.sheet_name)
        source_schema = self._classify(self.source)
        target_schema = self._classify(self.target)
        if source_schema != target_schema:
            raise RestoreAdapterPreflightError("Preview and target ledger schemas differ")
        self.schema = target_schema

        expected_marker = self.schema.name
        source_marker = self.marker_reader(self.source_workbook)
        target_marker = self.marker_reader(self.target_workbook)
        if source_marker != expected_marker or target_marker != expected_marker:
            raise RestoreAdapterPreflightError(
                f"Ledger VBA marker mismatch: schema={expected_marker}, preview={source_marker}, target={target_marker}"
            )

        source_rows = _selected_rows(self.source, self.replacement_ids)
        target_rows = _selected_rows(self.target, self.replacement_ids)
        self._all_ledger_rows = tuple(
            row
            for row in range(2, _last_used_row(self.target) + 1)
            if str(_value(self.target, row, 1) or "").strip()
        )
        pairs: list[tuple[int, int]] = []
        for change_id in self.replacement_ids:
            source_row = source_rows.get(change_id)
            target_row = target_rows.get(change_id)
            if source_row is None and target_row is None:
                # The authoritative backend permits an ID with no ledger history.
                continue
            if source_row is None or target_row is None:
                raise RestoreAdapterPreflightError(
                    f"Preview/target ledger row presence differs for {change_id!r}"
                )
            for column in range(1, self.schema.display_row_column + 1):
                if column in (
                    self.schema.status_column,
                    self.schema.restored_at_column,
                    self.schema.display_row_column,
                ):
                    continue
                if _value(self.source, source_row, column) != _value(self.target, target_row, column):
                    raise RestoreAdapterPreflightError(
                        f"Ledger immutable field mismatch for {change_id!r}, column {column}"
                    )
            for column in (self.schema.status_column, self.schema.restored_at_column):
                if _has_formula(self.source, source_row, column) or _has_formula(self.target, target_row, column):
                    raise RestoreAdapterPreflightError(
                        f"Formula found in ledger-owned cell for {change_id!r}, column {column}"
                    )
            source_status = str(_value(self.source, source_row, self.schema.status_column) or "").strip().upper()
            target_status = str(_value(self.target, target_row, self.schema.status_column) or "ACTIVE").strip().upper()
            source_restored_at = _value(self.source, source_row, self.schema.restored_at_column)
            if source_status != RESTORED_STATUS or target_status != "ACTIVE" or source_restored_at in (None, ""):
                raise RestoreAdapterPreflightError(
                    f"Unexpected ledger state for {change_id!r}: preview status/time or target ACTIVE state invalid"
                )
            pairs.append((source_row, target_row))
        self._rows = tuple(pairs)

    def snapshot_owned_state(self) -> LedgerSnapshot:
        if self.target is None or self.schema is None:
            raise RestoreAdapterPreflightError("Ledger adapter must preflight before snapshot")
        return LedgerSnapshot(
            cells=tuple(
                (target_row, column, _value(self.target, target_row, column))
                for _, target_row in self._rows
                for column in (self.schema.status_column, self.schema.restored_at_column)
            ),
            display_rows=tuple(
                (row, _value(self.target, row, self.schema.display_row_column))
                for row in self._all_ledger_rows
            ),
        )

    def commit_owned_state(self) -> None:
        if self.source is None or self.target is None or self.schema is None:
            raise RestoreAdapterPreflightError("Ledger adapter must preflight before commit")
        for source_row, target_row in self._rows:
            for column in (self.schema.status_column, self.schema.restored_at_column):
                self.target.Cells(target_row, column).Value2 = _value(self.source, source_row, column)

    def verify_committed_state(self) -> None:
        if self.source is None or self.target is None or self.schema is None:
            raise RestoreAdapterPreflightError("Ledger adapter must preflight before verification")
        for source_row, target_row in self._rows:
            for column in (self.schema.status_column, self.schema.restored_at_column):
                if _value(self.target, target_row, column) != _value(self.source, source_row, column):
                    raise RestoreAdapterPreflightError(
                        f"Ledger owned-cell verification failed at row {target_row}, column {column}"
                    )

    def restore_snapshot(self, snapshot: LedgerSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("Ledger adapter must preflight before rollback")
        for row, column, value in snapshot.cells:
            self.target.Cells(row, column).Value2 = value
        if self.schema is None:
            raise RestoreAdapterPreflightError("Ledger adapter schema unavailable during rollback")
        for row, value in snapshot.display_rows:
            self.target.Cells(row, self.schema.display_row_column).Value2 = value

    def verify_restored_snapshot(self, snapshot: LedgerSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("Ledger adapter must preflight before rollback verification")
        actual = tuple(
            (row, column, _value(self.target, row, column))
            for row, column, _ in snapshot.cells
        )
        display_rows = tuple(
            (row, _value(self.target, row, self.schema.display_row_column))
            for row, _ in snapshot.display_rows
        )
        if actual != snapshot.cells or display_rows != snapshot.display_rows:
            raise RestoreAdapterPreflightError("Ledger rollback verification failed")


@dataclass(frozen=True)
class DailyStatisticsSnapshot:
    backup_workbook: object
    backup_sheet: object
    target_last_row: int
    clear_last_row: int
    column_widths: tuple[float, float, float]


class DailyStatisticsRestoreAdapter:
    """Replace only the title-identified DAILY_STATISTICS A:C report."""

    sheet_name = "DAILY_STATISTICS"
    _headers = ("Δείκτης", "Περιγραφή", "Τιμή")
    _keys = (
        "date",
        "scheduled",
        "performed",
        "replaced",
        "patient_absent",
        "department_postponed",
        "patient_no_show",
        "treatment_suspended",
        "unresolved",
        "finalized",
    )

    def __init__(self, source_workbook, target_workbook):
        self.source_workbook = source_workbook
        self.target_workbook = target_workbook
        self.source = None
        self.target = None
        self._source_last_row = 0
        self._target_last_row = 0

    @staticmethod
    def _last_report_row(sheet) -> int:
        found = sheet.Range("A:C").Find(
            What="*",
            After=sheet.Range("A1"),
            LookIn=-4123,
            LookAt=2,
            SearchOrder=1,
            SearchDirection=2,
            MatchCase=False,
        )
        return max(1, int(found.Row)) if found is not None else 1

    @staticmethod
    def _merged_title_is_exact(sheet) -> bool:
        title = sheet.Range("A1:C1")
        if not bool(title.MergeCells):
            return False
        address = str(title.MergeArea.Address).replace("$", "").upper()
        return address in {"A1:C1", "A1:C1"}

    @staticmethod
    def _reject_other_merges(sheet, last_row: int) -> None:
        for row in range(1, last_row + 1):
            for column in range(1, 4):
                cell = sheet.Cells(row, column)
                if not bool(cell.MergeCells):
                    continue
                address = str(cell.MergeArea.Address).replace("$", "").upper()
                if address != "A1:C1":
                    raise RestoreAdapterPreflightError(
                        f"Unexpected merged region in DAILY_STATISTICS owned area: {address}"
                    )

    @staticmethod
    def _copy_range(source, destination) -> None:
        try:
            source.Copy(destination)
        except Exception as exc:
            raise RestoreAdapterPreflightError(
                f"Excel range copy failed during statistics snapshot/restore: {exc}"
            ) from exc

    def preflight(self) -> None:
        self.source = _worksheet(self.source_workbook, self.sheet_name)
        self.target = _worksheet(self.target_workbook, self.sheet_name)
        _require_unprotected(self.target, self.sheet_name)
        for sheet, label in ((self.source, "preview"), (self.target, "target")):
            title = str(sheet.Range("A1").Value or "").strip()
            if title != "ΗΜΕΡΗΣΙΑ ΣΤΑΤΙΣΤΙΚΑ ΘΕΡΑΠΕΙΩΝ":
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} report title identity mismatch"
                )
            if not self._merged_title_is_exact(sheet):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} title must be merged exactly across A1:C1"
                )
            headers = tuple(
                str(sheet.Cells(3, column).Value2 or "").strip()
                for column in range(1, 4)
            )
            if headers != self._headers:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} A3:C3 headers mismatch"
                )
            keys = tuple(
                str(sheet.Cells(row, 1).Value2 or "").strip()
                for row in range(4, 14)
            )
            if keys != self._keys:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} report key sequence mismatch"
                )
            if any(
                bool(sheet.Cells(row, column).HasFormula)
                for row in range(1, 14)
                for column in range(1, 4)
            ):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} report unexpectedly contains formulas"
                )
        self._source_last_row = self._last_report_row(self.source)
        self._target_last_row = self._last_report_row(self.target)
        if self._source_last_row != 13:
            raise RestoreAdapterPreflightError(
                f"DAILY_STATISTICS preview report extent mismatch: {self._source_last_row}"
            )
        self._reject_other_merges(self.source, self._source_last_row)
        self._reject_other_merges(self.target, self._target_last_row)

    def snapshot_owned_state(self) -> DailyStatisticsSnapshot:
        if self.target is None or self._target_last_row < 1:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before snapshot"
            )
        backup_workbook = None
        try:
            backup_workbook = self.target_workbook.Application.Workbooks.Add()
            backup_sheet = backup_workbook.Worksheets(1)
            self._copy_range(
                self.target.Range(f"A1:C{self._target_last_row}"),
                backup_sheet.Range("A1"),
            )
            widths = tuple(
                float(self.target.Columns(column).ColumnWidth)
                for column in ("A", "B", "C")
            )
            return DailyStatisticsSnapshot(
                backup_workbook=backup_workbook,
                backup_sheet=backup_sheet,
                target_last_row=self._target_last_row,
                clear_last_row=max(self._target_last_row, self._source_last_row),
                column_widths=widths,
            )
        except Exception:
            if backup_workbook is not None:
                try:
                    backup_workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            raise

    def commit_owned_state(self) -> None:
        if self.source is None or self.target is None:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before commit"
            )
        clear_last = max(self._target_last_row, self._source_last_row)
        self.target.Range(f"A1:C{clear_last}").UnMerge()
        self.target.Range(f"A1:C{clear_last}").Clear()
        self._copy_range(
            self.source.Range(f"A1:C{self._source_last_row}"),
            self.target.Range("A1"),
        )
        for column in ("A", "B", "C"):
            self.target.Columns(column).ColumnWidth = self.source.Columns(column).ColumnWidth

    def verify_committed_state(self) -> None:
        if self.source is None or self.target is None:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before verification"
            )
        for row in range(1, self._source_last_row + 1):
            for column in range(1, 4):
                source_cell = self.source.Cells(row, column)
                target_cell = self.target.Cells(row, column)
                if source_cell.Formula != target_cell.Formula:
                    raise RestoreAdapterPreflightError(
                        f"DAILY_STATISTICS commit formula/value mismatch at row {row}, column {column}"
                    )
        if not self._merged_title_is_exact(self.target):
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS committed title merge is not A1:C1"
            )
        for column in ("A", "B", "C"):
            if float(self.target.Columns(column).ColumnWidth) != float(
                self.source.Columns(column).ColumnWidth
            ):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS committed column width mismatch: {column}"
                )
        for row in range(self._source_last_row + 1, self._target_last_row + 1):
            if any(self.target.Cells(row, column).Value2 not in (None, "") for column in range(1, 4)):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS stale report content remains at row {row}"
                )

    def restore_snapshot(self, snapshot: DailyStatisticsSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before rollback"
            )
        self.target.Range(f"A1:C{snapshot.clear_last_row}").UnMerge()
        self.target.Range(f"A1:C{snapshot.clear_last_row}").Clear()
        self._copy_range(
            snapshot.backup_sheet.Range(f"A1:C{snapshot.target_last_row}"),
            self.target.Range("A1"),
        )
        for column, width in zip(("A", "B", "C"), snapshot.column_widths):
            self.target.Columns(column).ColumnWidth = width

    def verify_restored_snapshot(self, snapshot: DailyStatisticsSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before rollback verification"
            )
        for row in range(1, snapshot.target_last_row + 1):
            for column in range(1, 4):
                expected = snapshot.backup_sheet.Cells(row, column).Formula
                actual = self.target.Cells(row, column).Formula
                if actual != expected:
                    raise RestoreAdapterPreflightError(
                        f"DAILY_STATISTICS rollback mismatch at row {row}, column {column}"
                    )
        if not self._merged_title_is_exact(self.target):
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS rollback title merge is not A1:C1"
            )
        for column, width in zip(("A", "B", "C"), snapshot.column_widths):
            if float(self.target.Columns(column).ColumnWidth) != width:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS rollback column width mismatch: {column}"
                )

    def release_snapshot(self, snapshot: DailyStatisticsSnapshot) -> None:
        snapshot.backup_workbook.Close(SaveChanges=False)


@dataclass(frozen=True)
class MasterScheduleSnapshot:
    backup_workbook: object
    backup_sheet: object
    header_row: int
    total_columns: int
    clear_last_row: int
    out_of_schema_sentinels: tuple[tuple[int, int, object], ...]
    shape_signature: tuple[tuple[object, ...], ...]
    table_signature: tuple[tuple[str, str], ...]
    name_signature: tuple[tuple[str, str, bool], ...]
    protection_signature: tuple[bool, bool, bool]


class MasterScheduleRestoreAdapter:
    """Apply the authoritative generated MASTER projection inside the open transaction."""

    sheet_name = "MASTER_SCHEDULE"

    def __init__(self, source_workbook, target_workbook, projection: tuple[MasterProjectionRow, ...]):
        self.source_workbook = source_workbook
        self.target_workbook = target_workbook
        self.projection = tuple(projection)
        self.source = None
        self.target = None
        self.backend = Win32ComMasterProjectionBackend()
        self.header_row = 0
        self.total_columns = 0
        self.old_last_row = 0
        self.clear_last_row = 0
        self.source_clear_last_row = 0
        self._templates: dict[int, str] = {}
        self._sentinels: tuple[tuple[int, int, object], ...] = ()
        self._shape_signature = ()
        self._table_signature = ()
        self._name_signature = ()
        self._protection_signature = ()

    @staticmethod
    def _column_number(letters: str) -> int:
        value = 0
        for char in letters.upper():
            value = value * 26 + ord(char) - 64
        return value

    @staticmethod
    def _shape_signature_for(sheet) -> tuple[tuple[object, ...], ...]:
        items = []
        for index in range(1, int(sheet.Shapes.Count) + 1):
            shape = sheet.Shapes.Item(index)
            try:
                form_type = int(shape.FormControlType)
            except Exception:
                form_type = None
            items.append((
                str(shape.Name),
                int(shape.Type),
                str(shape.OnAction or ""),
                str(shape.TopLeftCell.Address),
                float(shape.Left),
                float(shape.Top),
                float(shape.Width),
                float(shape.Height),
                int(shape.Placement),
                int(shape.Visible),
                form_type,
            ))
        return tuple(sorted(items, key=lambda item: str(item[0])))

    @staticmethod
    def _table_signature_for(sheet) -> tuple[tuple[str, str], ...]:
        return tuple(sorted(
            (
                str(sheet.ListObjects.Item(index).Name),
                str(sheet.ListObjects.Item(index).Range.Address),
            )
            for index in range(1, int(sheet.ListObjects.Count) + 1)
        ))

    @staticmethod
    def _name_signature_for(workbook) -> tuple[tuple[str, str, bool], ...]:
        return tuple(sorted(
            (
                str(workbook.Names.Item(index).Name),
                str(workbook.Names.Item(index).RefersTo),
                bool(workbook.Names.Item(index).Visible),
            )
            for index in range(1, int(workbook.Names.Count) + 1)
        ))

    @staticmethod
    def _protection_signature_for(sheet) -> tuple[bool, bool, bool]:
        return (
            bool(sheet.ProtectContents),
            bool(sheet.ProtectDrawingObjects),
            bool(sheet.ProtectScenarios),
        )

    @staticmethod
    def _copy_range(source, destination) -> None:
        try:
            source.Copy(destination)
        except Exception as exc:
            raise RestoreAdapterPreflightError(
                f"MASTER_SCHEDULE snapshot/restore copy failed: {exc}"
            ) from exc

    def _reject_crossing_merges(self, sheet, end_row: int) -> None:
        for row in range(self.header_row, end_row + 1):
            for column in range(1, self.total_columns + 1):
                cell = sheet.Cells(row, column)
                if not bool(cell.MergeCells):
                    continue
                address = str(cell.MergeArea.Address).replace("$", "").upper()
                match = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", address)
                if match is None:
                    raise RestoreAdapterPreflightError(
                        f"Unrecognized MASTER_SCHEDULE merged range: {address}"
                    )
                first_column = self._column_number(match.group(1))
                last_column = self._column_number(match.group(3))
                first_row, last_row = int(match.group(2)), int(match.group(4))
                if (
                    first_column < 1
                    or last_column > self.total_columns
                    or first_row < self.header_row
                    or last_row > end_row
                ):
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE merge crosses the owned projection boundary: {address}"
                    )

    @staticmethod
    def _validate_projection_rows(header_row: int, projection: tuple[MasterProjectionRow, ...]) -> None:
        expected = tuple(range(header_row + 1, header_row + 1 + len(projection)))
        actual = tuple(item.target_row for item in projection)
        if actual != expected:
            raise RestoreAdapterPreflightError(
                "MASTER_SCHEDULE projection rows are not unique and contiguous"
            )
        if len({item.patient_id for item in projection}) != len(projection):
            raise RestoreAdapterPreflightError(
                "MASTER_SCHEDULE projection contains duplicate PatientID"
            )

    def _verify_projection_on_sheet(self, sheet, clear_last_row: int | None = None) -> None:
        for item in self.projection:
            for column, template in self._templates.items():
                if column == 3 and item.responsible_doctor:
                    continue
                expected = remap_master_formula(template, item.planner_row)
                actual = str(sheet.Cells(item.target_row, column).Formula or "")
                if actual != expected:
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE formula mismatch at row {item.target_row}, column {column}"
                    )
            if item.responsible_doctor:
                expected_identity = f"{item.display_name}\n✚ {item.responsible_doctor}"
                if str(sheet.Cells(item.target_row, 3).Value or "") != expected_identity:
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE patient identity mismatch at row {item.target_row}"
                    )
            else:
                expected_identity = remap_master_formula(self._templates[3], item.planner_row)
                if str(sheet.Cells(item.target_row, 3).Formula or "") != expected_identity:
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE identity formula mismatch at row {item.target_row}"
                    )
            if self.total_columns == 13:
                if str(sheet.Cells(item.target_row, 11).Value or "") != str(item.psychology_display or ""):
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE psychology display mismatch at row {item.target_row}"
                    )
                if sheet.Cells(item.target_row, 12).Value not in (None, ""):
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE afternoon overlay column is not blank at row {item.target_row}"
                    )
        tail_row = max((item.target_row for item in self.projection), default=self.header_row) + 1
        verification_last_row = self.clear_last_row if clear_last_row is None else clear_last_row
        if tail_row <= verification_last_row:
            for column in range(1, self.total_columns + 1):
                if sheet.Cells(tail_row, column).Value not in (None, ""):
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE stale projection value at row {tail_row}, column {column}"
                    )

    def preflight(self) -> None:
        self.source = _worksheet(self.source_workbook, self.sheet_name)
        self.target = _worksheet(self.target_workbook, self.sheet_name)
        _require_unprotected(self.target, self.sheet_name)
        try:
            source_columns, _ = self.backend._schema(self.source)
            target_columns, _ = self.backend._schema(self.target)
            source_header = self.backend._header_row(self.source)
            target_header = self.backend._header_row(self.target)
            source_template_row, source_templates = self.backend._template_formulas(self.source)
            target_template_row, target_templates = self.backend._template_formulas(self.target)
        except Exception as exc:
            raise RestoreAdapterPreflightError(f"MASTER_SCHEDULE schema/template preflight failed: {exc}") from exc
        if source_columns != target_columns or source_header != target_header:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE preview/target schema or header row differs")
        source_headers = tuple(
            _value(self.source, source_header, column)
            for column in range(1, source_columns + 1)
        )
        target_headers = tuple(
            _value(self.target, target_header, column)
            for column in range(1, target_columns + 1)
        )
        if source_headers != target_headers:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE preview/target headers differ")
        if source_template_row != target_template_row or source_templates != target_templates:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE preview/target formula templates differ")
        self.header_row = target_header
        self.total_columns = target_columns
        self._templates = dict(target_templates)
        self._validate_projection_rows(self.header_row, self.projection)
        self.old_last_row = self.backend._last_value_row(self.target)
        source_last_row = self.backend._last_value_row(self.source)
        self.source_clear_last_row = max(
            source_last_row,
            max((item.target_row for item in self.projection), default=self.header_row),
        )
        self.clear_last_row = max(
            self.old_last_row,
            max((item.target_row for item in self.projection), default=self.header_row),
        )
        self._reject_crossing_merges(self.target, self.clear_last_row)
        self._reject_crossing_merges(self.source, max(self.clear_last_row, self.header_row + len(self.projection)))
        self._protection_signature = self._protection_signature_for(self.target)
        self._shape_signature = self._shape_signature_for(self.target)
        self._table_signature = self._table_signature_for(self.target)
        self._name_signature = self._name_signature_for(self.target_workbook)
        for index in range(1, int(self.target.ListObjects.Count) + 1):
            table = self.target.ListObjects.Item(index)
            first_row, first_col = int(table.Range.Row), int(table.Range.Column)
            last_row = first_row + int(table.Range.Rows.Count) - 1
            last_col = first_col + int(table.Range.Columns.Count) - 1
            if first_row <= self.clear_last_row and last_row >= self.header_row and first_col <= self.total_columns:
                raise RestoreAdapterPreflightError(
                    f"MASTER_SCHEDULE projection overlaps Excel table {table.Name!r}"
                )
        sentinels = []
        for row in range(1, self.clear_last_row + 1):
            for column in (14, 16):
                sentinels.append((row, column, self.target.Cells(row, column).Formula))
        self._sentinels = tuple(sentinels)
        if self.total_columns == 13:
            source_planner = _worksheet(self.source_workbook, "PATIENT_PLANNER")
            target_planner = _worksheet(self.target_workbook, "PATIENT_PLANNER")
            patient_id_column = _header_column(target_planner, "PatientID") or 1
            psychology_columns = {
                key: _header_column(target_planner, header)
                for key, header in _PSYCHOLOGY_HEADERS.items()
            }
            if any(value is None for value in psychology_columns.values()):
                raise RestoreAdapterPreflightError("PATIENT_PLANNER psychology headers are incomplete")
            for item in self.projection:
                source_id = _patient_id_text(source_planner.Cells(item.planner_row, patient_id_column).Value)
                target_id = _patient_id_text(target_planner.Cells(item.planner_row, patient_id_column).Value)
                if source_id != item.patient_id or target_id != item.patient_id:
                    raise RestoreAdapterPreflightError(
                        f"PATIENT_PLANNER row identity mismatch for {item.patient_id!r}"
                    )
                def display(planner):
                    return _build_psychology_display(
                        planner.Cells(item.planner_row, psychology_columns["time"]).Value,
                        planner.Cells(item.planner_row, psychology_columns["days"]).Value,
                        planner.Cells(item.planner_row, psychology_columns["provider"]).Value,
                    )
                if display(source_planner) != item.psychology_display or display(target_planner) != item.psychology_display:
                    raise RestoreAdapterPreflightError(
                        f"PATIENT_PLANNER psychology source mismatch for {item.patient_id!r}"
                    )
        self._verify_projection_on_sheet(self.source, self.source_clear_last_row)

    def snapshot_owned_state(self) -> MasterScheduleSnapshot:
        if self.target is None or self.clear_last_row < self.header_row:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before snapshot")
        end_column = "M" if self.total_columns == 13 else "K"
        backup_workbook = None
        try:
            backup_workbook = self.target_workbook.Application.Workbooks.Add()
            backup_sheet = backup_workbook.Worksheets(1)
            self._copy_range(
                self.target.Range(f"A{self.header_row}:{end_column}{self.clear_last_row}"),
                backup_sheet.Range("A1"),
            )
            return MasterScheduleSnapshot(
                backup_workbook=backup_workbook,
                backup_sheet=backup_sheet,
                header_row=self.header_row,
                total_columns=self.total_columns,
                clear_last_row=self.clear_last_row,
                out_of_schema_sentinels=self._sentinels,
                shape_signature=self._shape_signature,
                table_signature=self._table_signature,
                name_signature=self._name_signature,
                protection_signature=self._protection_signature,
            )
        except Exception:
            if backup_workbook is not None:
                try:
                    backup_workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            raise

    def commit_owned_state(self) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before commit")
        try:
            self.backend.apply_to_workbook(self.target_workbook, self.projection)
        except Exception as exc:
            raise RestoreAdapterPreflightError(f"MASTER_SCHEDULE projection commit failed: {exc}") from exc

    def verify_committed_state(self) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before verification")
        self._verify_projection_on_sheet(self.target)
        if tuple(
            (row, column, self.target.Cells(row, column).Formula)
            for row, column, _ in self._sentinels
        ) != self._sentinels:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE N/P out-of-schema sentinels changed")
        if self._shape_signature_for(self.target) != self._shape_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE drawings/controls changed")
        if self._table_signature_for(self.target) != self._table_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE tables changed")
        if self._name_signature_for(self.target_workbook) != self._name_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE workbook names changed")
        if self._protection_signature_for(self.target) != self._protection_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE protection state changed")

    def restore_snapshot(self, snapshot: MasterScheduleSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before rollback")
        end_column = "M" if snapshot.total_columns == 13 else "K"
        target_range = self.target.Range(
            f"A{snapshot.header_row}:{end_column}{snapshot.clear_last_row}"
        )
        target_range.UnMerge()
        target_range.Clear()
        self._copy_range(
            snapshot.backup_sheet.Range(
                f"A1:{end_column}{snapshot.clear_last_row - snapshot.header_row + 1}"
            ),
            self.target.Range(f"A{snapshot.header_row}"),
        )

    def verify_restored_snapshot(self, snapshot: MasterScheduleSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before rollback verification")
        end_column = "M" if snapshot.total_columns == 13 else "K"
        rows = snapshot.clear_last_row - snapshot.header_row + 1
        for row in range(1, rows + 1):
            for column in range(1, snapshot.total_columns + 1):
                expected = snapshot.backup_sheet.Cells(row, column).Formula
                actual = self.target.Cells(snapshot.header_row + row - 1, column).Formula
                if actual != expected:
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE rollback mismatch at row {snapshot.header_row + row - 1}, column {column}"
                    )
        if tuple(
            (row, column, self.target.Cells(row, column).Formula)
            for row, column, _ in snapshot.out_of_schema_sentinels
        ) != snapshot.out_of_schema_sentinels:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE rollback changed N/P sentinels")
        if self._shape_signature_for(self.target) != snapshot.shape_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE rollback drawings/controls mismatch")
        if self._table_signature_for(self.target) != snapshot.table_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE rollback tables mismatch")
        if self._name_signature_for(self.target_workbook) != snapshot.name_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE rollback workbook names mismatch")
        if self._protection_signature_for(self.target) != snapshot.protection_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE rollback protection mismatch")

    def release_snapshot(self, snapshot: MasterScheduleSnapshot) -> None:
        snapshot.backup_workbook.Close(SaveChanges=False)
