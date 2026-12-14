from __future__ import annotations

from dataclasses import dataclass, replace
from pathlib import Path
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
            target_restored_at = _value(self.target, target_row, self.schema.restored_at_column)
            if (
                source_status != RESTORED_STATUS
                or target_status != "ACTIVE"
                or source_restored_at in (None, "")
                or target_restored_at not in (None, "")
            ):
                raise RestoreAdapterPreflightError(
                    f"Unexpected ledger state for {change_id!r}: preview must be RESTORED with a timestamp and target must be ACTIVE with no timestamp"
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
    cells: tuple[tuple[int, int, CellVisualSnapshot], ...]
    target_last_row: int
    clear_last_row: int
    column_widths: tuple[float, float, float]
    title_merged: bool
    shape_signature: tuple[tuple[object, ...], ...]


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
        self._shape_signature = ()
        self._preflight_stage = "not_started"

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
    def _merged_title_is_exact(sheet, stage_callback=None, label: str = "preview") -> bool:
        if stage_callback is not None:
            stage_callback(f"{label}_title_resolve_range")
        title = sheet.Range("A1:C1")
        if stage_callback is not None:
            stage_callback(f"{label}_title_read_merge_cells")
        if not bool(title.MergeCells):
            return False
        # Excel's Range.MergeArea is defined for a single-cell range.
        # Resolve the merged area from the top-left cell, not the multi-cell A1:C1 range.
        if stage_callback is not None:
            stage_callback(f"{label}_title_resolve_merge_area")
        merge_area = sheet.Range("A1").MergeArea
        if stage_callback is not None:
            stage_callback(f"{label}_title_read_merge_address")
        address = str(merge_area.Address).replace("$", "").upper()
        return address == "A1:C1"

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
        self._preflight_stage = "resolve_preview_worksheet"
        self.source = _worksheet(self.source_workbook, self.sheet_name)
        self._preflight_stage = "resolve_target_worksheet"
        self.target = _worksheet(self.target_workbook, self.sheet_name)
        self._preflight_stage = "check_target_protection"
        _require_unprotected(self.target, self.sheet_name)
        for label, sheet in (("preview", self.source), ("target", self.target)):
            self._preflight_stage = f"{label}_read_title"
            title = str(sheet.Range("A1").Value or "").strip()
            if title != "ΗΜΕΡΗΣΙΑ ΣΤΑΤΙΣΤΙΚΑ ΘΕΡΑΠΕΙΩΝ":
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} report title identity mismatch"
                )
            self._preflight_stage = f"{label}_validate_title_merge"
            if not self._merged_title_is_exact(
                sheet,
                stage_callback=lambda stage: setattr(self, "_preflight_stage", stage),
                label=label,
            ):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} title must be merged exactly across A1:C1"
                )
            self._preflight_stage = f"{label}_read_headers"
            headers = tuple(
                str(sheet.Cells(3, column).Value2 or "").strip()
                for column in range(1, 4)
            )
            if headers != self._headers:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} A3:C3 headers mismatch"
                )
            self._preflight_stage = f"{label}_read_key_sequence"
            keys = tuple(
                str(sheet.Cells(row, 1).Value2 or "").strip()
                for row in range(4, 14)
            )
            if keys != self._keys:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} report key sequence mismatch"
                )
            self._preflight_stage = f"{label}_check_formulas"
            if any(
                bool(sheet.Cells(row, column).HasFormula)
                for row in range(1, 14)
                for column in range(1, 4)
            ):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS {label} report unexpectedly contains formulas"
                )
        self._preflight_stage = "preview_find_report_extent"
        self._source_last_row = self._last_report_row(self.source)
        self._preflight_stage = "target_find_report_extent"
        self._target_last_row = self._last_report_row(self.target)
        if self._source_last_row != 13:
            raise RestoreAdapterPreflightError(
                f"DAILY_STATISTICS preview report extent mismatch: {self._source_last_row}"
            )
        self._preflight_stage = "preview_reject_other_merges"
        self._reject_other_merges(self.source, self._source_last_row)
        self._preflight_stage = "target_reject_other_merges"
        self._reject_other_merges(self.target, self._target_last_row)
        self._preflight_stage = "target_shape_signature"
        self._shape_signature = TherapistDailyRestoreAdapter._shape_signature(self.target)
        for sheet_label, sheet in (("preview", self.source), ("target", self.target)):
            last_row = self._source_last_row if sheet_label == "preview" else self._target_last_row
            for row in range(1, last_row + 1):
                for column in range(1, 4):
                    self._preflight_stage = f"{sheet_label}_cell_{row}_{column}_metadata"
                    cell = sheet.Cells(row, column)
                    try:
                        if cell.Comment is not None:
                            raise RestoreAdapterPreflightError(
                                f"DAILY_STATISTICS {sheet_label} cell {row},{column} has a comment"
                            )
                    except RestoreAdapterPreflightError:
                        raise
                    except Exception:
                        pass
                    try:
                        if int(cell.Hyperlinks.Count) > 0:
                            raise RestoreAdapterPreflightError(
                                f"DAILY_STATISTICS {sheet_label} cell {row},{column} has a hyperlink"
                            )
                    except RestoreAdapterPreflightError:
                        raise
                    except Exception:
                        pass
                    try:
                        validation_type = cell.Validation.Type
                        if validation_type not in (None, 0):
                            raise RestoreAdapterPreflightError(
                                f"DAILY_STATISTICS {sheet_label} cell {row},{column} has data validation"
                            )
                    except RestoreAdapterPreflightError:
                        raise
                    except Exception:
                        pass
                    try:
                        if int(cell.FormatConditions.Count) > 0:
                            raise RestoreAdapterPreflightError(
                                f"DAILY_STATISTICS {sheet_label} cell {row},{column} has conditional formatting"
                            )
                    except RestoreAdapterPreflightError:
                        raise
                    except Exception:
                        pass
        self._preflight_stage = "target_listobjects_count"
        for index in range(1, int(self.target.ListObjects.Count) + 1):
            self._preflight_stage = f"target_listobject_{index}_signature"
            table = self.target.ListObjects.Item(index)
            first_row = int(table.Range.Row)
            first_column = int(table.Range.Column)
            last_row = first_row + int(table.Range.Rows.Count) - 1
            last_column = first_column + int(table.Range.Columns.Count) - 1
            if first_column <= 3 and last_column >= 1 and first_row <= self._target_last_row and last_row >= 1:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS report overlaps Excel table {table.Name!r}"
                )

    def snapshot_owned_state(self) -> DailyStatisticsSnapshot:
        if self.target is None or self._target_last_row < 1:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before snapshot"
            )
        cells = tuple(
            (row, column, TherapistDailyRestoreAdapter._snapshot_cell(self.target.Cells(row, column)))
            for row in range(1, self._target_last_row + 1)
            for column in range(1, 4)
        )
        widths = tuple(
            float(self.target.Columns(column).ColumnWidth)
            for column in ("A", "B", "C")
        )
        return DailyStatisticsSnapshot(
            cells=cells,
            target_last_row=self._target_last_row,
            clear_last_row=max(self._target_last_row, self._source_last_row),
            column_widths=widths,
            title_merged=self._merged_title_is_exact(self.target),
            shape_signature=self._shape_signature,
        )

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
        if TherapistDailyRestoreAdapter._shape_signature(self.target) != self._shape_signature:
            raise RestoreAdapterPreflightError("DAILY_STATISTICS drawings/controls changed")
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
        for row, column, cell_snapshot in snapshot.cells:
            TherapistDailyRestoreAdapter._restore_cell(
                self.target.Cells(row, column),
                cell_snapshot,
            )
        if snapshot.title_merged:
            self.target.Range("A1:C1").Merge()
        for column, width in zip(("A", "B", "C"), snapshot.column_widths):
            self.target.Columns(column).ColumnWidth = width

    def verify_restored_snapshot(self, snapshot: DailyStatisticsSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS adapter must preflight before rollback verification"
            )
        for row, column, cell_snapshot in snapshot.cells:
            if not TherapistDailyRestoreAdapter._cell_matches(
                self.target.Cells(row, column),
                cell_snapshot,
            ):
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS rollback mismatch at row {row}, column {column}"
                )
        if snapshot.title_merged != self._merged_title_is_exact(self.target):
            raise RestoreAdapterPreflightError(
                "DAILY_STATISTICS rollback title merge is not A1:C1"
            )
        for column, width in zip(("A", "B", "C"), snapshot.column_widths):
            if float(self.target.Columns(column).ColumnWidth) != width:
                raise RestoreAdapterPreflightError(
                    f"DAILY_STATISTICS rollback column width mismatch: {column}"
                )
        if TherapistDailyRestoreAdapter._shape_signature(self.target) != snapshot.shape_signature:
            raise RestoreAdapterPreflightError("DAILY_STATISTICS rollback drawings/controls mismatch")

    def release_snapshot(self, snapshot: DailyStatisticsSnapshot) -> None:
        return None


@dataclass(frozen=True)
class MasterScheduleSnapshot:
    cells: tuple[tuple[int, int, CellVisualSnapshot], ...]
    merged_areas: tuple[str, ...]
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
        self._merged_areas: tuple[str, ...] = ()

    @staticmethod
    def _column_number(letters: str) -> int:
        value = 0
        for char in letters.upper():
            value = value * 26 + ord(char) - 64
        return value

    @staticmethod
    def _merge_signature_for(sheet, header_row: int, last_row: int, total_columns: int) -> tuple[str, ...]:
        areas = set()
        for row in range(header_row, last_row + 1):
            for column in range(1, total_columns + 1):
                cell = sheet.Cells(row, column)
                if bool(cell.MergeCells):
                    areas.add(str(cell.MergeArea.Address).replace("$", "").upper())
        return tuple(sorted(areas))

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
                if first_row != self.header_row or last_row != self.header_row:
                    raise RestoreAdapterPreflightError(
                        f"MASTER_SCHEDULE body projection contains merged cells: {address}"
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

    @staticmethod
    def _validate_planner_identity(source_workbook, target_workbook, projection):
        source_planner = _worksheet(source_workbook, "PATIENT_PLANNER")
        target_planner = _worksheet(target_workbook, "PATIENT_PLANNER")
        source_patient_id_column = _header_column(source_planner, "PatientID")
        target_patient_id_column = _header_column(target_planner, "PatientID")
        if source_patient_id_column is None or target_patient_id_column is None:
            raise RestoreAdapterPreflightError("PATIENT_PLANNER PatientID header is missing")
        if source_patient_id_column != target_patient_id_column:
            raise RestoreAdapterPreflightError(
                "PATIENT_PLANNER PatientID column differs between preview and target"
            )
        for item in projection:
            source_id = _patient_id_text(
                source_planner.Cells(item.planner_row, source_patient_id_column).Value
            )
            target_id = _patient_id_text(
                target_planner.Cells(item.planner_row, target_patient_id_column).Value
            )
            if source_id != item.patient_id or target_id != item.patient_id:
                raise RestoreAdapterPreflightError(
                    f"PATIENT_PLANNER row identity mismatch for {item.patient_id!r}"
                )
        return source_planner, target_planner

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
            for row in range(tail_row, verification_last_row + 1):
                for column in range(1, self.total_columns + 1):
                    if sheet.Cells(row, column).Formula not in (None, ""):
                        raise RestoreAdapterPreflightError(
                            f"MASTER_SCHEDULE stale projection formula/value at row {row}, column {column}"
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
        if source_template_row != target_template_row:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE preview/target template row differs")
        # Formula text in the preview is already remapped to each patient's
        # planner row. Validate those row-specific formulas below against the
        # target's canonical template instead of comparing the two raw maps.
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
        self._reject_crossing_merges(self.source, self.source_clear_last_row)
        self._merged_areas = self._merge_signature_for(
            self.target, self.header_row, self.clear_last_row, self.total_columns
        )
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
        source_planner, target_planner = self._validate_planner_identity(
            self.source_workbook,
            self.target_workbook,
            self.projection,
        )
        if self.total_columns == 13:
            psychology_columns = {
                key: _header_column(target_planner, header)
                for key, header in _PSYCHOLOGY_HEADERS.items()
            }
            if any(value is None for value in psychology_columns.values()):
                raise RestoreAdapterPreflightError("PATIENT_PLANNER psychology headers are incomplete")
            for item in self.projection:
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
        cells = []
        merged_areas = set()
        for row in range(self.header_row, self.clear_last_row + 1):
            for column in range(1, self.total_columns + 1):
                cell = self.target.Cells(row, column)
                if bool(cell.MergeCells):
                    area = cell.MergeArea
                    address = str(area.Address).replace("$", "").upper()
                    merged_areas.add(address)
                    if int(area.Row) != row or int(area.Column) != column:
                        continue
                cells.append((
                    row,
                    column,
                    TherapistDailyRestoreAdapter._snapshot_cell(cell),
                ))
        return MasterScheduleSnapshot(
            cells=tuple(cells),
            merged_areas=tuple(sorted(merged_areas)),
            header_row=self.header_row,
            total_columns=self.total_columns,
            clear_last_row=self.clear_last_row,
            out_of_schema_sentinels=self._sentinels,
            shape_signature=self._shape_signature,
            table_signature=self._table_signature,
            name_signature=self._name_signature,
            protection_signature=self._protection_signature,
        )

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
        if self._merge_signature_for(
            self.target, self.header_row, self.clear_last_row, self.total_columns
        ) != self._merged_areas:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE merged regions changed")
        if self._table_signature_for(self.target) != self._table_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE tables changed")
        if self._name_signature_for(self.target_workbook) != self._name_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE workbook names changed")
        if self._protection_signature_for(self.target) != self._protection_signature:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE protection state changed")

    def restore_snapshot(self, snapshot: MasterScheduleSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before rollback")
        for row, column, cell_snapshot in snapshot.cells:
            TherapistDailyRestoreAdapter._restore_cell(
                self.target.Cells(row, column),
                cell_snapshot,
            )

    def verify_restored_snapshot(self, snapshot: MasterScheduleSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE adapter must preflight before rollback verification")
        for row, column, cell_snapshot in snapshot.cells:
            if not TherapistDailyRestoreAdapter._cell_matches(
                self.target.Cells(row, column),
                cell_snapshot,
            ):
                raise RestoreAdapterPreflightError(
                    f"MASTER_SCHEDULE rollback mismatch at row {row}, column {column}"
                )
        if self._merge_signature_for(
            self.target,
            snapshot.header_row,
            snapshot.clear_last_row,
            snapshot.total_columns,
        ) != snapshot.merged_areas:
            raise RestoreAdapterPreflightError("MASTER_SCHEDULE rollback merged-range mismatch")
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
        return None

from rehab_excel.daily_change_ledger_in_place_vba import (
    MODULE_NAME as MODERN_LEDGER_MODULE_NAME,
    VBA_CODE as MODERN_LEDGER_VBA_CODE,
)
from rehab_excel.daily_restore_in_session_vba import (
    build_in_session_modern_ledger_vba,
)
from rehab_excel.native_excel import Win32ComExcelBackend

MODERN_LEDGER_IN_SESSION_VBA_CODE = build_in_session_modern_ledger_vba(
    MODERN_LEDGER_VBA_CODE
)
from rehab_excel.writeback import WriteIntent, validate_write_plan


@dataclass(frozen=True)
class CellVisualSnapshot:
    formula: object
    has_formula: bool
    value: object
    number_format: object
    wrap_text: object
    horizontal_alignment: object
    vertical_alignment: object
    orientation: object
    shrink_to_fit: object
    indent_level: object
    reading_order: object
    locked: object
    formula_hidden: object
    font_name: object
    font_size: object
    font_bold: object
    font_underline: object
    font_strikethrough: object
    font_italic: object
    font_color: object
    font_color_index: object
    interior_pattern: object
    interior_color: object
    interior_pattern_color: object
    borders: tuple[tuple[int, object, object, object], ...]
    character_fonts: tuple[tuple[object, object, object, object], ...]


@dataclass(frozen=True)
class TherapistPanelSnapshot:
    panel_start: int | None
    panel_end: int | None
    panel_cells: tuple[tuple[int, int, CellVisualSnapshot], ...]
    column_widths: tuple[tuple[str, float], ...]
    shapes: tuple[tuple[object, ...], ...]


@dataclass(frozen=True)
class TherapistDailySnapshot:
    patch_cells: tuple[tuple[str, CellVisualSnapshot], ...]
    panel: TherapistPanelSnapshot


class TherapistDailyRestoreAdapter:
    """Apply validated patient-centric cells and refresh the modern ledger panel in-session."""

    sheet_name = "THERAPIST_DAILY"
    _PANEL_TITLE = "Αλλαγές ημέρας"
    _PANEL_HEADERS = ("✓", "Ασθενής / Θεραπευτής", "Από", "Προς", "Αιτία", "Κατάσταση", "Ενέργεια")
    _SUPPORTED_RESTORE_TYPES = {"patient_absence", "session_cancellation", "replacement"}

    def __init__(self, source_workbook, target_workbook, preview_plan, ledger_adapter):
        self.source_workbook = source_workbook
        self.target_workbook = target_workbook
        self.preview_plan = preview_plan
        self.ledger_adapter = ledger_adapter
        self.write_plan = getattr(preview_plan, "write_plan", preview_plan)
        self.patches = tuple(getattr(self.write_plan, "patches", ()))
        self.source = None
        self.target = None
        self.backend = Win32ComExcelBackend()
        self._panel_snapshot_before_commit: TherapistPanelSnapshot | None = None
        self._transaction_snapshot: TherapistDailySnapshot | None = None
        self._expected_patch_cells: tuple[tuple[str, CellVisualSnapshot], ...] = ()

    @staticmethod
    def _canonical_vba(source: str) -> str:
        source = source.replace("\r\n", "\n").replace("\r", "\n")
        normalized = []
        for line in source.split("\n"):
            output = []
            index = 0
            in_string = False
            while index < len(line):
                char = line[index]
                if in_string:
                    output.append(char)
                    if char == '"':
                        if index + 1 < len(line) and line[index + 1] == '"':
                            output.append('"')
                            index += 2
                            continue
                        in_string = False
                    index += 1
                    continue
                if char == "'":
                    output.append(line[index:])
                    break
                if char == '"':
                    in_string = True
                    output.append(char)
                else:
                    output.append(char.casefold())
                index += 1
            normalized.append("".join(output))
        return "\n".join(normalized).rstrip("\n")

    @classmethod
    def _verify_embedded_renderer(cls, workbook) -> None:
        try:
            component = workbook.VBProject.VBComponents(MODERN_LEDGER_MODULE_NAME)
            code_module = component.CodeModule
            actual = str(code_module.Lines(1, int(code_module.CountOfLines)))
        except Exception as exc:
            raise RestoreAdapterPreflightError(
                "Cannot read embedded modern ledger VBA renderer; transactional panel refresh is blocked"
            ) from exc
        if cls._canonical_vba(actual) != cls._canonical_vba(MODERN_LEDGER_IN_SESSION_VBA_CODE):
            raise RestoreAdapterPreflightError(
                "Embedded modern ledger VBA renderer does not match the verified source"
            )

    @staticmethod
    def _characters(cell, start: int, length: int):
        return Win32ComExcelBackend._characters(cell, start, length)

    @classmethod
    def _snapshot_cell(cls, cell) -> CellVisualSnapshot:
        value = cell.Value2
        char_fonts = []
        if isinstance(value, str) and value and not bool(cell.HasFormula):
            for index in range(1, len(value) + 1):
                font = cls._characters(cell, index, 1).Font
                char_fonts.append((
                    font.Strikethrough,
                    font.Italic,
                    font.Color,
                    font.Bold,
                ))
        borders = []
        for edge in (7, 8, 9, 10):
            border = cell.Borders(edge)
            borders.append((edge, border.LineStyle, border.Weight, border.Color))
        return CellVisualSnapshot(
            formula=cell.Formula,
            has_formula=bool(cell.HasFormula),
            value=value,
            number_format=cell.NumberFormat,
            wrap_text=cell.WrapText,
            horizontal_alignment=cell.HorizontalAlignment,
            vertical_alignment=cell.VerticalAlignment,
            orientation=cell.Orientation,
            shrink_to_fit=cell.ShrinkToFit,
            indent_level=cell.IndentLevel,
            reading_order=cell.ReadingOrder,
            locked=cell.Locked,
            formula_hidden=cell.FormulaHidden,
            font_name=cell.Font.Name,
            font_size=cell.Font.Size,
            font_bold=cell.Font.Bold,
            font_underline=cell.Font.Underline,
            font_strikethrough=cell.Font.Strikethrough,
            font_italic=cell.Font.Italic,
            font_color=cell.Font.Color,
            font_color_index=cell.Font.ColorIndex,
            interior_pattern=cell.Interior.Pattern,
            interior_color=cell.Interior.Color,
            interior_pattern_color=cell.Interior.PatternColor,
            borders=tuple(borders),
            character_fonts=tuple(char_fonts),
        )

    @classmethod
    def _restore_cell(cls, cell, snapshot: CellVisualSnapshot) -> None:
        if snapshot.has_formula:
            cell.Formula = snapshot.formula
        else:
            cell.Value2 = snapshot.value
        for property_name, value in (
            ("NumberFormat", snapshot.number_format),
            ("WrapText", snapshot.wrap_text),
            ("HorizontalAlignment", snapshot.horizontal_alignment),
            ("VerticalAlignment", snapshot.vertical_alignment),
            ("Orientation", snapshot.orientation),
            ("ShrinkToFit", snapshot.shrink_to_fit),
            ("IndentLevel", snapshot.indent_level),
            ("ReadingOrder", snapshot.reading_order),
            ("Locked", snapshot.locked),
            ("FormulaHidden", snapshot.formula_hidden),
        ):
            if value is not None:
                setattr(cell, property_name, value)
        if snapshot.font_name is not None:
            cell.Font.Name = snapshot.font_name
        if snapshot.font_size is not None:
            cell.Font.Size = snapshot.font_size
        if snapshot.font_bold is not None:
            cell.Font.Bold = snapshot.font_bold
        if snapshot.font_underline is not None:
            cell.Font.Underline = snapshot.font_underline
        if snapshot.font_strikethrough is not None:
            cell.Font.Strikethrough = snapshot.font_strikethrough
        if snapshot.font_italic is not None:
            cell.Font.Italic = snapshot.font_italic
        if snapshot.font_color is not None:
            cell.Font.Color = snapshot.font_color
        elif snapshot.font_color_index is not None:
            cell.Font.ColorIndex = snapshot.font_color_index
        # Excel may implicitly switch Interior.Pattern from xlNone to xlSolid
        # when Color/PatternColor is assigned afterwards. Restore both colors
        # first and the pattern last so an original no-fill state remains no-fill.
        if snapshot.interior_color is not None:
            cell.Interior.Color = snapshot.interior_color
        if snapshot.interior_pattern_color is not None:
            cell.Interior.PatternColor = snapshot.interior_pattern_color
        cell.Interior.Pattern = snapshot.interior_pattern
        # Excel may turn an xlLineStyleNone border into a solid line when
        # Weight or Color is assigned afterwards. Restore those attributes first
        # and LineStyle last, so the original no-border state remains absent.
        for edge, line_style, weight, color in snapshot.borders:
            border = cell.Borders(edge)
            if weight is not None:
                border.Weight = weight
            if color is not None:
                border.Color = color
            if line_style is not None:
                border.LineStyle = line_style
        if isinstance(snapshot.value, str) and snapshot.value and not snapshot.has_formula:
            for index, (strike, italic, color, bold) in enumerate(snapshot.character_fonts, start=1):
                font = cls._characters(cell, index, 1).Font
                font.Strikethrough = strike
                font.Italic = italic
                if color is not None:
                    font.Color = color
                if bold is not None:
                    font.Bold = bold

    @staticmethod
    def _snapshots_match(current: CellVisualSnapshot, snapshot: CellVisualSnapshot) -> bool:
        # Excel's Font.Color is the resolved visual RGB/OLE color. Font.ColorIndex
        # is only a palette/automatic alias and can normalize to a different index
        # after restoring the same explicit Font.Color. The same rule must apply
        # to both individual patch cells and the full ledger panel snapshots.
        if snapshot.font_color is not None and current.font_color == snapshot.font_color:
            current = replace(current, font_color_index=snapshot.font_color_index)
        return current == snapshot

    @classmethod
    def _cell_matches(cls, cell, snapshot: CellVisualSnapshot) -> bool:
        return cls._snapshots_match(cls._snapshot_cell(cell), snapshot)

    @staticmethod
    def _shape_signature(sheet) -> tuple[tuple[object, ...], ...]:
        items = []
        for index in range(1, int(sheet.Shapes.Count) + 1):
            shape = sheet.Shapes.Item(index)
            try:
                form_type = int(shape.FormControlType)
            except Exception:
                form_type = None
            try:
                control_value = int(shape.ControlFormat.Value) if form_type is not None else None
            except Exception:
                control_value = None
            try:
                text = str(shape.TextFrame.Characters().Text or "")
            except Exception:
                text = ""
            items.append((
                str(shape.Name),
                int(shape.Type),
                str(shape.OnAction or ""),
                str(shape.TopLeftCell.Address),
                int(shape.TopLeftCell.Row),
                float(shape.Left),
                float(shape.Top),
                float(shape.Width),
                float(shape.Height),
                int(shape.Placement),
                int(shape.Visible),
                form_type,
                control_value,
                text,
            ))
        return tuple(sorted(items, key=lambda item: str(item[0])))

    @staticmethod
    def _macro_action_name(value: object) -> str:
        # Excel may return a workbook-qualified OnAction even when VBA assigned
        # the unqualified procedure name. Compare the procedure, not workbook path.
        return str(value or "").strip().rsplit("!", 1)[-1]

    @staticmethod
    def _is_owned_shape(signature: tuple[object, ...]) -> bool:
        name, shape_type, action, _address, _row, *_rest, form_type, _control, _text = signature
        action = TherapistDailyRestoreAdapter._macro_action_name(action)
        prefix = "ekaLedger_"
        if not str(name).startswith(prefix) or int(shape_type) != 8:
            return False
        suffix = str(name)[len(prefix):]
        if suffix == "RestoreSelected":
            return form_type == 0 and action == "RestoreSelectedDailyChanges"
        if suffix == "RestoreAll":
            return form_type == 0 and action == "RestoreAllDailyChanges"
        if suffix.startswith("Restore_"):
            return form_type == 0 and action == "RestoreDailyChangeRow" and suffix[8:].isdigit()
        if suffix.startswith("Select_"):
            return form_type == 1 and suffix[7:].isdigit()
        return False

    def _ledger_rows(self) -> tuple[int, ...]:
        sheet = self.ledger_adapter.target
        return tuple(
            row
            for row in range(2, _last_used_row(sheet) + 1)
            if str(_value(sheet, row, 1) or "").strip()
        )

    def _panel_bounds(self) -> tuple[int | None, int | None]:
        rows = self._ledger_rows()
        if not rows:
            return None, None
        display_column = self.ledger_adapter.schema.display_row_column
        display_rows = []
        for row in rows:
            value = _value(self.ledger_adapter.target, row, display_column)
            if not isinstance(value, (int, float)) or int(value) <= 0:
                raise RestoreAdapterPreflightError(
                    f"Ledger DisplayRow is missing or invalid at row {row}"
                )
            display_rows.append(int(value))
        start = min(display_rows) - 2
        end = max(display_rows) + 2
        if start < 1 or str(_value(self.target, start, 1) or "").strip() != self._PANEL_TITLE:
            raise RestoreAdapterPreflightError(
                "Existing THERAPIST_DAILY ledger panel anchor does not match ledger DisplayRow"
            )
        return start, end

    def _snapshot_panel(self) -> TherapistPanelSnapshot:
        start, end = self._panel_bounds()
        cells = ()
        if start is not None and end is not None:
            cells = tuple(
                (row, column, self._snapshot_cell(self.target.Cells(row, column)))
                for row in range(start, end + 1)
                for column in range(1, 8)
            )
        widths = tuple(
            (column, float(self.target.Columns(column).ColumnWidth))
            for column in ("A", "B", "C", "D", "E", "F", "G")
        )
        return TherapistPanelSnapshot(
            panel_start=start,
            panel_end=end,
            panel_cells=cells,
            column_widths=widths,
            shapes=self._shape_signature(self.target),
        )

    def _verify_panel_header(self, start: int) -> None:
        if str(_value(self.target, start, 1) or "") != self._PANEL_TITLE:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY ledger panel title missing after refresh")
        actual = tuple(
            str(_value(self.target, start + 1, column) or "")
            for column in range(1, 8)
        )
        if actual != self._PANEL_HEADERS:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY ledger panel headers mismatch after refresh")

    def _verify_panel_rows_and_controls(self, previous_snapshot: TherapistPanelSnapshot) -> None:
        rows = self._ledger_rows()
        if not rows:
            if self._shape_signature(self.target) != previous_snapshot.shapes:
                raise RestoreAdapterPreflightError("Empty-ledger refresh changed THERAPIST_DAILY shapes")
            return
        display_column = self.ledger_adapter.schema.display_row_column
        display_rows = tuple(int(_value(self.ledger_adapter.target, row, display_column)) for row in rows)
        expected_display_rows = tuple(range(min(display_rows), min(display_rows) + len(rows)))
        if display_rows != expected_display_rows:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY ledger DisplayRow sequence is not contiguous")
        start = min(display_rows) - 2
        self._verify_panel_header(start)

        expected_owned_names = {"ekaLedger_RestoreSelected", "ekaLedger_RestoreAll"}
        expected_row_actions: dict[str, tuple[int, str, int]] = {}
        for ledger_row, display_row in zip(rows, display_rows):
            status = str(_value(self.ledger_adapter.target, ledger_row, self.ledger_adapter.schema.status_column) or "").strip().upper()
            change_type = str(_value(self.ledger_adapter.target, ledger_row, 3) or "").strip().lower()
            if status == "ACTIVE" and change_type in self._SUPPORTED_RESTORE_TYPES:
                select_name = f"ekaLedger_Select_{ledger_row}"
                restore_name = f"ekaLedger_Restore_{ledger_row}"
                expected_owned_names.update((select_name, restore_name))
                expected_row_actions[restore_name] = (display_row, "RestoreDailyChangeRow", 0)
                expected_row_actions[select_name] = (display_row, "", 1)

            patient = _value(self.ledger_adapter.target, ledger_row, 5)
            from_text = _value(self.ledger_adapter.target, ledger_row, 6)
            to_text = _value(self.ledger_adapter.target, ledger_row, 7)
            raw_reason = str(_value(self.ledger_adapter.target, ledger_row, 8) or "").strip()
            expected_reason = (
                "Απουσία θεραπευτή"
                if raw_reason.casefold() in {
                    "", "temporary replacement",
                    "daily_input therapist absence", "daily input therapist absence",
                }
                else raw_reason
            )
            panel_row = display_row
            if _value(self.target, panel_row, 2) != patient:
                raise RestoreAdapterPreflightError(f"THERAPIST_DAILY panel patient mismatch at row {panel_row}")
            if _value(self.target, panel_row, 3) != from_text or _value(self.target, panel_row, 4) != to_text:
                raise RestoreAdapterPreflightError(f"THERAPIST_DAILY panel assignment mismatch at row {panel_row}")
            if str(_value(self.target, panel_row, 5) or "") != expected_reason:
                raise RestoreAdapterPreflightError(f"THERAPIST_DAILY panel reason mismatch at row {panel_row}")
            expected_status = "Επαναφέρθηκε" if status == "RESTORED" else "Ενεργή αλλαγή"
            if str(_value(self.target, panel_row, 6) or "") != expected_status:
                raise RestoreAdapterPreflightError(f"THERAPIST_DAILY panel status mismatch at row {panel_row}")
            if _value(self.target, panel_row, 1) not in (None, ""):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY panel row has unexpected cell content in checkbox column at row {panel_row}"
                )
            expected_action_label = (
                "Επαναφορά σύντομα"
                if status == "ACTIVE" and change_type not in self._SUPPORTED_RESTORE_TYPES
                else None
            )
            if _value(self.target, panel_row, 7) not in (expected_action_label, None, ""):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY panel action cell mismatch at row {panel_row}"
                )
            if expected_action_label is not None and str(_value(self.target, panel_row, 7)) != expected_action_label:
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY pending-action label mismatch at row {panel_row}"
                )

        # The renderer clears the previous A:G panel block and appends the new
        # block after the last non-panel value. Refuse a non-terminal panel or
        # unrelated values inside its clear extent: rollback must rebuild the
        # exact same anchor without erasing any foreign content.
        for row in (start, start + 1, max(display_rows) + 1, max(display_rows) + 2):
            allowed = {1} if row == start else ({1, 2, 3, 4, 5, 6, 7} if row == start + 1 else set())
            for column in range(1, 8):
                if column not in allowed and _value(self.target, row, column) not in (None, ""):
                    raise RestoreAdapterPreflightError(
                        f"THERAPIST_DAILY ledger panel clear extent contains foreign data at {row},{column}"
                    )
        last_data = self.target.Cells.Find(
            What="*",
            After=self.target.Cells(1, 1),
            LookIn=-4123,
            LookAt=2,
            SearchOrder=1,
            SearchDirection=2,
            MatchCase=False,
        )
        if last_data is not None and int(last_data.Row) > max(display_rows) + 2:
            raise RestoreAdapterPreflightError(
                "THERAPIST_DAILY ledger panel is not terminal; refresh would move it and rollback could not restore its anchor"
            )

        current_shapes = self._shape_signature(self.target)
        owned = {str(item[0]): item for item in current_shapes if self._is_owned_shape(item)}
        if set(owned) != expected_owned_names:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY owned ledger controls do not match active ledger rows")
        for name, (display_row, action, form_type) in expected_row_actions.items():
            shape = owned[name]
            if int(shape[4]) != display_row or self._macro_action_name(shape[2]) != action or int(shape[11]) != form_type:
                raise RestoreAdapterPreflightError(f"THERAPIST_DAILY control contract mismatch for {name}")
        for prior_shape in previous_snapshot.shapes:
            if prior_shape[11] == 1 and prior_shape[12] == 1:
                retained = owned.get(str(prior_shape[0]))
                if retained is not None and retained[12] != 1:
                    raise RestoreAdapterPreflightError(
                        f"THERAPIST_DAILY selected checkbox state was not preserved: {prior_shape[0]}"
                    )
        bulk_row = max(display_rows) + 2
        for name, action in (
            ("ekaLedger_RestoreSelected", "RestoreSelectedDailyChanges"),
            ("ekaLedger_RestoreAll", "RestoreAllDailyChanges"),
        ):
            shape = owned[name]
            if int(shape[4]) != bulk_row or self._macro_action_name(shape[2]) != action:
                raise RestoreAdapterPreflightError(f"THERAPIST_DAILY bulk control mismatch for {name}")

        previous_foreign = tuple(item for item in previous_snapshot.shapes if not self._is_owned_shape(item))
        current_foreign = tuple(item for item in current_shapes if not self._is_owned_shape(item))
        if current_foreign != previous_foreign:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY foreign controls/shapes changed during ledger refresh")

    def preflight(self) -> None:
        self.source = _worksheet(self.source_workbook, self.sheet_name)
        self.target = _worksheet(self.target_workbook, self.sheet_name)
        _require_unprotected(self.target, self.sheet_name)
        if self.ledger_adapter.schema is None or self.ledger_adapter.schema.name != "MODERN_A_L":
            raise RestoreAdapterPreflightError(
                "Transactional THERAPIST_DAILY panel refresh currently requires the verified MODERN_A_L renderer"
            )
        if self.ledger_adapter.target_workbook is not self.target_workbook:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY and ledger adapters target different workbooks")
        try:
            validate_write_plan(self.write_plan)
        except Exception as exc:
            raise RestoreAdapterPreflightError(f"THERAPIST_DAILY preview write plan is not valid: {exc}") from exc
        source_path = Path(self.write_plan.workbook_path).resolve()
        target_path = Path(str(self.source_workbook.FullName)).resolve()
        if source_path != target_path:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY write plan does not belong to the supplied preview workbook")
        if any(patch.sheet != self.sheet_name for patch in self.patches):
            raise RestoreAdapterPreflightError("THERAPIST_DAILY adapter received a patch for another sheet")
        keys = [patch.normalized_key() for patch in self.patches]
        if len(keys) != len(set(keys)):
            raise RestoreAdapterPreflightError("THERAPIST_DAILY preview contains duplicate cell patches")
        expected_patch_cells = []
        for patch in self.patches:
            cell = self.target.Range(patch.cell)
            source_cell = self.source.Range(patch.cell)
            if bool(cell.MergeCells) or bool(source_cell.MergeCells):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY preview patch targets merged cell {patch.cell}"
                )
            if bool(cell.HasFormula) or bool(source_cell.HasFormula):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY preview patch targets formula cell {patch.cell}"
                )
            if patch.intent == WriteIntent.VALUE and source_cell.Value2 != patch.value:
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY preview value does not match manifest patch at {patch.cell}"
                )
            if patch.intent == WriteIntent.CLEAR and source_cell.Value2 not in (None, ""):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY preview clear does not match manifest patch at {patch.cell}"
                )
            if patch.intent == WriteIntent.PRESENTATION and source_cell.Value2 != cell.Value2:
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY presentation patch unexpectedly changes value at {patch.cell}"
                )
            panel_start, panel_end = self._panel_bounds()
            if (
                panel_start is not None
                and panel_end is not None
                and panel_start <= int(cell.Row) <= panel_end
                and 1 <= int(cell.Column) <= 7
            ):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY preview patch overlaps ledger panel cell {patch.cell}"
                )
            if patch.intent not in (WriteIntent.VALUE, WriteIntent.CLEAR, WriteIntent.PRESENTATION):
                raise RestoreAdapterPreflightError(
                    f"Unsupported THERAPIST_DAILY patch intent {patch.intent!r}"
                )
            expected_patch_cells.append((patch.cell, self._snapshot_cell(source_cell)))
        self._expected_patch_cells = tuple(expected_patch_cells)
        self._verify_embedded_renderer(self.source_workbook)
        self._verify_embedded_renderer(self.target_workbook)
        initial_panel = self._snapshot_panel()
        expected_widths = {"A": 8.0, "B": 28.0, "C": 24.0, "D": 24.0, "E": 30.0, "F": 18.0, "G": 21.0}
        if dict(initial_panel.column_widths) != expected_widths:
            raise RestoreAdapterPreflightError(
                "THERAPIST_DAILY panel column widths differ from the verified renderer contract"
            )
        self._verify_panel_rows_and_controls(initial_panel)

    def snapshot_owned_state(self) -> TherapistDailySnapshot:
        if self.target is None:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY adapter must preflight before snapshot")
        patch_cells = tuple(
            (patch.cell, self._snapshot_cell(self.target.Range(patch.cell)))
            for patch in self.patches
        )
        panel = self._snapshot_panel()
        self._panel_snapshot_before_commit = panel
        snapshot = TherapistDailySnapshot(
            patch_cells=patch_cells,
            panel=panel,
        )
        self._transaction_snapshot = snapshot
        return snapshot

    def _restore_checkbox_selections(self, panel_snapshot: TherapistPanelSnapshot) -> None:
        for shape_signature in panel_snapshot.shapes:
            name = str(shape_signature[0])
            form_type = shape_signature[11]
            control_value = shape_signature[12]
            if form_type != 1 or control_value != 1:
                continue
            try:
                shape = self.target.Shapes.Item(name)
                shape.ControlFormat.Value = 1
            except Exception:
                # A row restored by this transaction no longer has a checkbox.
                continue

    def commit_owned_state(self) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY adapter must preflight before commit")
        for patch in self.patches:
            self.backend._apply_patch(self.target_workbook, patch)
        if self._ledger_rows():
            try:
                self.target_workbook.Application.Run(
                    f"'{self.target_workbook.Name}'!RefreshDailyChangeLedgerView"
                )
            except Exception as exc:
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY ledger panel refresh failed: {exc}"
                ) from exc
            if self._panel_snapshot_before_commit is None:
                raise RestoreAdapterPreflightError("THERAPIST_DAILY pre-commit panel snapshot is unavailable")
            self._restore_checkbox_selections(self._panel_snapshot_before_commit)

    def verify_committed_state(self) -> None:
        if not self._expected_patch_cells and self.patches:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY expected preview patch snapshots are unavailable")
        for address, expected_snapshot in self._expected_patch_cells:
            if not self._cell_matches(self.target.Range(address), expected_snapshot):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY committed cell differs from verified preview at {address}"
                )
        if self._panel_snapshot_before_commit is None:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY panel snapshot is unavailable")
        self._verify_panel_rows_and_controls(self._panel_snapshot_before_commit)

    def restore_snapshot(self, snapshot: TherapistDailySnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY adapter must preflight before rollback")
        for address, cell_snapshot in snapshot.patch_cells:
            self._restore_cell(self.target.Range(address), cell_snapshot)

    def finalize_rollback(self, snapshot: TherapistDailySnapshot) -> None:
        if self._ledger_rows():
            try:
                self.target_workbook.Application.Run(
                    f"'{self.target_workbook.Name}'!RefreshDailyChangeLedgerView"
                )
            except Exception as exc:
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY ledger panel rollback refresh failed: {exc}"
                ) from exc
            self._restore_checkbox_selections(snapshot.panel)

    def verify_restored_snapshot(self, snapshot: TherapistDailySnapshot) -> None:
        for address, cell_snapshot in snapshot.patch_cells:
            if not self._cell_matches(self.target.Range(address), cell_snapshot):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY patch rollback verification failed at {address}"
                )
        current_panel = self._snapshot_panel()
        if current_panel.panel_start != snapshot.panel.panel_start or current_panel.panel_end != snapshot.panel.panel_end:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY panel anchor/extent rollback mismatch")
        if len(current_panel.panel_cells) != len(snapshot.panel.panel_cells):
            raise RestoreAdapterPreflightError(
                "THERAPIST_DAILY panel cell count rollback mismatch: "
                f"expected={len(snapshot.panel.panel_cells)}, actual={len(current_panel.panel_cells)}"
            )
        for (row, column, current_cell), (expected_row, expected_column, expected_cell) in zip(
            current_panel.panel_cells, snapshot.panel.panel_cells
        ):
            if (row, column) != (expected_row, expected_column):
                raise RestoreAdapterPreflightError(
                    "THERAPIST_DAILY panel cell coordinate rollback mismatch: "
                    f"expected=({expected_row},{expected_column}), actual=({row},{column})"
                )
            if not self._snapshots_match(current_cell, expected_cell):
                raise RestoreAdapterPreflightError(
                    f"THERAPIST_DAILY panel cells rollback mismatch at row {row}, column {column}"
                )
        if current_panel.column_widths != snapshot.panel.column_widths:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY panel column widths rollback mismatch")
        if current_panel.shapes != snapshot.panel.shapes:
            raise RestoreAdapterPreflightError("THERAPIST_DAILY controls/shapes rollback mismatch")
