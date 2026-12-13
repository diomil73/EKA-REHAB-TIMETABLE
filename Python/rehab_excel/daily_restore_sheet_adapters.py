from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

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
                if column in (self.schema.status_column, self.schema.restored_at_column):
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
        return LedgerSnapshot(cells=tuple(
            (target_row, column, _value(self.target, target_row, column))
            for _, target_row in self._rows
            for column in (self.schema.status_column, self.schema.restored_at_column)
        ))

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

    def verify_restored_snapshot(self, snapshot: LedgerSnapshot) -> None:
        if self.target is None:
            raise RestoreAdapterPreflightError("Ledger adapter must preflight before rollback verification")
        actual = tuple(
            (row, column, _value(self.target, row, column))
            for row, column, _ in snapshot.cells
        )
        if actual != snapshot.cells:
            raise RestoreAdapterPreflightError("Ledger rollback verification failed")
