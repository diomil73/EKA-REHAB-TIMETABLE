"""Independent saved-archive OOXML + native Excel read-only comparator.

Readback only. A matching archive does not prove that operational Apply or
finalization succeeded, authenticate a producer, or authorize a Journal phase.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import sys

from openpyxl import load_workbook

from .authoritative_commit import file_sha256
from .daily_input_draft_archive import ARCHIVE_SHEET, HEADERS as DRAFT_HEADERS
from .daily_input_applied_archive import (
    APPLIED_SHEET, HEADERS, AppliedArchiveUpdate,
    applied_archive_rows, decode_applied_rows, verify_applied_archive_readback,
)


class AppliedArchiveNativeReadbackError(RuntimeError):
    """Sanitized failure in a saved archive diagnostic."""


@dataclass(frozen=True)
class AppliedArchiveNativeReadback:
    workbook_sha256: str
    archive_dates: int
    archive_rows: int
    native_excel_version: str


def _literal(ws, row, col):
    cell = ws.Cells(row, col)
    if bool(cell.HasFormula):
        raise AppliedArchiveNativeReadbackError("Formula in applied archive")
    value = cell.Value2
    if type(value) is str and value in {
        "#REF!", "#VALUE!", "#N/A", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!",
    }:
        raise AppliedArchiveNativeReadbackError("Error in applied archive")
    return value


def _rows_from_native(ws, *, max_rows, sheet_name=APPLIED_SHEET):
    if str(ws.Name) != sheet_name or int(ws.Visible) != 2 or not bool(ws.ProtectContents):
        raise AppliedArchiveNativeReadbackError("Applied archive not protected and veryHidden")
    if sheet_name not in (APPLIED_SHEET, ARCHIVE_SHEET):
        raise AppliedArchiveNativeReadbackError("Unknown archive sheet")
    headers = DRAFT_HEADERS if sheet_name == ARCHIVE_SHEET else HEADERS
    if tuple(_literal(ws, 1, col) for col in range(1, 6)) != headers:
        raise AppliedArchiveNativeReadbackError("Applied archive headers changed")
    used = ws.UsedRange
    last = int(used.Row) + int(used.Rows.Count) - 1
    if last < 1 or last > max_rows:
        raise AppliedArchiveNativeReadbackError("Applied archive outside verified bounds")
    rows = []
    for row in range(2, last + 1):
        values = tuple(_literal(ws, row, col) for col in range(1, 6))
        if all(value is None for value in values):
            raise AppliedArchiveNativeReadbackError("Blank archive row inside used area")
        if any(value is None for value in values):
            raise AppliedArchiveNativeReadbackError("Partial applied archive row")
        for index in (1, 2):
            value = values[index]
            if type(value) is float and value.is_integer():
                values = values[:index] + (int(value),) + values[index + 1:]
        rows.append(values)
    return tuple(rows)


def verify_applied_archive_native_readonly(
    workbook_path: str | Path, *, expected_update: AppliedArchiveUpdate,
    excel_factory=None, max_rows: int = 10000,
) -> AppliedArchiveNativeReadback:
    """Compare exact prior-approved archive update on disk and through Excel COM.

    Caller-supplied expected_update must come from an earlier independent
    preflight, not from the source under examination. Never performs a write.
    """
    if type(expected_update) is not AppliedArchiveUpdate:
        raise AppliedArchiveNativeReadbackError("Expected archive plan is required")
    if type(max_rows) is not int or not 2 <= max_rows <= 100000:
        raise AppliedArchiveNativeReadbackError("Invalid archive read limit")
    try:
        path = Path(workbook_path).resolve(strict=True)
        if path.suffix.casefold() not in {".xlsm", ".xlsx"} or not path.is_file():
            raise AppliedArchiveNativeReadbackError("Saved Excel workbook required")
        expected_rows = expected_update.expected_rows
        # Independently validate canonical archive chunks before any COM use.
        if applied_archive_rows(decode_applied_rows(expected_rows)) != expected_rows:
            raise AppliedArchiveNativeReadbackError("Expected archive encoding invalid")
        before_hash = file_sha256(path)
        book = load_workbook(path, read_only=False, data_only=False, keep_vba=False)
        try:
            verify_applied_archive_readback(book[APPLIED_SHEET], expected_update)
        finally:
            book.close()
        if file_sha256(path) != before_hash:
            raise AppliedArchiveNativeReadbackError("Workbook changed during OOXML readback")
    except AppliedArchiveNativeReadbackError:
        raise
    except Exception:
        raise AppliedArchiveNativeReadbackError("Saved archive OOXML readback failed") from None

    if excel_factory is None:
        if sys.platform != "win32":
            raise AppliedArchiveNativeReadbackError("Native Excel requires Windows")
        try:
            import win32com.client
        except ImportError:
            raise AppliedArchiveNativeReadbackError("Native Excel COM unavailable") from None
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = None
    opened = None
    cleanup_failed = False
    version = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 3
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        version = str(getattr(app, "Version", "")).strip()
        if not version:
            raise AppliedArchiveNativeReadbackError("Excel version unavailable")
        opened = app.Workbooks.Open(
            str(path), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(opened.ReadOnly):
            raise AppliedArchiveNativeReadbackError("Excel open was not read-only")
        native_rows = _rows_from_native(
            opened.Worksheets(APPLIED_SHEET), max_rows=max_rows,
        )
        if native_rows != expected_rows:
            raise AppliedArchiveNativeReadbackError("Native archive differs from preflight")
        if applied_archive_rows(decode_applied_rows(native_rows)) != expected_rows:
            raise AppliedArchiveNativeReadbackError("Native archive decoding differs")
    except AppliedArchiveNativeReadbackError:
        raise
    except Exception:
        raise AppliedArchiveNativeReadbackError("Native archive readback failed") from None
    finally:
        if opened is not None:
            try:
                opened.Close(SaveChanges=False)
            except Exception:
                cleanup_failed = True
        if app is not None:
            try:
                app.Quit()
            except Exception:
                cleanup_failed = True
    if cleanup_failed:
        raise AppliedArchiveNativeReadbackError("Native Excel cleanup failed")
    if file_sha256(path) != before_hash:
        raise AppliedArchiveNativeReadbackError("Workbook changed during native readback")
    return AppliedArchiveNativeReadback(
        before_hash, len(expected_update.after), len(expected_rows), version,
    )
