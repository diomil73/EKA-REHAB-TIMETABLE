"""Independent native-Excel read-only MASTER projection diagnostic.

This diagnostic layers Excel-evaluated identity readback over the existing
saved-OOXML formula-link audit. Expected MasterProjectionRow facts must come
from an independently validated preflight, never from MASTER_SCHEDULE itself.
It is a diagnostic only: it does not verify therapist projections, assignment
membership, trusted attestation, journal transitions or Apply authorization.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from openpyxl.utils.cell import column_index_from_string
import sys

from .authoritative_commit import file_sha256
from .daily_input_master_projection_readback import (
    SOURCE_COLUMNS,
    MasterProjectionSavedReadbackError,
    verify_master_projection_saved_readback,
)
from .master_projection import MasterProjectionRow


class MasterProjectionNativeReadbackError(RuntimeError):
    """Native Excel MASTER projection readback failed closed."""


@dataclass(frozen=True)
class MasterProjectionNativeReadback:
    workbook_sha256: str
    projected_rows: int
    header_row: int
    status_column: int
    native_excel_version: str
    formula_cells_checked: int = 0
    evaluated_cells_checked: int = 0


def _text(value: object) -> str:
    if value is None:
        return ""
    if type(value) is str:
        return value.strip()
    return str(value).strip()


def _truthy(value: object) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return str(value).strip().upper() in {"1", "1.0"}
    return _text(value).upper() in {"Ν", "N", "YES", "Y", "TRUE", "1"}


def _same_native_value(actual: object, expected: object) -> bool:
    if actual is None or expected is None:
        return actual is None and expected is None
    if type(actual) is bool or type(expected) is bool:
        return type(actual) is bool and type(expected) is bool and actual is expected
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        return float(actual) == float(expected)
    return type(actual) is str and type(expected) is str and actual == expected


def _source_literal(ws, row: int, column: str, *, workbook=None) -> object:
    try:
        cell = ws.Cells(row, column_index_from_string(column))
        value = cell.Value2
        if bool(cell.HasFormula):
            # Real H10 planner identity columns are canonical PATIENTS mirrors.
            # Do not accept arbitrary formulas or trust the cached result.
            from .daily_input_source_native_capture import _planner_formula_source
            if workbook is None:
                raise MasterProjectionNativeReadbackError("Native PATIENT_PLANNER source contains a formula")
            source_row, source_col, _, guarded = _planner_formula_source(
                f"{column}{row}", str(cell.Formula).lstrip("="),
            )
            patient_ws = workbook.Worksheets("PATIENTS")
            original = patient_ws.Cells(source_row, source_col)
            name = patient_ws.Cells(source_row, 3)
            if bool(original.HasFormula) or bool(name.HasFormula):
                raise MasterProjectionNativeReadbackError("Native PATIENTS identity must be literal")
            expected = original.Value2
            if guarded and name.Value2 in (None, ""):
                expected = ""
            elif expected is None:
                expected = 0  # Excel direct link to a genuinely empty cell.
            if not _same_native_value(value, expected):
                raise MasterProjectionNativeReadbackError("Native PATIENT_PLANNER identity link result differs")
    except MasterProjectionNativeReadbackError:
        raise
    except Exception as exc:
        raise MasterProjectionNativeReadbackError("Native PATIENT_PLANNER source value unavailable") from exc
    if type(value) is str and value.startswith("#"):
        raise MasterProjectionNativeReadbackError("Native PATIENT_PLANNER source contains an Excel error")
    return value


def _formula(cell, expected: str) -> None:
    try:
        if not bool(cell.HasFormula):
            raise MasterProjectionNativeReadbackError("Native MASTER formula missing")
        actual = _text(cell.Formula).replace("$", "").casefold()
    except MasterProjectionNativeReadbackError:
        raise
    except Exception as exc:
        raise MasterProjectionNativeReadbackError("Native MASTER formula cannot be inspected") from exc
    if actual != expected.casefold():
        raise MasterProjectionNativeReadbackError("Native MASTER formula linkage mismatch")


def _value(cell) -> object:
    try:
        if bool(cell.HasFormula) is False:
            raise MasterProjectionNativeReadbackError("Native MASTER expected formula is absent")
        value = cell.Value2
    except MasterProjectionNativeReadbackError:
        raise
    except Exception as exc:
        raise MasterProjectionNativeReadbackError("Native MASTER evaluated value unavailable") from exc
    if type(value) is str and value.startswith("#"):
        raise MasterProjectionNativeReadbackError("Native MASTER contains an Excel error")
    return value


def verify_master_projection_native_readonly(
    workbook_path: str | Path,
    *,
    expected_projection: tuple[MasterProjectionRow, ...],
    daily_cells: tuple | None = None,
    excel_factory=None,
) -> MasterProjectionNativeReadback:
    """Compare saved OOXML links and native Excel-evaluated identity fields.

    The native instance is fresh, macro-disabled, read-only, and always closed
    without saving. The room, patient display identity, status, expanded-schema psychology K and
    blank afternoon L are checked against independent preflight expectations.
    This does not claim that all MASTER columns or any therapist projection
    have been verified.
    """
    if type(expected_projection) is not tuple:
        raise MasterProjectionNativeReadbackError("Immutable independent MASTER expectations required")
    if any(
        type(item) is not MasterProjectionRow
        or type(item.infectious) is not bool
        or type(item.room) is not str
        or type(item.display_name) is not str
        or (item.status is not None and type(item.status) is not str)
        for item in expected_projection
    ):
        raise MasterProjectionNativeReadbackError("Invalid independent MASTER expectation")
    try:
        source = Path(workbook_path).resolve(strict=True)
        if not source.is_file() or source.suffix.casefold() != ".xlsm":
            raise MasterProjectionNativeReadbackError("Existing saved XLSM required")
        before_hash = file_sha256(source)
        verify_master_projection_saved_readback(
            source, expected_projection=expected_projection, daily_cells=daily_cells,
        )
    except MasterProjectionNativeReadbackError:
        raise
    except MasterProjectionSavedReadbackError as exc:
        raise MasterProjectionNativeReadbackError("Saved OOXML MASTER structure failed") from exc
    except Exception as exc:
        raise MasterProjectionNativeReadbackError("Saved MASTER evidence unavailable") from exc

    if excel_factory is None:
        if sys.platform != "win32":
            raise MasterProjectionNativeReadbackError("Native MASTER verification requires Windows")
        try:
            import win32com.client  # type: ignore[import-not-found]
        except ImportError:
            raise MasterProjectionNativeReadbackError("Native Excel COM unavailable") from None
        excel_factory = lambda: win32com.client.DispatchEx("Excel.Application")

    app = None
    book = None
    cleanup_failed = False
    result = None
    try:
        app = excel_factory()
        app.AutomationSecurity = 3
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        version = _text(getattr(app, "Version", None))
        if not version:
            raise MasterProjectionNativeReadbackError("Native Excel version unavailable")
        book = app.Workbooks.Open(
            str(source), UpdateLinks=0, ReadOnly=True,
            AddToMru=False, IgnoreReadOnlyRecommended=True,
        )
        if not bool(book.ReadOnly):
            raise MasterProjectionNativeReadbackError("Native Excel workbook is not read-only")
        ws = book.Worksheets("MASTER_SCHEDULE")
        planner_ws = book.Worksheets("PATIENT_PLANNER")

        headers = []
        for row in range(1, 11):
            if (_text(ws.Cells(row, 2).Value).casefold() == "θάλαμος".casefold()
                    and _text(ws.Cells(row, 3).Value).casefold() == "ασθενής".casefold()):
                headers.append(row)
        if len(headers) != 1:
            raise MasterProjectionNativeReadbackError("Native MASTER header missing or ambiguous")
        header = headers[0]
        k = _text(ws.Cells(header, 11).Value).casefold()
        l = _text(ws.Cells(header, 12).Value).casefold()
        m = _text(ws.Cells(header, 13).Value).casefold()
        if k == "κατάσταση".casefold():
            status_col = 11
        elif (k == "ψυχολογοι".casefold()
              and l == "απογευματινο προγραμμα".casefold()
              and m == "κατάσταση".casefold()):
            status_col = 13
        else:
            raise MasterProjectionNativeReadbackError("Native MASTER schema unsupported")
        expanded_schema = status_col == 13
        if expanded_schema and any(
            type(item.psychology_display) is not str
            for item in expected_projection
        ):
            raise MasterProjectionNativeReadbackError(
                "Expanded MASTER requires independent psychology expectations"
            )
        if not expanded_schema and any(
            item.psychology_display is not None
            for item in expected_projection
        ):
            raise MasterProjectionNativeReadbackError(
                "Legacy MASTER cannot accept expanded psychology expectations"
            )

        daily_map = {}
        if daily_cells is not None:
            from .master_daily_projection import master_daily_cell_map
            daily_map = master_daily_cell_map(daily_cells, expected_projection, status_col)

        formula_cells_checked = 0
        evaluated_cells_checked = 0
        for item in expected_projection:
            row = item.target_row
            expected_identity = item.display_name
            if item.responsible_doctor:
                expected_identity = f"{item.display_name}\n✚ {item.responsible_doctor}"
            actual_identity = ""

            for column, source_column in SOURCE_COLUMNS.items():
                cell = ws.Cells(row, column)
                if column == 3 and item.responsible_doctor:
                    if bool(cell.HasFormula):
                        raise MasterProjectionNativeReadbackError("Native doctor identity must be a literal")
                    actual_identity = _text(cell.Value)
                    if actual_identity != expected_identity.strip():
                        raise MasterProjectionNativeReadbackError("Native MASTER patient/doctor identity differs from preflight")
                    evaluated_cells_checked += 1
                    continue

                dated = daily_map.get((row, column))
                if dated is not None:
                    if cell.Font.Strikethrough != dated.strike:
                        raise MasterProjectionNativeReadbackError("Native MASTER daily strike mismatch")
                    if dated.literal is not None:
                        if bool(cell.HasFormula) or cell.Value2 != dated.literal:
                            raise MasterProjectionNativeReadbackError("Native MASTER daily literal mismatch")
                        evaluated_cells_checked += 1
                        continue

                _formula(cell, f"=PATIENT_PLANNER!{source_column}{item.planner_row}")
                value = _value(cell)
                source_value = _source_literal(planner_ws, item.planner_row, source_column, workbook=book)
                if not _same_native_value(value, 0 if source_value is None else source_value):
                    raise MasterProjectionNativeReadbackError("Native MASTER formula result differs from PATIENT_PLANNER source")
                formula_cells_checked += 1
                evaluated_cells_checked += 1
                if column == 1 and _truthy(value) is not item.infectious:
                    raise MasterProjectionNativeReadbackError("Native MASTER infectious flag differs from preflight")
                if column == 2 and _text(value) != item.room.strip():
                    raise MasterProjectionNativeReadbackError("Native MASTER room value differs from preflight")
                if column == 3:
                    actual_identity = _text(value)
                    if actual_identity != expected_identity.strip():
                        raise MasterProjectionNativeReadbackError("Native MASTER patient identity differs from preflight")

            status_cell = ws.Cells(row, status_col)
            dated_status = daily_map.get((row, status_col))
            if dated_status is not None and status_cell.Font.Strikethrough != dated_status.strike:
                raise MasterProjectionNativeReadbackError("Native MASTER daily status strike mismatch")
            if dated_status is not None and dated_status.literal is not None:
                if bool(status_cell.HasFormula) or status_cell.Value2 != dated_status.literal:
                    raise MasterProjectionNativeReadbackError("Native MASTER daily status literal mismatch")
            else:
                _formula(status_cell, f"=PATIENT_PLANNER!E{item.planner_row}")
                status_value = _value(status_cell)
                source_status = _source_literal(planner_ws, item.planner_row, "E", workbook=book)
                if not _same_native_value(status_value, 0 if source_status is None else source_status):
                    raise MasterProjectionNativeReadbackError("Native MASTER status formula result differs from PATIENT_PLANNER source")
                actual_status = "" if source_status is None else _text(status_value)
                formula_cells_checked += 1
                if actual_status != _text(item.status):
                    raise MasterProjectionNativeReadbackError("Native MASTER status differs from preflight")
            evaluated_cells_checked += 1

            if expanded_schema:
                psychology_cell = ws.Cells(row, 11)
                try:
                    if bool(psychology_cell.HasFormula):
                        raise MasterProjectionNativeReadbackError(
                            "Native MASTER psychology must be a literal projection"
                        )
                    actual_psychology = _text(psychology_cell.Value)
                except MasterProjectionNativeReadbackError:
                    raise
                except Exception as exc:
                    raise MasterProjectionNativeReadbackError(
                        "Native MASTER psychology value unavailable"
                    ) from exc
                if actual_psychology != item.psychology_display:
                    raise MasterProjectionNativeReadbackError(
                        "Native MASTER psychology differs from independent preflight"
                    )
                evaluated_cells_checked += 1

                afternoon_cell = ws.Cells(row, 12)
                try:
                    if bool(afternoon_cell.HasFormula) or afternoon_cell.Value not in (None, ""):
                        raise MasterProjectionNativeReadbackError(
                            "MASTER afternoon column must remain blank until approved"
                        )
                except MasterProjectionNativeReadbackError:
                    raise
                except Exception as exc:
                    raise MasterProjectionNativeReadbackError(
                        "Native MASTER afternoon cell unavailable"
                    ) from exc

        result = MasterProjectionNativeReadback(
            workbook_sha256=before_hash,
            projected_rows=len(expected_projection),
            header_row=header,
            status_column=status_col,
            native_excel_version=version,
            formula_cells_checked=formula_cells_checked,
            evaluated_cells_checked=evaluated_cells_checked,
        )
    except MasterProjectionNativeReadbackError:
        raise
    except Exception as exc:
        raise MasterProjectionNativeReadbackError("Independent native Excel MASTER readback failed") from exc
    finally:
        if book is not None:
            try:
                book.Close(SaveChanges=False)
            except Exception:
                cleanup_failed = True
        if app is not None:
            try:
                app.Quit()
            except Exception:
                cleanup_failed = True
    if cleanup_failed:
        raise MasterProjectionNativeReadbackError("Native Excel MASTER cleanup failed")
    if file_sha256(source) != before_hash:
        raise MasterProjectionNativeReadbackError("Workbook bytes changed during native MASTER readback")
    return result
