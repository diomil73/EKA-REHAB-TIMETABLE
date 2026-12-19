"""Date-specific MASTER treatment/status contract and parent-only materialization.

The base writer and its structural checks remain unchanged. The daily view
explicitly distinguishes a recurring source formula from a temporary literal.
No whole-row clearing, source writes, Save or phase authorization occurs here.
"""
from __future__ import annotations

from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path

from openpyxl.utils.cell import get_column_letter
from rehab_core.daily_state import DailySessionStatus

from .master_daily_overlay import (
    build_master_daily_overlay_plan, _find_status_column, _treatment_column,
    _display_value, item_is_psychology,
)
from .daily_input_master_projection_readback import SOURCE_COLUMNS
from .writeback import WriteIntent


class MasterDailyProjectionError(RuntimeError):
    """Invalid or inconsistent dated MASTER projection."""


@dataclass(frozen=True)
class MasterDailyCell:
    row: int
    column: int
    formula: str | None
    literal: str | None
    strike: bool
    effective_recurring: bool = False

    @property
    def address(self):
        return f"{get_column_letter(self.column)}{self.row}"


def master_daily_cell_map(cells, projection, status_column):
    """Validate exact scope, independently of any worksheet values."""
    if type(cells) is not tuple or status_column not in (11, 13):
        raise MasterDailyProjectionError("Immutable dated MASTER cells and supported schema required")
    base = {
        (item.target_row, col): f"=PATIENT_PLANNER!{source}{item.planner_row}"
        for item in projection
        for col, source in {**{k: v for k, v in SOURCE_COLUMNS.items() if k >= 4},
                            status_column: "E"}.items()
    }
    result = {}
    for item in cells:
        if type(item) is not MasterDailyCell:
            raise MasterDailyProjectionError("Invalid MASTER cell expectation")
        key = (item.row, item.column)
        if (key not in base or key in result or type(item.strike) is not bool
                or type(item.effective_recurring) is not bool
                or (item.formula is None) == (item.literal is None)):
            raise MasterDailyProjectionError("Malformed or out-of-scope MASTER cell")
        if item.formula is not None:
            if item.formula != base[key] or item.effective_recurring or item.column == status_column and item.strike:
                raise MasterDailyProjectionError("Incorrect canonical MASTER formula")
        elif (type(item.literal) is not str or not item.literal.strip()
              or item.literal.startswith("=") or (item.strike and not item.effective_recurring)
              or (item.effective_recurring and item.column == status_column)):
            raise MasterDailyProjectionError("Invalid temporary MASTER literal")
        result[key] = item
    if set(result) != set(base):
        raise MasterDailyProjectionError("Incomplete dated MASTER projection scope")
    return result


def build_master_daily_cells(workbook_path, *, service_date, projection, entries, states,
                             patients, provider_labels=None, stable_entries=None):
    """Construct exact post-overlay formulas/literals and strike expectations.

    Reuse the established daily renderer; unchanged treatment/status cells
    retain the canonical formula. Changed dated recurrence is displayed from
    the independently supplied baseline and effective assignments.
    """
    entries, states = tuple(entries), tuple(states)
    if type(service_date) is not date or any(s.session_date != service_date for s in states):
        raise MasterDailyProjectionError("Exact MASTER service date required")
    status = _find_status_column(Path(workbook_path))
    if status not in (11, 13):
        raise MasterDailyProjectionError("Unsupported MASTER schema")
    base = [
        MasterDailyCell(item.target_row, col, f"=PATIENT_PLANNER!{source}{item.planner_row}", None, False)
        for item in projection
        for col, source in {**{k: v for k, v in SOURCE_COLUMNS.items() if k >= 4},
                            status: "E"}.items()
    ]
    by_address = {item.address: item for item in base}
    # A formula links to the immutable baseline planner cell, not to
    # a date-effective recurring event. Only independently resolved, changed
    # assignments get a literal; unchanged cells retain their source links.
    if stable_entries is not None:
        stable = tuple(stable_entries)
        by_id = {entry.base_entry_id: entry for entry in stable}
        if len(by_id) != len(stable):
            raise MasterDailyProjectionError("Duplicate baseline assignment identity")
        row_by_patient = {item.patient_id: item.target_row for item in projection}
        for entry in entries:
            if entry.patient_id not in row_by_patient:
                continue
            original = by_id.get(entry.base_entry_id)
            if original is None or (entry.patient_id, entry.treatment) != (original.patient_id, original.treatment):
                raise MasterDailyProjectionError("Effective MASTER assignment identity changed")
            if (entry.start_time, entry.day_pattern, entry.therapist_id) == (
                    original.start_time, original.day_pattern, original.therapist_id):
                continue
            # K psychology is owned by a different renderer, not D:J. Do not
            # silently display a stale psychology event or collapse granular
            # weekly treatment assignments into one unapproved literal.
            if item_is_psychology(entry.treatment):
                raise MasterDailyProjectionError("Dated psychology change needs its own MASTER renderer")
            column = _treatment_column(entry.treatment)
            same = tuple(e for e in entries if e.patient_id == entry.patient_id
                         and not item_is_psychology(e.treatment)
                         and _treatment_column(e.treatment) == column)
            if len(same) != 1:
                raise MasterDailyProjectionError("Dated multi-assignment MASTER display is ambiguous")
            key = f"{get_column_letter(column)}{row_by_patient[entry.patient_id]}"
            old = by_address[key]
            labels = provider_labels or {}
            provider = labels.get(entry.therapist_id, entry.therapist_id) or ""
            literal = _display_value(effective_time=entry.start_time,
                                     day_pattern=entry.day_pattern, effective_provider=provider)
            by_address[key] = replace(old, formula=None, literal=literal, effective_recurring=True)
    overlay = build_master_daily_overlay_plan(
        workbook_path, base_entries=entries, states=states, patients=patients,
        provider_labels=provider_labels, master_projection_rows=projection,
    )
    for patch in overlay.write_plan.patches:
        old = by_address.get(patch.cell)
        if patch.sheet != "MASTER_SCHEDULE" or old is None:
            raise MasterDailyProjectionError("Overlay escapes dated MASTER contract")
        if patch.intent == WriteIntent.PRESENTATION and patch.strike_through:
            new = replace(old, strike=True)
        elif patch.intent == WriteIntent.VALUE and type(patch.value) is str:
            new = MasterDailyCell(old.row, old.column, None, patch.value, False)
        else:
            raise MasterDailyProjectionError("Unsupported MASTER daily overlay intent")
        by_address[patch.cell] = new
    cells = tuple(by_address[item.address] for item in base)
    master_daily_cell_map(cells, projection, status)
    return cells


def _matches(cell, expected):
    if expected.formula is not None:
        return bool(cell.HasFormula) and str(cell.Formula) == expected.formula
    return not bool(cell.HasFormula) and cell.Value2 == expected.literal


def stage_master_daily_cells(workbook, *, before, after, projection, status_column):
    """Apply changed daily cells on the parent's already-open workbook.

    The caller must bind the live workbook and exact prior state to a verified
    checkpoint and authorize the operation. Non-matching prior data fail before
    any writes. Excel formula properties, never Value, restore source links.
    """
    old = master_daily_cell_map(before, projection, status_column)
    new = master_daily_cell_map(after, projection, status_column)
    if bool(workbook.ReadOnly):
        raise MasterDailyProjectionError("Writable parent workbook required")
    ws = workbook.Worksheets("MASTER_SCHEDULE")
    for key, expected in old.items():
        cell = ws.Cells(*key)
        if not _matches(cell, expected) or cell.Font.Strikethrough != expected.strike:
            raise MasterDailyProjectionError("Live MASTER differs from independently expected prior cells")
    changed = tuple(key for key in old if old[key] != new[key])
    for key in changed:
        cell = ws.Cells(*key)
        item = new[key]
        if item.formula is not None:
            cell.Formula = item.formula
        else:
            cell.Value2 = item.literal
            cell.WrapText = True
        cell.Font.Strikethrough = item.strike
    for key, expected in new.items():
        cell = ws.Cells(*key)
        if not _matches(cell, expected) or cell.Font.Strikethrough != expected.strike:
            raise MasterDailyProjectionError("Post-stage MASTER verification differs")
    return tuple(new[key].address for key in changed)
