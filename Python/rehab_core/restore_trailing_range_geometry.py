"""Pure candidate geometry for source-vs-target trailing-cell cleanup.

This module does NOT open workbooks or modify cells. It models only the
difference between two A1-anchored rectangular meaningful extents, producing
at most two nonoverlapping ranges outside the source rectangle.

WARNING: Geometry is not business authorization. An extra target value can
belong to a legitimate formula, protected panel, merged region or control
area. Callers must validate worksheet-specific scope before any clear.
This planner is not wired into the DIOMIL Restore implementation.
"""
from __future__ import annotations

from dataclasses import dataclass

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384


@dataclass(frozen=True)
class CellRectangle:
    top: int
    left: int
    bottom: int
    right: int

    def __post_init__(self) -> None:
        if not (1 <= self.top <= self.bottom <= EXCEL_MAX_ROWS):
            raise ValueError("Invalid row bounds")
        if not (1 <= self.left <= self.right <= EXCEL_MAX_COLUMNS):
            raise ValueError("Invalid column bounds")


def proposed_trailing_ranges(
    *, source_last_row: int, source_last_column: int,
    target_last_row: int, target_last_column: int,
) -> tuple[CellRectangle, ...]:
    """Return target A1 extent outside source A1 extent, without mutating.

    First a bottom band, then the right band in rows overlapping the source.
    Never returns a rectangle intersecting source A1:source_last_cell.
    """
    for row, col in (
        (source_last_row, source_last_column),
        (target_last_row, target_last_column),
    ):
        CellRectangle(1, 1, row, col)

    result: list[CellRectangle] = []
    if target_last_row > source_last_row:
        result.append(CellRectangle(
            source_last_row + 1, 1, target_last_row, target_last_column
        ))
    if target_last_column > source_last_column:
        overlap_last_row = min(target_last_row, source_last_row)
        result.append(CellRectangle(
            1, source_last_column + 1,
            overlap_last_row, target_last_column,
        ))
    return tuple(result)
