"""Pure tests for unwired, nonmutating restore trailing-bound geometry."""
import pytest

from rehab_core.restore_trailing_range_geometry import (
    CellRectangle,
    proposed_trailing_ranges,
)


@pytest.mark.parametrize(
    ("source", "target", "expected"),
    [
        ((2, 1), (20, 1), (CellRectangle(3, 1, 20, 1),)),
        ((2, 1), (2, 4), (CellRectangle(1, 2, 2, 4),)),
        (
            (2, 1), (20, 4),
            (CellRectangle(3, 1, 20, 4), CellRectangle(1, 2, 2, 4)),
        ),
        ((20, 4), (2, 1), ()),
        ((2, 1), (2, 1), ()),
        ((1, 1), (1, 16384), (CellRectangle(1, 2, 1, 16384),)),
        ((1, 1), (1048576, 1), (CellRectangle(2, 1, 1048576, 1),)),
    ],
)
def test_candidate_geometry(source, target, expected):
    assert proposed_trailing_ranges(
        source_last_row=source[0], source_last_column=source[1],
        target_last_row=target[0], target_last_column=target[1],
    ) == expected


@pytest.mark.parametrize(
    "extent",
    [(0, 1), (1, 0), (-1, 2), (1048577, 1), (1, 16385)],
)
def test_invalid_extents_rejected(extent):
    with pytest.raises(ValueError):
        proposed_trailing_ranges(
            source_last_row=extent[0], source_last_column=extent[1],
            target_last_row=2, target_last_column=2,
        )


def test_trailing_ranges_exclude_source_and_do_not_overlap():
    for source_row in (1, 2, 9):
        for source_col in (1, 4, 8):
            for target_row in (1, 3, 11):
                for target_col in (1, 5, 10):
                    rectangles = proposed_trailing_ranges(
                        source_last_row=source_row,
                        source_last_column=source_col,
                        target_last_row=target_row,
                        target_last_column=target_col,
                    )
                    occupied = set()
                    for rect in rectangles:
                        for row in range(rect.top, rect.bottom + 1):
                            for col in range(rect.left, rect.right + 1):
                                assert row > source_row or col > source_col
                                assert (row, col) not in occupied
                                occupied.add((row, col))
                    expected = {
                        (row, col)
                        for row in range(1, target_row + 1)
                        for col in range(1, target_col + 1)
                        if row > source_row or col > source_col
                    }
                    assert occupied == expected
