from datetime import time

import pytest

from rehab_excel.patient_program_current import parse_current_records


def test_current_parser_preserves_repeated_treatment_rows_in_order():
    rows = parse_current_records(
        [
            "OK\\tP001",
            "CURRENT\\tΨυχ\\tΔε\\t10:00\\t",
            "CURRENT\\tΨυχ\\tΤε\\t10:00\\t",
            "CURRENT\\tΨυχ\\tΠα\\t12:00\\tΧειροκίνητο όνομα",
        ]
    )

    assert [(row.treatment, row.day_pattern, row.start_time, row.therapist_name) for row in rows] == [
        ("Ψυχ", "Δε", time(10, 0), ""),
        ("Ψυχ", "Τε", time(10, 0), ""),
        ("Ψυχ", "Πα", time(12, 0), "Χειροκίνητο όνομα"),
    ]


def test_current_parser_ignores_non_current_protocol_records():
    assert parse_current_records(
        ["OK\\tP001", "TREATMENT\\t1\\tΨυχ\\tpsychologist\\t0"]
    ) == ()


@pytest.mark.parametrize(
    "record",
    [
        "CURRENT\\tΨυχ\\tΔε",
        "CURRENT\\tΨυχ\\t\\t10:00\\t",
        "CURRENT\\tΨυχ\\tΔε\\t25:99\\t",
    ],
)
def test_current_parser_rejects_incomplete_or_invalid_current_rows(record):
    with pytest.raises(ValueError):
        parse_current_records([record])
