from datetime import time
from pathlib import Path
import subprocess

import pytest
import sys

from tools import patient_program_bridge as bridge


def test_program_bridge_parser_accepts_config_command():
    parser = bridge.build_parser()
    args = parser.parse_args(
        ["config-vba", "dummy.xlsm", "--patient-id", "P001"]
    )
    assert args.command == "config-vba"
    assert args.patient_id == "P001"


def test_program_bridge_parser_accepts_completion_requests():
    parser = bridge.build_parser()
    args = parser.parse_args(
        [
            "complete-vba",
            "dummy.xlsm",
            "--patient-id",
            "P001",
            "--request",
            "ΦΘ|Δε-Τε-Πα|10:00|Φυσιο 1",
        ]
    )
    assert args.command == "complete-vba"
    assert args.request == ["ΦΘ|Δε-Τε-Πα|10:00|Φυσιο 1"]


def test_program_bridge_parser_accepts_validation_requests():
    parser = bridge.build_parser()
    args = parser.parse_args(
        [
            "validate-vba",
            "dummy.xlsm",
            "--patient-id",
            "P001",
            "--request",
            "ΦΘ|Δ|09:00|Φυσιο 1",
            "--request",
            "Λογο|Δ|09:00|",
        ]
    )
    assert args.command == "validate-vba"
    assert len(args.request) == 2


def test_program_bridge_is_direct_launchable_without_import_error():
    script = Path(bridge.__file__).resolve()
    completed = subprocess.run(
        [sys.executable, str(script), "--help"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    assert completed.returncode == 0
    assert "Patient program editor runtime bridge" in completed.stdout


def test_program_bridge_emits_every_treatment_provider_and_existing_program(monkeypatch, capsys):
    fake_draft = type(
        "Draft",
        (),
        {
            "patient_id": "P001",
            "treatments": (
                type(
                    "Spec",
                    (),
                    {
                        "treatment": "ΦΘ",
                        "provider_kind": "physiotherapist",
                        "requires_provider": True,
                        "provider_choices": ("Φυσιο 1", "Φυσιο 2"),
                    },
                )(),
                type(
                    "Spec",
                    (),
                    {
                        "treatment": "Ρομποτικό",
                        "provider_kind": "physiotherapist",
                        "requires_provider": False,
                        "provider_choices": ("Φυσιο 1", "Φυσιο 2"),
                    },
                )(),
                type(
                    "Spec",
                    (),
                    {
                        "treatment": "Εργο",
                        "provider_kind": "occupational_therapist",
                        "requires_provider": False,
                        "provider_choices": (),
                    },
                )(),
                type(
                    "Spec",
                    (),
                    {
                        "treatment": "Ανακλινόμενο",
                        "provider_kind": "none",
                        "requires_provider": False,
                        "provider_choices": (),
                    },
                )(),
            ),
        },
    )()
    fake_settings = type(
        "Settings",
        (),
        {
            "day_patterns": ("Δε-Τε-Πα",),
            "standard_timeslots": (time(10, 0),),
            "reclined_timeslots": (time(9, 30),),
        },
    )()
    existing = type(
        "Entry",
        (),
        {
            "patient_id": "P001",
            "treatment": "Εργο",
            "day_pattern": "Τρ-Πε",
            "start_time": time(11, 0),
            "therapist_id": "Χειροκίνητο Όνομα",
        },
    )()
    monkeypatch.setattr(bridge, "build_patient_program_draft", lambda *a, **k: fake_draft)
    monkeypatch.setattr(bridge, "read_settings", lambda *a, **k: fake_settings)
    monkeypatch.setattr(bridge, "read_base_schedule", lambda *a, **k: [existing])
    monkeypatch.setattr(
        bridge,
        "_read_patient_program_source_cells",
        lambda *a, **k: {"ΦΘ": "G2", "Ρομποτικό": "I2", "Εργο": "J2", "Ανακλινόμενο": "M2"},
    )

    bridge._emit_config(Path("dummy.xlsm"), "P001")
    output = capsys.readouterr().out

    assert "TREATMENT\t1\tΦΘ\tphysiotherapist\t1" in output
    assert "PROVIDER\tΦΘ\tΦυσιο 1" in output
    assert "SOURCE_CELL\tΦΘ\tG2" in output
    assert "TREATMENT\t2\tΡομποτικό\tphysiotherapist\t1" in output
    assert "PROVIDER\tΡομποτικό\tΦυσιο 1" in output
    assert "SOURCE_CELL\tΡομποτικό\tI2" in output
    assert "SOURCE_CELL\tΕργο\tJ2" in output
    assert "TREATMENT\t3\tΕργο\toccupational_therapist\t0" in output
    assert "TREATMENT\t4\tΑνακλινόμενο\tnone\t0" in output
    assert "CURRENT\tΕργο\tΤρ-Πε\t11:00\tΧειροκίνητο Όνομα" in output
    assert "DAY_PATTERN\tΔε-Τε-Πα" in output
    assert "STANDARD_SLOT\t10:00" in output
    assert "RECLINED_SLOT\t09:30" in output


def test_parse_completion_request_preserves_manual_time_and_provider():
    request = bridge._parse_request("ΦΘ|Δε-Τε-Πα|10:30|Φυσιο 2")
    assert request.treatment == "ΦΘ"
    assert request.day_pattern == "Δε-Τε-Πα"
    assert request.start_time == time(10, 30)
    assert request.provider_id == "Φυσιο 2"


def test_parse_completion_request_leaves_missing_day_for_solver():
    request = bridge._parse_request("ΕΦΑ|||")
    assert request.treatment == "ΕΦΑ"
    assert request.day_pattern is None
    assert request.start_time is None
    assert request.provider_id is None


def test_validation_reports_day_treatments_and_time_ranges(capsys):
    bridge._emit_validation(
        "P001",
        [
            "ΦΘ|Δ|09:00|Φυσιο 1",
            "Λογο|Δ|09:00|",
        ],
    )
    output = capsys.readouterr().out

    assert "CONFLICT\tΔευτέρα\tΦΘ\t09:00\tΛογο\t09:00\t" in output
    assert "Δευτέρα: ΦΘ 09:00-09:45 συγκρούεται με Λογο 09:00-09:45." in output


def test_validation_uses_real_duration_for_recliner_overlap(capsys):
    bridge._emit_validation(
        "P001",
        [
            "ΦΘ|Δ|09:15|Φυσιο 1",
            "Ανακλινόμενο|Δ|09:30|",
            "Εργο|Τρ|09:30|",
        ],
    )
    output = capsys.readouterr().out

    assert "ΦΘ 09:15-10:00" in output
    assert "Ανακλινόμενο 09:30-10:00" in output
    assert "Εργο" not in output


def test_validation_allows_adjacent_intervals(capsys):
    bridge._emit_validation(
        "P001",
        [
            "ΦΘ|Δ|09:15|Φυσιο 1",
            "Ανακλινόμενο|Δ|10:00|",
        ],
    )
    output = capsys.readouterr().out

    assert "CONFLICT" not in output


def test_completion_sends_missing_day_pattern_to_solver(monkeypatch, capsys):
    observed = {}
    assignment = type(
        "Assignment",
        (),
        {
            "treatment": "ΕΦΑ",
            "day_pattern": "Τρ-Πε",
            "start_time": time(10, 0),
            "therapist_id": "",
            "therapist_name": "",
            "workload_count": 0,
        },
    )()
    proposal = type("Proposal", (), {"assignments": (assignment,), "unresolved": ()})()

    def fake_solver(*args, requests, **kwargs):
        observed["requests"] = requests
        return proposal

    monkeypatch.setattr(bridge, "propose_automatic_patient_schedule", fake_solver)
    bridge._emit_completion(Path("dummy.xlsm"), "P001", ["ΕΦΑ|||"])
    output = capsys.readouterr().out

    assert observed["requests"][0].day_pattern is None
    assert "ASSIGNMENT\tΕΦΑ\tΤρ-Πε\t10:00\t\t\t0" in output


def test_completion_emits_solver_assignments(monkeypatch, capsys):
    assignment = type(
        "Assignment",
        (),
        {
            "treatment": "ΦΘ",
            "day_pattern": "Δε-Τε-Πα",
            "start_time": time(10, 0),
            "therapist_id": "T2",
            "therapist_name": "Φυσιο 2",
            "workload_count": 3,
        },
    )()
    proposal = type("Proposal", (), {"assignments": (assignment,), "unresolved": ()})()
    monkeypatch.setattr(
        bridge,
        "propose_automatic_patient_schedule",
        lambda *a, **k: proposal,
    )

    bridge._emit_completion(
        Path("dummy.xlsm"),
        "P001",
        ["ΦΘ|Δε-Τε-Πα|||"],
    )
    output = capsys.readouterr().out
    assert "ASSIGNMENT\tΦΘ\tΔε-Τε-Πα\t10:00\tT2\tΦυσιο 2\t3" in output


def test_grouped_bridge_parser_preserves_multiple_positional_groups():
    program, source_cell = bridge._parse_grouped_request(
        "Εργο|09:00/11:15|ΔΕ-ΤΕ/ΤΡ-ΠΕ|Χειροκίνητο όνομα|G2",
        patient_id="P001",
    )
    assert program.patient_id == "P001"
    assert program.treatment == "Εργο"
    assert program.clock_groups == "09:00/11:15"
    assert program.weekday_groups == "ΔΕ-ΤΕ/ΤΡ-ΠΕ"
    assert program.therapist_groups == "Χειροκίνητο όνομα"
    assert source_cell == "G2"


def test_grouped_bridge_emits_one_slot_record_per_weekday(capsys):
    bridge._emit_grouped_slots(
        "P001",
        ["Ψυχ|10:00/12:00|ΔΕ/ΠΑ||J2"],
    )
    output = capsys.readouterr().out.splitlines()
    assert output[0] == "OK\tP001"
    assert output[1:] == [
        "SLOT\tP001\tΨυχ\tΔΕ\t10:00\t\tJ2",
        "SLOT\tP001\tΨυχ\tΠΑ\t12:00\t\tJ2",
    ]


def test_grouped_bridge_rejects_missing_source_cell_and_misaligned_groups():
    with pytest.raises(ValueError, match="source cell"):
        bridge._emit_grouped_slots("P001", ["Εργο|09:00|ΔΕ||"])
    with pytest.raises(Exception, match="matching positional counts"):
        bridge._emit_grouped_slots("P001", ["Εργο|09:00/11:00|ΔΕ||G2"])



def test_source_cell_mapping_uses_exact_patient_row_and_treatment_time_header(tmp_path):
    from openpyxl import Workbook

    workbook_path = tmp_path / "source-cells.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "PATIENT_PLANNER"
    worksheet.append(["PatientID", "ΦΘ_Ώρα", "Εργο_Ώρα"])
    worksheet.append(["P000", None, None])
    worksheet.append(["P001", None, None])
    workbook.save(workbook_path)
    workbook.close()

    assert bridge._read_patient_program_source_cells(
        workbook_path,
        patient_id="P001",
        treatments=("ΦΘ", "Εργο"),
    ) == {"ΦΘ": "B3", "Εργο": "C3"}


def test_source_cell_mapping_fails_closed_for_duplicate_patient_rows(tmp_path):
    from openpyxl import Workbook

    workbook_path = tmp_path / "duplicate-patient.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "PATIENT_PLANNER"
    worksheet.append(["PatientID", "ΦΘ_Ώρα"])
    worksheet.append(["P001", None])
    worksheet.append(["P001", None])
    workbook.save(workbook_path)
    workbook.close()

    with pytest.raises(ValueError, match="found 2"):
        bridge._read_patient_program_source_cells(
            workbook_path,
            patient_id="P001",
            treatments=("ΦΘ",),
        )


def test_source_cell_mapping_fails_closed_for_duplicate_or_missing_headers(tmp_path):
    from openpyxl import Workbook

    workbook_path = tmp_path / "bad-headers.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "PATIENT_PLANNER"
    worksheet.append(["PatientID", "ΦΘ_Ώρα", "ΦΘ_Ώρα"])
    worksheet.append(["P001", None, None])
    workbook.save(workbook_path)
    workbook.close()

    with pytest.raises(ValueError, match="duplicate header"):
        bridge._read_patient_program_source_cells(
            workbook_path,
            patient_id="P001",
            treatments=("ΦΘ",),
        )

    workbook.close()

    missing_path = tmp_path / "missing-header.xlsx"
    missing_workbook = Workbook()
    missing_worksheet = missing_workbook.active
    missing_worksheet.title = "PATIENT_PLANNER"
    missing_worksheet.append(["PatientID", "Εργο_Ώρα"])
    missing_worksheet.append(["P001", None])
    missing_workbook.save(missing_path)
    missing_workbook.close()
    with pytest.raises(ValueError, match="missing time header"):
        bridge._read_patient_program_source_cells(
            missing_path,
            patient_id="P001",
            treatments=("ΦΘ",),
        )



def test_editor_group_request_parser_reads_one_row_and_exact_source_cell():
    treatment, group, source_cell = bridge._parse_editor_group_request(
        "Εργο|ΔΕ-ΤΕ|09:00|Χειροκίνητο όνομα|G2"
    )
    assert treatment == "Εργο"
    assert group == ("ΔΕ-ΤΕ", "09:00", "Χειροκίνητο όνομα")
    assert source_cell == "G2"


def test_editor_group_expansion_bridge_groups_rows_by_treatment_and_preserves_order(capsys):
    bridge._emit_editor_grouped_slots(
        "P001",
        [
            "Εργο|ΔΕ-ΤΕ|09:00||G2",
            "Εργο|ΤΡ-ΠΕ|11:15||G2",
            "Ψυχ|ΠΑ|12:00|Χειροκίνητο όνομα|J2",
        ],
    )
    assert capsys.readouterr().out.splitlines() == [
        "OK\tP001",
        "SLOT\tP001\tΕργο\tΔΕ\t09:00\t\tG2",
        "SLOT\tP001\tΕργο\tΤΕ\t09:00\t\tG2",
        "SLOT\tP001\tΕργο\tΤΡ\t11:15\t\tG2",
        "SLOT\tP001\tΕργο\tΠΕ\t11:15\t\tG2",
        "SLOT\tP001\tΨυχ\tΠΑ\t12:00\tΧειροκίνητο όνομα\tJ2",
    ]


def test_editor_group_expansion_bridge_rejects_inconsistent_source_cell_mapping():
    with pytest.raises(ValueError, match="inconsistent source-cell"):
        bridge._emit_editor_grouped_slots(
            "P001",
            [
                "Εργο|ΔΕ|09:00||G2",
                "Εργο|ΤΡ|11:00||G3",
            ],
        )


def test_editor_group_expansion_bridge_rejects_cross_treatment_slot_collision():
    with pytest.raises(Exception, match="Patient slot conflict"):
        bridge._emit_editor_grouped_slots(
            "P001",
            [
                "Εργο|ΔΕ|09:00||G2",
                "Ψυχ|ΔΕ|09:00||J2",
            ],
        )


def test_editor_group_expansion_bridge_requires_at_least_one_group():
    with pytest.raises(ValueError, match="At least one editor group"):
        bridge._emit_editor_grouped_slots("P001", [])



def test_program_bridge_parser_accepts_editor_group_expansion_command():
    args = bridge.build_parser().parse_args(
        [
            "expand-editor-vba",
            "dummy.xlsm",
            "--patient-id",
            "P001",
            "--request",
            "Εργο|ΔΕ|09:00||G2",
        ]
    )
    assert args.command == "expand-editor-vba"
    assert args.request == ["Εργο|ΔΕ|09:00||G2"]


def test_editor_group_expansion_rejects_duration_overlap_between_different_treatments():
    with pytest.raises(ValueError, match="overlapping appointments"):
        bridge._emit_editor_grouped_slots(
            "P001",
            [
                "ΦΘ|ΔΕ|09:00|Φυσιο 1|G2",
                "Εργο|ΔΕ|09:30||J2",
            ],
        )


def test_editor_group_expansion_uses_reclined_thirty_minute_duration():
    with pytest.raises(ValueError, match="Ανακλινόμενο 09:30-10:00"):
        bridge._emit_editor_grouped_slots(
            "P001",
            [
                "ΦΘ|ΔΕ|09:15|Φυσιο 1|G2",
                "Ανακλινόμενο|ΔΕ|09:30||J2",
            ],
        )


def test_editor_group_expansion_allows_adjacent_duration_boundaries(capsys):
    bridge._emit_editor_grouped_slots(
        "P001",
        [
            "ΦΘ|ΔΕ|09:00|Φυσιο 1|G2",
            "Ανακλινόμενο|ΔΕ|09:45||J2",
        ],
    )
    output = capsys.readouterr().out
    assert output.startswith("OK\tP001\n")
    assert "SLOT\tP001\tΦΘ\tΔΕ\t09:00" in output
    assert "SLOT\tP001\tΑνακλινόμενο\tΔΕ\t09:45" in output


def test_program_bridge_parser_accepts_explicit_treatment_clear_requests():
    args = bridge.build_parser().parse_args(
        [
            "expand-editor-vba",
            "dummy.xlsm",
            "--patient-id",
            "P001",
            "--clear-treatment",
            "Εργο|G2",
        ]
    )
    assert args.clear_treatment == ["Εργο|G2"]


def test_editor_group_expansion_blocks_clear_only_all_program_empty_request():
    with pytest.raises(ValueError, match="CLEAR-only grouped programme is blocked"):
        bridge._emit_editor_grouped_slots("P001", [], ["Εργο|G2"])


def test_editor_group_expansion_emits_slots_and_explicit_clear_partitions(capsys):
    bridge._emit_editor_grouped_slots(
        "P001",
        ["Λογο|ΔΕ|10:00||H2"],
        ["Εργο|G2"],
    )
    lines = capsys.readouterr().out.splitlines()
    assert lines[0] == "OK\tP001"
    assert "SLOT\tP001\tΛογο\tΔΕ\t10:00\t\tH2" in lines
    assert "CLEAR\tP001\tΕργο\tG2" in lines


@pytest.mark.parametrize(
    "requests, clears, message",
    [
        (["Εργο|ΔΕ|09:00||G2"], ["Εργο|G2"], "both populated and explicitly cleared"),
        ([], ["Εργο|G2", "Εργο|G2"], "both populated and explicitly cleared"),
        ([], ["Άγνωστη|G2"], "unsupported treatment"),
        ([], ["Εργο|"], "blank source cell"),
        ([], ["Εργο|G2\tBAD"], "reserved record separator"),
    ],
)
def test_editor_group_expansion_rejects_ambiguous_clear_partitions(
    requests, clears, message
):
    with pytest.raises(ValueError, match=message):
        bridge._emit_editor_grouped_slots("P001", requests, clears)
