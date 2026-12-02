from pathlib import Path
import hashlib
import json
import zipfile

import pytest

from tools import diagnose_patient_program_transaction_synthetic_native as diagnostic


def test_synthetic_transaction_harness_creates_only_synthetic_patient_data():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'PATIENT_ID = "SYNTH-P001"' in source
    assert 'OTHER_PATIENT_ID = "SYNTH-P002"' in source
    assert '"Synthetic Patient One"' in source
    assert '"Synthetic Patient Two"' in source
    assert "def _build_synthetic_xlsx" in source


def test_synthetic_transaction_harness_has_single_and_multi_group_success_cases():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert '("ΔΕ", "09:00")' in source
    assert '("ΤΕ", "09:00")' in source
    assert '("ΤΡ", "11:00")' in source
    assert "Single-group legacy PATIENT_PLANNER mirror mismatch" in source
    assert "Multi-group legacy PATIENT_PLANNER cells were not cleared" in source
    assert "MASTER grouped readback mismatch" in source


def test_synthetic_transaction_harness_injects_failure_after_partial_master_write():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'Cells(2, 4).Value = "PARTIAL-WRITE"' in source
    assert "Injected synthetic failure after partial MASTER write" in source
    assert "Rollback did not restore PATIENT_PLANNER values" in source
    assert "Rollback did not restore PROGRAM_WEEKLY_SLOTS" in source
    assert "Rollback did not restore MASTER after partial renderer write" in source
    assert "Disk readback shows planner changed after rollback" in source


def test_synthetic_transaction_harness_never_accepts_or_opens_a_real_source_workbook():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def diagnose_synthetic_grouped_transaction(output_dir" in source
    assert '"--output-dir"' in source
    assert '"--source"' not in source
    assert "Workbook()" in source
    assert "create_probe_copy" not in source
    assert "patient-care" in source
    assert "SYNTH-" in source


def test_synthetic_transaction_harness_uses_isolated_excel_and_explicit_macro_scope():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "win32com.client.DispatchEx" in source
    assert "app.EnableEvents = False" in source
    assert "app.AutomationSecurity = 1" in source
    assert "app.AutomationSecurity = 2" not in source
    assert "app.AutomationSecurity = 3" in source
    assert "install_patient_program_master_render_module" in source
    assert "install_patient_program_transaction_module" in source
    assert "ReadOnly=True" in source
    assert "SaveChanges=False" in source


def test_synthetic_transaction_harness_keeps_other_patient_unchanged():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def _assert_other_patient_unchanged" in source
    assert "Other Synthetic Therapist" in source
    assert "OLD MASTER P002" in source
    assert "other synthetic patient rows unchanged" in source.lower()


def test_synthetic_transaction_outputs_are_exclusive_and_never_overwritten(tmp_path):
    output = tmp_path / "DIOMIL_SYNTH_GROUPED_SINGLE_20261130.xlsm"
    output.write_bytes(b"existing")
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "if any(path.exists() for path in outputs.values())" in source
    assert "Synthetic output collision; no overwrite" in source
    assert output.read_bytes() == b"existing"


def test_synthetic_native_harness_reads_back_exact_vba_sources_after_reopen():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def _component_source(" in source
    assert "def _assert_module_source(" in source
    assert "_assert_module_source(workbook, MASTER_RENDER_MODULE_NAME, MASTER_RENDER_MODULE_CODE)" in source
    assert "PATIENT_PROGRAM_TRANSACTION_MODULE_CODE" in source
    assert "VBA source readback mismatch after reopen" in source


def test_synthetic_rollback_checks_appended_row_and_event_state_restore():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "Rollback left an appended weekly row behind" in source
    assert "Disk readback shows appended row after rollback" in source
    assert "Rollback did not restore the prior disabled event state" in source


def test_synthetic_rollback_proves_injected_failure_was_reached_after_partial_write():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'Cells(2, 12).Value = "INJECTED-FAILURE-SEEN"' in source
    assert "Injected renderer failure was not reached after partial MASTER write" in source
    assert "Test-only injected failure marker was persisted" in source


def test_synthetic_native_harness_covers_efa_same_weekday_distinct_times():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'EFA_SOURCE_CELL = "R2"' in source
    assert r'f"SLOT\t{PATIENT_ID}\tΕΦΑ\tΔΕ\t09:00' in source
    assert r'f"SLOT\t{PATIENT_ID}\tΕΦΑ\tΔΕ\t10:00' in source
    assert "EFA multiple-clock legacy cells were not cleared" in source
    assert "EFA distinct start times did not round-trip" in source
    assert "_run_efa_repeated_day_case(outputs[\"efa_repeat\"])" in source


def test_efa_repeated_day_transaction_preserves_other_treatment_projection():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "Unchanged ΦΘ legacy mirror was modified by EFA transaction" in source
    assert "Unchanged ΦΘ MASTER projection was modified by EFA transaction" in source


def test_synthetic_native_harness_exercises_mixed_slot_clear_without_all_program_empty():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'f"CLEAR\\t{PATIENT_ID}\\tΦΘ\\t{SOURCE_CELL}"' in source
    assert 'f"SLOT\\t{PATIENT_ID}\\tΕργο\\tΔΕ\\t09:00\\t\\tL2"' in source
    assert "def _run_mixed_clear_case(output: Path)" in source
    assert '_run_mixed_clear_case(outputs["mixed_clear"])' in source
    assert '"clear_only"' not in source
    assert "Mixed clear did not preserve the replacement Εργο partition" in source
    assert "Mixed SLOT+CLEAR transaction + unaffected replacement partition: YES" in source



def test_synthetic_native_harness_rejects_overlap_with_legacy_only_planner_partition():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def _legacy_only_overlap_response" in source
    assert "def _assert_legacy_only_target_state" in source
    assert "def _run_legacy_only_overlap_rejection" in source
    assert "weekly_source.cell(2, column).value = None" in source
    assert 'planner_source.cell(2, 3).value = "Καθ/να"' in source
    assert 'planner_source.cell(2, 9).value = "Καθημερινά"' in source
    assert 'planner_source.cell(2, 11).value = "Καθημερινό"' in source
    assert 'planner_source.cell(2, 21).value = "Δ-Τρ-Τε-Πε-Π"' in source
    assert 'assert _cell_text(planner, 2, 21) == "Δ-Τρ-Τε-Πε-Π"' in source
    assert r'f"SLOT\t{PATIENT_ID}\tΕργο\tΤΡ\t08:30' in source
    assert "legacy-only patient schedule overlap" in source
    assert 'outputs["reject_legacy_only_overlap"]' in source
    assert "incoming_vs_legacy_only_partition_overlap_rejection" in source
    assert "Incoming slot checked against legacy-only PATIENT_PLANNER partitions: YES" in source



def test_synthetic_native_clear_harness_preserves_unrelated_treatment_projection():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    clear_block = source[
        source.index("def _run_mixed_clear_case"):
        source.index("def _run_rollback_case")
    ]
    assert "Explicit ΦΘ clear did not clear legacy PATIENT_PLANNER cells" in clear_block
    assert "Explicit ΦΘ clear did not clear MASTER display" in clear_block
    assert "Mixed clear did not preserve the single-group Εργο legacy mirror" in clear_block
    assert "Mixed clear did not render the replacement Εργο MASTER cell" in clear_block
    assert "_assert_other_patient_unchanged(workbook)" in clear_block

def test_rejection_harness_captures_vba_err_description_inside_excel():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert 'DIAGNOSTIC_ERROR_CAPTURE_MODULE_NAME = "DIOMILDiagnosticCapture"' in source
    assert "DIOMILCapturePersistError = CStr(Err.Number) & vbTab & Err.Description" in source
    assert "def _install_diagnostic_error_capture(workbook)" in source
    assert "def _invoke_with_captured_vba_error(app, workbook, response: str)" in source
    assert "_invoke_with_captured_vba_error(app, workbook, response)" in source
    assert "EXCEPTION_ARGS_REPR" not in source


def test_synthetic_native_harness_rejects_clear_then_slot_order_before_any_write():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def _clear_then_slot_same_treatment_response" in source
    assert r'f"CLEAR\t{PATIENT_ID}\tΦΘ\t{SOURCE_CELL}"' in source
    assert r'f"SLOT\t{PATIENT_ID}\tΦΘ\tΔΕ\t09:00' in source
    assert "Treatment cannot contain both SLOT and CLEAR records" in source
    assert 'outputs["reject_clear_slot_order"]' in source
    assert "def _assert_original_target_state" in source


def test_synthetic_native_harness_rejects_overlap_with_unchanged_treatment_partition():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert "def _overlap_with_unchanged_treatment_response" in source
    assert r'f"SLOT\t{PATIENT_ID}\tΕργο\tΔΕ\t08:30' in source
    assert "Grouped patient programme contains overlapping treatment intervals" in source
    assert 'outputs["reject_unchanged_overlap"]' in source
    assert "incoming_vs_unchanged_partition_overlap_rejection" in source



def test_synthetic_native_harness_refuses_existing_output_directory_without_touching_evidence(tmp_path, monkeypatch):
    monkeypatch.setattr(diagnostic.sys, "platform", "win32")
    existing = tmp_path / "prior-native-results"
    existing.mkdir()
    forensic = existing / "previous-failure.xlsm"
    forensic.write_bytes(b"PREVIOUS-OUTPUT-MUST-SURVIVE")

    with pytest.raises(FileExistsError):
        diagnostic.diagnose_synthetic_grouped_transaction(existing)

    assert forensic.read_bytes() == b"PREVIOUS-OUTPUT-MUST-SURVIVE"
    assert tuple(existing.iterdir()) == (forensic,)


def test_synthetic_native_harness_refuses_preexisting_empty_output_directory(tmp_path, monkeypatch):
    monkeypatch.setattr(diagnostic.sys, "platform", "win32")
    existing_empty = tmp_path / "precreated-output"
    existing_empty.mkdir()

    with pytest.raises(FileExistsError):
        diagnostic.diagnose_synthetic_grouped_transaction(existing_empty)

    assert list(existing_empty.iterdir()) == []


def _small_macro_enabled_zip(path: Path) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("xl/vbaProject.bin", b"SYNTHETIC-MACRO-PROJECT")
        archive.writestr("xl/workbook.xml", b"<workbook/>")


def test_synthetic_native_evidence_manifest_hashes_exact_eight_outputs(tmp_path):
    output = tmp_path / "synthetic-native"
    output.mkdir()
    outputs = {}
    for i in range(8):
        path = output / f"CASE_{i}.xlsm"
        _small_macro_enabled_zip(path)
        outputs[f"case_{i}"] = path
    manifest = diagnostic._write_verified_evidence_manifest(output, outputs)
    data = json.loads(manifest.read_text(encoding="utf-8"))
    assert data["case_count"] == 8
    assert data["operational_acceptance"] is False
    assert data["crash_durable_save_proven"] is False
    for case, path in outputs.items():
        actual = data["outputs"][case]
        assert actual["sha256"] == hashlib.sha256(path.read_bytes()).hexdigest()
        assert actual["size_bytes"] == path.stat().st_size
        assert actual["vba_project_present"] is True
    assert len(tuple(output.glob("*.xlsm"))) == 8


def test_synthetic_native_evidence_manifest_rejects_missing_case_without_receipt(tmp_path):
    output = tmp_path / "synthetic-native"
    output.mkdir()
    outputs = {}
    for i in range(7):
        path = output / f"CASE_{i}.xlsm"
        _small_macro_enabled_zip(path)
        outputs[f"case_{i}"] = path
    with pytest.raises(diagnostic.SyntheticPatientProgramNativeError, match="eight"):
        diagnostic._write_verified_evidence_manifest(output, outputs)
    assert not (output / "DIOMIL_SYNTH_GROUPED_EVIDENCE.json").exists()


def test_synthetic_native_evidence_manifest_rejects_corrupt_xlsm_and_preserves_it(tmp_path):
    output = tmp_path / "synthetic-native"
    output.mkdir()
    outputs = {}
    for i in range(8):
        path = output / f"CASE_{i}.xlsm"
        _small_macro_enabled_zip(path)
        outputs[f"case_{i}"] = path
    broken = outputs["case_5"]
    broken.write_bytes(b"FORENSIC-INVALID-XLSM")
    with pytest.raises(diagnostic.SyntheticPatientProgramNativeError, match="cannot be verified"):
        diagnostic._write_verified_evidence_manifest(output, outputs)
    assert broken.read_bytes() == b"FORENSIC-INVALID-XLSM"
    assert not (output / "DIOMIL_SYNTH_GROUPED_EVIDENCE.json").exists()


def test_synthetic_native_evidence_manifest_never_overwrites_existing_receipt(tmp_path):
    output = tmp_path / "synthetic-native"
    output.mkdir()
    outputs = {}
    for i in range(8):
        path = output / f"CASE_{i}.xlsm"
        _small_macro_enabled_zip(path)
        outputs[f"case_{i}"] = path
    existing = output / "DIOMIL_SYNTH_GROUPED_EVIDENCE.json"
    existing.write_bytes(b"PRIOR-EVIDENCE")
    with pytest.raises(FileExistsError):
        diagnostic._write_verified_evidence_manifest(output, outputs)
    assert existing.read_bytes() == b"PRIOR-EVIDENCE"


def test_forensic_source_comparison_normalizes_excel_newlines():
    from tools.inspect_patient_program_vba_readback import compare_source

    result = compare_source("Option Explicit\r\nPublic Sub X()\r\nEnd Sub\r\n", "Option Explicit\nPublic Sub X()\nEnd Sub")
    assert result["matches"] is True
    assert result["expected_sha256"] == result["actual_sha256"]


def test_forensic_source_comparison_reports_first_unicode_character_difference():
    from tools.inspect_patient_program_vba_readback import compare_source

    result = compare_source("Alpha\nGreek=Π", "Alpha\nGreek=π")
    assert result["matches"] is False
    assert result["first_difference_line"] == 2
    assert result["first_difference_column"] == 7
    assert result["expected_character"] == "'Π' U+03A0"
    assert result["actual_character"] == "'π' U+03C0"


def test_forensic_source_comparison_reports_line_count_difference():
    from tools.inspect_patient_program_vba_readback import compare_source

    result = compare_source("One\nTwo", "One")
    assert result["matches"] is False
    assert result["first_difference_line"] == 2
    assert result["expected_line"] == "Two"
    assert result["actual_line"] is None


class _FakeCell:
    def __init__(self, value, number_format="General"):
        self.Value = value
        self.NumberFormat = number_format


class _FakeCells:
    def __init__(self, cells):
        self._cells = cells

    def __call__(self, row, column):
        return self._cells[(row, column)]


class _FakeWorksheet:
    def __init__(self, cells):
        self.Cells = _FakeCells(cells)


def test_cell_text_formats_excel_com_fractional_time_as_clock():
    worksheet = _FakeWorksheet({
        (2, 2): _FakeCell(0.375, "hh:mm"),
        (2, 3): _FakeCell("Δε-Τε"),
        (2, 4): _FakeCell("New Synthetic Therapist"),
    })

    assert diagnostic._cell_text(worksheet, 2, 2) == "09:00"
    assert diagnostic._cell_text(worksheet, 2, 3) == "Δε-Τε"
    assert diagnostic._cell_text(worksheet, 2, 4) == "New Synthetic Therapist"


def test_cell_text_does_not_treat_unformatted_fraction_as_clock():
    worksheet = _FakeWorksheet({
        (2, 2): _FakeCell(0.375, "General"),
    })

    assert diagnostic._cell_text(worksheet, 2, 2) == "0.375"


def test_nonrollback_native_selector_runs_exactly_seven_success_and_rejection_cases():
    source = Path(diagnostic.__file__).read_text(encoding="utf-8")
    assert '"--non-rollback-only"' in source
    assert "def diagnose_synthetic_grouped_nonrollback_transaction" in source
    block = source[
        source.index("def diagnose_synthetic_grouped_nonrollback_transaction"):
        source.index("def main(argv")
    ]
    assert '_run_success_case(outputs["single"], multi_group=False)' in block
    assert '_run_success_case(outputs["multi"], multi_group=True)' in block
    assert '_run_efa_repeated_day_case(outputs["efa_repeat"])' in block
    assert '_run_mixed_clear_case(outputs["mixed_clear"])' in block
    assert '_run_rejection_case(' in block
    assert '_run_legacy_only_overlap_rejection(outputs["reject_legacy_only_overlap"])' in block
    assert "_run_rollback_case" not in block
    assert "SEVEN_SYNTHETIC_NONROLLBACK_CASES_ONLY" in block


def test_seven_case_evidence_manifest_hashes_only_nonrollback_outputs(tmp_path):
    output = tmp_path / "synthetic-native"
    output.mkdir()
    outputs = {}
    for i in range(7):
        path = output / f"CASE_{i}.xlsm"
        _small_macro_enabled_zip(path)
        outputs[f"case_{i}"] = path
    manifest = diagnostic._write_verified_evidence_manifest(
        output,
        outputs,
        expected_count=7,
        manifest_name="DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json",
        scope="SEVEN_SYNTHETIC_NONROLLBACK_CASES_ONLY",
    )
    data = json.loads(manifest.read_text(encoding="utf-8"))
    assert data["case_count"] == 7
    assert data["scope"] == "SEVEN_SYNTHETIC_NONROLLBACK_CASES_ONLY"
    assert data["operational_acceptance"] is False
    assert data["crash_durable_save_proven"] is False
    for case, path in outputs.items():
        actual = data["outputs"][case]
        assert actual["sha256"] == hashlib.sha256(path.read_bytes()).hexdigest()
        assert actual["size_bytes"] == path.stat().st_size
        assert actual["vba_project_present"] is True


def test_seven_case_manifest_rejects_missing_or_duplicate_outputs_without_receipt(tmp_path):
    output = tmp_path / "synthetic-native"
    output.mkdir()
    outputs = {}
    for i in range(6):
        path = output / f"CASE_{i}.xlsm"
        _small_macro_enabled_zip(path)
        outputs[f"case_{i}"] = path
    with pytest.raises(diagnostic.SyntheticPatientProgramNativeError, match="7 distinct"):
        diagnostic._write_verified_evidence_manifest(
            output,
            outputs,
            expected_count=7,
            manifest_name="DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json",
            scope="SEVEN_SYNTHETIC_NONROLLBACK_CASES_ONLY",
        )
    assert not (output / "DIOMIL_SYNTH_GROUPED_NONROLLBACK_EVIDENCE.json").exists()
