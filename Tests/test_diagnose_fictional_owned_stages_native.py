from pathlib import Path

import pytest

from tools import diagnose_fictional_owned_stages_native as diag
from rehab_excel.daily_input_owned_routing_candidate import build_detached_h10_owned_routing
from rehab_excel.daily_input_single_owner_contract import _procedure_lines


def test_fixture_uses_exact_candidate_mutation_procedures():
    action, repl = diag.build_fictional_modules()
    routed = build_detached_h10_owned_routing()
    for fixture, candidate, names in (
        (action, routed.action_module_source, (
            "StageDailyInputAndLedgerOwned", "StageDailyInputPayloadOwned",
            "ApplyValidatedDailyInputPayload", "ApplyPatch", "VerifyPatch")),
        (repl, routed.replacement_module_source, (
            "StageReplacementPayloadOwned", "PersistReplacementPayload",
            "PersistReplacementFacts", "PersistSuspensions")),
    ):
        for name in names:
            assert diag._proc(fixture, name) == diag._proc(candidate, name)
    assert 'ThisWorkbook.Name <> "fictional-owned-stages.xlsm"' in action
    assert "FICTIONAL_PROVENANCE" in action
    assert "H10VerifiedCoordinatorInstalled = True" not in action
    assert "ApplyDailyInputPreview" not in action
    assert "ResolveDailyReplacementsInPlace" not in repl


def test_fixture_refuses_existing_or_outside_directory_before_excel(tmp_path):
    with pytest.raises(diag.FixtureError, match="new_fictional_directory_required"):
        diag.run(tmp_path / "DIOMIL_SYNTHETIC_OWNED_STAGES_unapproved",
                 excel_factory=lambda: pytest.fail("Excel started"))
    with pytest.raises(diag.FixtureError, match="new_fictional_directory_required"):
        diag.run(tmp_path, excel_factory=lambda: pytest.fail("Excel started"))


def test_native_fixture_mixed_patch_uses_actual_wire_width():
    patch = diag._patch("MASTER_SCHEDULE", "D5", "FICTIONAL_UPDATED")
    assert len(patch) == 13
    assert patch[:5] == ("PATCH", "MASTER_SCHEDULE", "D5", "value", "FICTIONAL_UPDATED")
    source = Path(diag.__file__).read_text(encoding="utf-8")
    assert "file_sha256(target) == baseline" in source
    assert "ReadOnly=True" in source
    assert "app.AutomationSecurity = 3" in source
