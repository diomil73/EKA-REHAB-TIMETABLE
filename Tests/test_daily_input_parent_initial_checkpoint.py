from dataclasses import replace
from datetime import date
from types import SimpleNamespace

import pytest

from rehab_excel import daily_input_parent_initial_checkpoint as mod
from rehab_excel.daily_input_journal import append_operation_journal
from rehab_excel.daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from rehab_excel.daily_input_reader import DailyInputReadResult
from rehab_excel.daily_input_therapist_projection_expected import TherapistDailyExpectedGrid

DAY = date(2026, 12, 19)
OP = DailyInputOperation("fictional", "a" * 64, DAY.isoformat())
ROWS = append_operation_journal((), OP)


def preflight(digest):
    return mod.DailyInputProjectionPreflight(
        service_date=DAY, baseline_date=DAY, source_workbook_sha256=digest,
        patients=("fictional patient",), settings=None, stable_base_entries=(),
        effective_base_entries=(), recurring_changes=(), patient_exits=(),
        sessions=(), daily_input=DailyInputReadResult(DAY, (), 0, 0),
        replacements=(), states=(), students=(), expected_projection=(),
        expected_therapist_grid=TherapistDailyExpectedGrid(DAY, digest, (), (), (), 0),
        approved_shared_memberships=(),
    )


@pytest.fixture
def evidence(tmp_path, monkeypatch):
    snapshot = tmp_path / "prepared.xlsm"
    stage = tmp_path / "stage.xlsm"
    snapshot.write_bytes(b"prepared")
    stage.write_bytes(b"staged")
    facts = {p: preflight(mod.file_sha256(p)) for p in (snapshot, stage)}
    rows = {snapshot: ROWS, stage: ROWS}
    packages = {p: ({"xl/vbaProject.bin": b"same"}, "journal.xml") for p in facts}
    native = []
    monkeypatch.setattr(mod, "_read_journal", lambda p: rows[p])
    monkeypatch.setattr(mod, "_package_members", lambda p, **kw: packages[p])
    monkeypatch.setattr(mod, "build_daily_input_projection_preflight", lambda p, **kw: facts[p])
    monkeypatch.setattr(mod, "verify_native_excel_readonly", lambda p, r, **kw: "16.0")

    def readback(p, *, preflight, **kw):
        native.append((p, preflight))
        return mod.DailyInputProjectionPreflightNativeReadback(
            preflight, SimpleNamespace(workbook_sha256=mod.file_sha256(p)), None)

    monkeypatch.setattr(mod, "verify_daily_input_projection_preflight_native_readonly", readback)
    return SimpleNamespace(snapshot=snapshot, stage=stage, facts=facts,
                           rows=rows, packages=packages, native=native)


def verify(e):
    return mod.verify_parent_initial_checkpoint(
        e.snapshot, e.stage, operation=OP,
        expected_snapshot_sha256=mod.file_sha256(e.snapshot), baseline_date=DAY)


def test_native_verification_is_anchored_to_prepared_facts(evidence):
    e = evidence
    result = verify(e)
    assert result.operation == OP and result.prior_rows == ROWS
    assert result.checkpoint_sha256 == mod.file_sha256(e.stage)
    assert e.native == [(e.stage, e.facts[e.stage])]
    assert result.readback.preflight.patients is e.facts[e.snapshot].patients


@pytest.mark.parametrize("drift", ["source", "journal", "vba", "digest"])
def test_changed_checkpoint_rejected_before_business_readback(evidence, drift):
    e = evidence
    if drift == "source":
        e.facts[e.stage] = replace(e.facts[e.stage], patients=("changed",))
    elif drift == "journal":
        e.rows[e.stage] = ()
    elif drift == "vba":
        e.packages[e.stage] = ({"xl/vbaProject.bin": b"changed"}, "journal.xml")
    else:
        e.facts[e.stage] = replace(e.facts[e.stage], source_workbook_sha256="b" * 64)
    with pytest.raises(mod.ParentInitialCheckpointError):
        verify(e)
    assert not e.native


def test_changed_bytes_during_readback_are_rejected(evidence, monkeypatch):
    e = evidence
    def readback(p, *, preflight, **kw):
        result = mod.DailyInputProjectionPreflightNativeReadback(
            preflight, SimpleNamespace(workbook_sha256=mod.file_sha256(p)), None)
        e.snapshot.write_bytes(b"changed")
        return result
    monkeypatch.setattr(mod, "verify_daily_input_projection_preflight_native_readonly", readback)
    with pytest.raises(mod.ParentInitialCheckpointError, match="evidence changed"):
        verify(e)
    assert e.snapshot.read_bytes() == b"changed"


@pytest.mark.parametrize("competing_save", [False, True])
def test_parent_captures_copy_without_saving_or_overwriting(tmp_path, monkeypatch, competing_save):
    snapshot = tmp_path / "prepared.xlsm"
    source = tmp_path / "active.xlsm"
    snapshot.write_bytes(b"prepared")
    source.write_bytes(b"prepared")
    root = tmp_path / "evidence"
    root.mkdir()
    sentinel = root / "existing.txt"
    sentinel.write_bytes(b"preserve")
    calls = []

    class Workbook:
        FullName = str(source)
        ReadOnly = False
        Saved = False

        def Worksheets(self, name):
            assert name == mod.JOURNAL_SHEET
            return SimpleNamespace(ProtectContents=True, Visible=2)

        def SaveCopyAs(self, path):
            from pathlib import Path
            calls.append(Path(path))
            Path(path).write_bytes(b"staged")
            if competing_save:
                source.write_bytes(b"competing save")

        def Save(self):
            pytest.fail("nested Save")

    monkeypatch.setattr(mod, "_read_journal", lambda p: ROWS)
    monkeypatch.setattr(mod, "read_native_journal_rows", lambda ws: ROWS)
    monkeypatch.setattr(mod, "verify_parent_initial_checkpoint", lambda *args, **kw: "verified")
    args = dict(operation=OP, expected_snapshot_sha256=mod.file_sha256(snapshot), baseline_date=DAY)
    if competing_save:
        with pytest.raises(mod.ParentInitialCheckpointError):
            mod.capture_parent_initial_checkpoint(Workbook(), snapshot, root, **args)
    else:
        assert mod.capture_parent_initial_checkpoint(Workbook(), snapshot, root, **args) == "verified"
        assert source.read_bytes() == b"prepared"
    assert len(calls) == 1 and calls[0].read_bytes() == b"staged"
    assert snapshot.read_bytes() == b"prepared" and sentinel.read_bytes() == b"preserve"
