from dataclasses import replace
from datetime import date, time
from hashlib import sha256
import json

import pytest

from rehab_core.daily_state import DailySessionState, DailySessionStatus
from rehab_core.models import Session
from rehab_excel.daily_input_operation import (
    DailyInputOperation, DailyInputOperationPhase as Phase,
    advance_daily_input_operation,
)
from rehab_excel.daily_input_operator_resolution import (
    OperatorResolutionError,
    build_operator_resolution_record,
    decode_operator_resolution_record,
    read_operator_resolution_artifact,
    validate_operator_resolution_binding,
    validate_operator_resolution_record,
    write_operator_resolution_artifact,
)
from rehab_excel.daily_input_pending_decision_inventory import build_pending_decision_inventory
from rehab_excel.daily_input_projection_preflight import DailyInputProjectionPreflight


DAY = date(2026, 11, 30)


def fixture(mode="manual_completed"):
    initial = DailyInputOperation("operator-resolution-demo-001", "a" * 64, DAY.isoformat())
    committed = advance_daily_input_operation(initial, Phase.INPUT_AND_LEDGER_COMMITTED)
    projected = advance_daily_input_operation(committed, Phase.PROJECTIONS_VERIFIED)
    pending_operation = advance_daily_input_operation(projected, Phase.PENDING_OPERATOR_DECISION)

    sessions = (
        Session("SESSION-001", "PATIENT-001", "THERAPIST-001", DAY, time(9, 0), "ΦΘ"),
        Session("SESSION-002", "PATIENT-002", "THERAPIST-002", DAY, time(10, 0), "ΦΘ"),
    )
    states = tuple(
        DailySessionState(
            item.session_id, item.patient_id, DAY, DailySessionStatus.THERAPIST_ABSENT,
            item.therapist_id, item.start_time, None, None, reason="synthetic absence",
        )
        for item in sessions
    )
    preflight = DailyInputProjectionPreflight(
        service_date=DAY, baseline_date=date(2026, 1, 5),
        source_workbook_sha256="b" * 64, patients=(), settings=None,
        stable_base_entries=(), effective_base_entries=(), recurring_changes=(),
        patient_exits=(), sessions=sessions, daily_input=None, replacements=(),
        states=states, students=(), expected_projection=(),
        expected_therapist_grid=None, approved_shared_memberships=(),
    )
    inventory = build_pending_decision_inventory(projected, pending_operation, preflight)
    resolved_operation = advance_daily_input_operation(
        pending_operation, Phase.REPLACEMENTS_RESOLVED, operator_resolution=mode,
    )
    return pending_operation, resolved_operation, inventory


def build(pending, resolved, inventory, **overrides):
    args = {
        "decision_record_id": "decision-20261130-001",
        "resolution_mode": resolved.operator_resolution,
        "target_session_ids": tuple(item.session_id for item in inventory.targets),
    }
    args.update(overrides)
    return build_operator_resolution_record(
        pending, resolved, inventory, **args,
    )


@pytest.mark.parametrize("mode", ["automatic_accepted", "manual_completed"])
def test_operator_resolution_is_explicitly_bound_to_operation_inventory_mode_and_all_targets(mode):
    pending, resolved, inventory = fixture(mode)
    record = build(pending, resolved, inventory)
    assert record.operation_id == pending.operation_id
    assert record.operation_source_sha256 == pending.source_sha256
    assert record.service_date == pending.service_date
    assert record.pending_inventory_sha256 == inventory.inventory_sha256
    assert record.resolution_mode == mode
    assert record.target_session_ids == tuple(sorted(item.session_id for item in inventory.targets))
    assert record.decision_record_id == "decision-20261130-001"
    assert record.record_sha256 == sha256(
        json.dumps(record.unsigned_dict(), ensure_ascii=True, allow_nan=False,
                   sort_keys=True, separators=(",", ":")).encode("ascii")
    ).hexdigest()


def test_builder_requires_explicit_mode_instead_of_infering_only_from_lifecycle_enum():
    pending, resolved, inventory = fixture("manual_completed")
    with pytest.raises(OperatorResolutionError, match="identity or resolution mode"):
        build_operator_resolution_record(
            pending, resolved, inventory,
            decision_record_id="decision-001",
            resolution_mode="automatic_accepted",
            target_session_ids=tuple(item.session_id for item in inventory.targets),
        )


@pytest.mark.parametrize("targets", [
    (),
    ("SESSION-001",),
    ("SESSION-001", "SESSION-002", "SESSION-EXTRA"),
    ("SESSION-001", "SESSION-001"),
])
def test_builder_rejects_empty_incomplete_extra_or_duplicate_target_set(targets):
    pending, resolved, inventory = fixture()
    with pytest.raises(OperatorResolutionError, match="target-session"):
        build(pending, resolved, inventory, target_session_ids=targets)


def test_builder_rejects_decision_record_id_and_noncanonical_target_types():
    pending, resolved, inventory = fixture()
    with pytest.raises(OperatorResolutionError, match="decision identity"):
        build(pending, resolved, inventory, decision_record_id="../outside")
    with pytest.raises(OperatorResolutionError, match="tuple"):
        build(pending, resolved, inventory, target_session_ids=list(
            item.session_id for item in inventory.targets
        ))


def test_builder_rejects_wrong_operation_inventory_or_transition():
    pending, resolved, inventory = fixture()
    with pytest.raises(OperatorResolutionError, match="transition"):
        build_operator_resolution_record(
            pending, pending, inventory,
            decision_record_id="decision-001",
            resolution_mode="manual_completed",
            target_session_ids=tuple(item.session_id for item in inventory.targets),
        )
    with pytest.raises(OperatorResolutionError, match="transition or pending inventory"):
        build_operator_resolution_record(
            replace(pending, operation_id="OTHER-OP"), resolved, inventory,
            decision_record_id="decision-001",
            resolution_mode="manual_completed",
            target_session_ids=tuple(item.session_id for item in inventory.targets),
        )


def test_record_decoder_rejects_tampering_noncanonical_json_and_extra_fields():
    pending, resolved, inventory = fixture()
    record = build(pending, resolved, inventory)
    encoded = record.to_json()
    assert decode_operator_resolution_record(encoded) == record
    assert decode_operator_resolution_record(encoded.encode("utf-8")) == record

    tampered = record.to_dict()
    tampered["resolution_mode"] = "automatic_accepted"
    with pytest.raises(OperatorResolutionError, match="digest mismatch"):
        decode_operator_resolution_record(tampered)

    extra = record.to_dict()
    extra["operator_verified"] = True
    with pytest.raises(OperatorResolutionError, match="missing or unexpected"):
        decode_operator_resolution_record(extra)

    with pytest.raises(OperatorResolutionError, match="not canonical"):
        decode_operator_resolution_record(json.dumps(record.to_dict(), indent=2))



def test_reader_record_binding_rechecks_exact_operation_inventory_and_target_set():
    pending, resolved, inventory = fixture()
    record = build(pending, resolved, inventory)
    validate_operator_resolution_binding(record, pending, resolved, inventory)

    forged_unsigned = record.unsigned_dict()
    forged_unsigned["pending_inventory_sha256"] = "f" * 64
    forged_digest = sha256(
        json.dumps(forged_unsigned, ensure_ascii=True, allow_nan=False,
                   sort_keys=True, separators=(",", ":")).encode("ascii")
    ).hexdigest()
    forged = replace(
        record, pending_inventory_sha256="f" * 64, record_sha256=forged_digest,
    )
    with pytest.raises(OperatorResolutionError, match="does not bind"):
        validate_operator_resolution_binding(forged, pending, resolved, inventory)


def test_writer_is_exclusive_and_reader_verifies_exact_artifact_bytes(tmp_path):
    pending, resolved, inventory = fixture()
    record = build(pending, resolved, inventory)
    root = tmp_path / "evidence"
    root.mkdir()
    nested = root / "operation"
    nested.mkdir()
    output = nested / "operator-resolution.json"

    artifact = write_operator_resolution_artifact(
        record, evidence_root=root, artifact_path=output,
    )
    payload = output.read_bytes()
    assert artifact.artifact_locator == "operation/operator-resolution.json"
    assert artifact.artifact_sha256 == sha256(payload).hexdigest()
    assert artifact.byte_count == len(payload)

    reopened, reopened_artifact = read_operator_resolution_artifact(
        evidence_root=root, artifact_path=output,
    )
    assert reopened == record
    assert reopened_artifact == artifact
    with pytest.raises(OperatorResolutionError, match="already exists"):
        write_operator_resolution_artifact(
            record, evidence_root=root, artifact_path=output,
        )
    assert output.read_bytes() == payload


def test_writer_and_reader_reject_paths_outside_evidence_root(tmp_path):
    pending, resolved, inventory = fixture()
    record = build(pending, resolved, inventory)
    root = tmp_path / "evidence"
    root.mkdir()
    outside = tmp_path / "outside.json"
    with pytest.raises(OperatorResolutionError, match="escapes evidence root"):
        write_operator_resolution_artifact(
            record, evidence_root=root, artifact_path=outside,
        )
    outside.write_text(record.to_json(), encoding="utf-8")
    with pytest.raises(OperatorResolutionError, match="escapes evidence root"):
        read_operator_resolution_artifact(
            evidence_root=root, artifact_path=outside,
        )


def test_writer_revalidates_caller_constructed_record():
    pending, resolved, inventory = fixture()
    record = build(pending, resolved, inventory)
    forged = replace(record, record_sha256="f" * 64)
    with pytest.raises(OperatorResolutionError, match="digest mismatch"):
        validate_operator_resolution_record(forged)


def test_record_rejects_noncanonical_service_date_and_control_character_target():
    pending, resolved, inventory = fixture()
    record = build(pending, resolved, inventory)
    with pytest.raises(OperatorResolutionError, match="service date is invalid"):
        validate_operator_resolution_record(replace(record, service_date="2026-2-1"))
    with pytest.raises(OperatorResolutionError, match="target-session"):
        build(pending, resolved, inventory, target_session_ids=("SESSION-001" + chr(10), "SESSION-002"))


def test_artifact_integrity_does_not_claim_trusted_operator_authentication():
    import inspect
    import rehab_excel.daily_input_operator_resolution as module

    source = inspect.getsource(module).lower()
    assert "not an authenticated signature" in source
    assert "do not authorize a journal append or apply" in source


def test_operator_resolution_phase_audit_binds_existing_pending_report_and_record(tmp_path):
    from rehab_excel.authoritative_commit import file_sha256
    from rehab_excel.daily_input_pending_decision_inventory import write_pending_decision_inventory
    from rehab_excel.daily_input_phase_evidence import EvidenceKind
    from rehab_excel.daily_input_phase_verifier_contract import (
        VERIFIER_CONTRACTS, create_phase_verifier_report, validate_phase_verifier_report,
        PhaseVerifierNotImplementedError,
    )
    from rehab_excel.daily_input_operator_resolution_phase_adapter import (
        create_operator_resolution_phase_report, OperatorResolutionPhaseError,
    )
    pending,resolved,inventory=fixture()
    # Pure evidence audit, not a native workbook test.
    book=tmp_path/"fictional-pending.xlsm"
    book.write_bytes(b"fictional pending fixture")
    inventory=replace(inventory,evidence_workbook_sha256=file_sha256(book))
    inventory=replace(inventory,inventory_sha256=sha256(json.dumps(
        inventory.unsigned_dict(),ensure_ascii=True,allow_nan=False,sort_keys=True,separators=(",",":")
    ).encode("ascii")).hexdigest())
    inv_path=tmp_path/"inventory.json"
    inv=write_pending_decision_inventory(inventory,evidence_root=tmp_path,artifact_path=inv_path)
    decision_path=tmp_path/"decision.json"
    rec=write_operator_resolution_artifact(build(pending,resolved,inventory),
                                           evidence_root=tmp_path,artifact_path=decision_path)
    c=VERIFIER_CONTRACTS[EvidenceKind.PENDING_DECISION_INVENTORY]
    pending_report=create_phase_verifier_report(
        report_id="PENDING-FICT",operation_id=pending.operation_id,
        source_workbook_sha256=pending.source_sha256,service_date=pending.service_date,
        journal_revision=pending.revision,journal_phase=pending.phase.value,
        evidence_kind=c.evidence_kind.value,verifier_id=c.verifier_id,contract_version=c.contract_version,
        verification_method=c.verification_method,verification_result="VERIFIED",
        evidence_artifact=inv.artifact_locator,evidence_sha256=inv.artifact_sha256,
        inspected_scope=list(c.required_scope),native_excel_version="16.0",
        package_audit_sha256=None,prepared_snapshot_sha256=None,verified_at_utc="2026-12-19T10:00:00Z",
    )
    args=dict(previous_operation=pending,operation=resolved,pending_report=pending_report,
              evidence_root=tmp_path,report_id="RESOLUTION-FICT")
    report=create_operator_resolution_phase_report(
        book,inv_path,decision_path,report_path=tmp_path/"resolution-report.json",**args)
    assert report.evidence_sha256==rec.artifact_sha256
    assert report.native_excel_version is None
    with pytest.raises(PhaseVerifierNotImplementedError):
        validate_phase_verifier_report(report,resolved,previous_operation=pending)
    book.write_bytes(b"changed")
    with pytest.raises(OperatorResolutionPhaseError,match="does not bind"):
        create_operator_resolution_phase_report(
            book,inv_path,decision_path,report_path=tmp_path/"blocked.json",**args)
    assert not (tmp_path/"blocked.json").exists()


def test_failure_phase_report_retains_exact_failed_artifact_without_raw_detail(tmp_path):
    from openpyxl import Workbook
    from rehab_excel.daily_input_journal import JOURNAL_SHEET,JOURNAL_HEADERS,append_operation_journal
    from rehab_excel.daily_input_failure_phase_adapter import retain_failure_diagnostic_report,FailurePhaseEvidenceError
    from rehab_excel.daily_input_phase_verifier_contract import validate_phase_verifier_report,PhaseVerifierNotImplementedError
    from rehab_excel.authoritative_commit import file_sha256
    prior=tmp_path/"prior.xlsm"
    first=DailyInputOperation("FICT-FAILED","a"*64,DAY.isoformat())
    history=append_operation_journal((),first)
    wb=Workbook()
    ws=wb.create_sheet(JOURNAL_SHEET)
    ws.append(JOURNAL_HEADERS)
    for row in history:
        ws.append(row)
    ws.sheet_state="veryHidden"
    ws.protection.sheet=True
    wb.save(prior)
    wb.close()
    failed=advance_daily_input_operation(first,Phase.FAILED,failure_code="FICT-FAIL",failure_detail="fictional private detail")
    retained=tmp_path/"retained-failure.bin"
    retained.write_bytes(b"fictional failed bytes; not an Excel workbook")
    original=(file_sha256(prior),file_sha256(retained))
    diagnostic=tmp_path/"failure.json"
    output=tmp_path/"failure-report.json"
    report=retain_failure_diagnostic_report(
        prior,retained,previous_operation=first,operation=failed,evidence_root=tmp_path,
        diagnostic_path=diagnostic,report_path=output,report_id="FICT-FAIL-REPORT")
    data=json.loads(diagnostic.read_text())
    assert data["retained_artifact_sha256"]==original[1]
    assert data["failure_detail_sha256"]==sha256(failed.failure_detail.encode()).hexdigest()
    assert failed.failure_detail not in diagnostic.read_text()
    assert (file_sha256(prior),file_sha256(retained))==original
    assert file_sha256(diagnostic)==report.evidence_sha256
    with pytest.raises(PhaseVerifierNotImplementedError):
        validate_phase_verifier_report(report,failed,previous_operation=first)
    with pytest.raises(FailurePhaseEvidenceError,match="new diagnostic"):
        retain_failure_diagnostic_report(
            prior,retained,previous_operation=first,operation=failed,evidence_root=tmp_path,
            diagnostic_path=diagnostic,report_path=output,report_id="FICT-FAIL-REPORT")
