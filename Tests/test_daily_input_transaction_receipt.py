from dataclasses import replace
from hashlib import sha256
import json

import pytest

from rehab_excel.daily_input_operation import DailyInputOperation, DailyInputOperationPhase as Phase
from rehab_excel.daily_input_phase_evidence import EvidenceKind
from rehab_excel.daily_input_transaction_receipt import (
    DailyInputTransactionReceipt,
    TransactionReceiptError,
    create_transaction_receipt,
    decode_transaction_receipt,
    validate_receipt_binding,
    verify_receipt_artifact_bytes,
    validate_transition_receipt_bundle,
    validate_prepared_snapshot_receipt,
)


def previous_operation():
    return DailyInputOperation("op-20261125-001", "a" * 64, "2026-11-25")


def operation():
    return DailyInputOperation(
        "op-20261125-001", "a" * 64, "2026-11-25",
        phase=Phase.INPUT_AND_LEDGER_COMMITTED, revision=1,
    )


def receipt_fields(**overrides):
    value = {
        "schema": "diomil-transaction-receipt-v1",
        "receipt_id": "receipt-001",
        "operation_id": "op-20261125-001",
        "source_workbook_sha256": "a" * 64,
        "service_date": "2026-11-25",
        "journal_revision": 0,
        "journal_phase": "PREPARED",
        "evidence_kind": EvidenceKind.PREPARED_SNAPSHOT.value,
        "evidence_artifact": "op-20261125-001/prepared.bin",
        "evidence_sha256": sha256(b"fictional evidence").hexdigest(),
        "verifier_id": "native-reopen-verifier",
        "verifier_version": "v1",
        "verification_method": "native_excel_readonly_reopen",
        "verification_result": "VERIFIED",
        "verified_at_utc": "2026-11-25T10:30:00Z",
        "previous_receipt_sha256": None,
    }
    value.update(overrides)
    return value


def input_ledger_receipt_fields(**overrides):
    """A later-phase receipt fixture linked to its PREPARED predecessor."""
    value = receipt_fields(
        journal_revision=1,
        journal_phase=Phase.INPUT_AND_LEDGER_COMMITTED.value,
        evidence_kind=EvidenceKind.INPUT_AND_LEDGER_REOPEN.value,
        previous_receipt_sha256="b" * 64,
    )
    value.update(overrides)
    return value


def test_receipt_round_trip_is_canonical_and_digest_checked():
    receipt = create_transaction_receipt(**receipt_fields())
    encoded = receipt.to_json()
    decoded = decode_transaction_receipt(encoded)
    assert decoded == receipt
    assert decode_transaction_receipt(encoded.encode("utf-8")) == receipt


def test_receipt_digest_detects_tampering():
    receipt = create_transaction_receipt(**receipt_fields())
    changed = receipt.to_dict()
    changed["verifier_version"] = "v2"
    with pytest.raises(TransactionReceiptError, match="SHA-256 mismatch"):
        decode_transaction_receipt(changed)


def test_receipt_rejects_missing_and_extra_fields():
    fields = receipt_fields()
    fields.pop("verifier_id")
    with pytest.raises(TransactionReceiptError, match="missing or unexpected"):
        create_transaction_receipt(**fields)
    fields = receipt_fields(unexpected_field="nope")
    with pytest.raises(TransactionReceiptError, match="missing or unexpected"):
        create_transaction_receipt(**fields)


@pytest.mark.parametrize("field,value", [
    ("source_workbook_sha256", "A" * 64),
    ("evidence_sha256", "bad"),
    ("journal_revision", True),
    ("service_date", "25-11-2026"),
    ("verified_at_utc", "2026-11-25T10:30:00"),
    ("verification_result", "MAYBE"),
    ("evidence_kind", "CALLER_SAYS_OK"),
])
def test_receipt_rejects_malformed_fields(field, value):
    with pytest.raises(TransactionReceiptError):
        create_transaction_receipt(**receipt_fields(**{field: value}))


@pytest.mark.parametrize("locator", [
    "../outside.bin",
    "op/../../outside.bin",
    "/absolute/path.bin",
    "C:/outside.bin",
    "op\\outside.bin",
    "op//file.bin",
])
def test_receipt_rejects_unsafe_artifact_locator(locator):
    with pytest.raises(TransactionReceiptError, match="evidence_artifact"):
        create_transaction_receipt(**receipt_fields(evidence_artifact=locator))


def test_revision_zero_requires_prepared_and_no_predecessor():
    with pytest.raises(TransactionReceiptError, match="Revision zero"):
        create_transaction_receipt(**receipt_fields(journal_phase="COMPLETE"))
    with pytest.raises(TransactionReceiptError, match="Revision zero"):
        create_transaction_receipt(**receipt_fields(previous_receipt_sha256="b" * 64))


def test_prepared_snapshot_evidence_is_exclusive_to_revision_zero():
    with pytest.raises(TransactionReceiptError, match="PREPARED_SNAPSHOT"):
        create_transaction_receipt(**receipt_fields(
            evidence_kind=EvidenceKind.FAILURE_DIAGNOSTIC.value,
        ))
    with pytest.raises(TransactionReceiptError, match="PREPARED_SNAPSHOT"):
        create_transaction_receipt(**receipt_fields(
            journal_revision=1,
            journal_phase=Phase.INPUT_AND_LEDGER_COMMITTED.value,
            evidence_kind=EvidenceKind.PREPARED_SNAPSHOT.value,
            previous_receipt_sha256="b" * 64,
        ))



def test_indeterminate_operator_resolution_report_cannot_be_promoted_to_success_receipt():
    with pytest.raises(TransactionReceiptError, match="Only VERIFIED evidence"):
        create_transaction_receipt(**receipt_fields(
            journal_revision=2,
            journal_phase=Phase.REPLACEMENTS_RESOLVED.value,
            previous_receipt_sha256="b" * 64,
            verification_result="INDETERMINATE",
            evidence_kind=EvidenceKind.OPERATOR_RESOLUTION.value,
        ))


def test_nonzero_revision_requires_predecessor_digest():
    with pytest.raises(TransactionReceiptError, match="requires previous"):
        create_transaction_receipt(**receipt_fields(
            journal_revision=1, journal_phase=Phase.INPUT_AND_LEDGER_COMMITTED.value,
        evidence_kind=EvidenceKind.INPUT_AND_LEDGER_REOPEN.value,
        ))


def test_binding_matches_operation_phase_evidence_and_pinned_verifier():
    op = operation()
    receipt = create_transaction_receipt(**input_ledger_receipt_fields())
    validate_receipt_binding(
        receipt, op, previous_operation=previous_operation(),
        expected_previous_receipt_sha256="b" * 64,
        verifier_registry={"native-reopen-verifier": "v1"},
    )


def test_binding_rejects_operation_or_evidence_drift():
    op = operation()
    receipt = create_transaction_receipt(**input_ledger_receipt_fields())
    with pytest.raises(TransactionReceiptError, match="derive receipt evidence obligations"):
        validate_receipt_binding(
            receipt, replace(op, source_sha256="b" * 64),
            previous_operation=previous_operation(),
            expected_previous_receipt_sha256="b" * 64,
            verifier_registry={"native-reopen-verifier": "v1"},
        )
    wrong_kind_receipt = create_transaction_receipt(**input_ledger_receipt_fields(
        evidence_kind=EvidenceKind.PROJECTIONS_REOPEN.value,
    ))
    with pytest.raises(TransactionReceiptError, match="evidence kind"):
        validate_receipt_binding(
            wrong_kind_receipt, op, previous_operation=previous_operation(),
            expected_previous_receipt_sha256="b" * 64,
            verifier_registry={"native-reopen-verifier": "v1"},
        )


def test_binding_rejects_unpinned_verifier_and_wrong_predecessor():
    receipt = create_transaction_receipt(**input_ledger_receipt_fields())
    args = dict(
        previous_operation=previous_operation(),
        expected_previous_receipt_sha256="b" * 64,
        verifier_registry={"native-reopen-verifier": "v2"},
    )
    with pytest.raises(TransactionReceiptError, match="not pinned"):
        validate_receipt_binding(receipt, operation(), **args)
    with pytest.raises(TransactionReceiptError, match="predecessor"):
        validate_receipt_binding(
            receipt, operation(), previous_operation=previous_operation(),
            expected_previous_receipt_sha256="c" * 64,
            verifier_registry={"native-reopen-verifier": "v1"},
        )



def replacement_transition_bundle(tmp_path, *, second_predecessor=None):
    previous = DailyInputOperation(
        "op-20261125-001", "a" * 64, "2026-11-25",
        phase=Phase.PENDING_OPERATOR_DECISION, revision=3,
    )
    candidate = DailyInputOperation(
        "op-20261125-001", "a" * 64, "2026-11-25",
        phase=Phase.REPLACEMENTS_RESOLVED, revision=4,
        operator_resolution="manual_completed",
    )
    root = tmp_path / "bundle-evidence"
    operation_dir = root / candidate.operation_id
    operation_dir.mkdir(parents=True)
    operator_bytes = b"fictional operator decision evidence"
    replacement_bytes = b"fictional replacement reopen evidence"
    operator_path = operation_dir / "operator.json"
    replacement_path = operation_dir / "replacements.json"
    operator_path.write_bytes(operator_bytes)
    replacement_path.write_bytes(replacement_bytes)
    first = create_transaction_receipt(**receipt_fields(
        receipt_id="receipt-operator-004",
        journal_revision=4,
        journal_phase=Phase.REPLACEMENTS_RESOLVED.value,
        evidence_kind=EvidenceKind.OPERATOR_RESOLUTION.value,
        evidence_artifact=f"{candidate.operation_id}/operator.json",
        evidence_sha256=sha256(operator_bytes).hexdigest(),
        verifier_id="operator-decision-verifier",
        verifier_version="v1",
        verification_method="independent_operator_decision_audit",
        previous_receipt_sha256="b" * 64,
    ))
    second = create_transaction_receipt(**receipt_fields(
        receipt_id="receipt-replacements-004",
        journal_revision=4,
        journal_phase=Phase.REPLACEMENTS_RESOLVED.value,
        evidence_kind=EvidenceKind.REPLACEMENTS_REOPEN.value,
        evidence_artifact=f"{candidate.operation_id}/replacements.json",
        evidence_sha256=sha256(replacement_bytes).hexdigest(),
        verifier_id="replacement-reopen-verifier",
        verifier_version="v1",
        verification_method="native_excel_readonly_reopen",
        previous_receipt_sha256=(
            first.receipt_sha256 if second_predecessor is None else second_predecessor
        ),
    ))
    registry = {
        "operator-decision-verifier": "v1",
        "replacement-reopen-verifier": "v1",
    }
    return previous, candidate, root, (first, second), registry


def test_transition_receipt_bundle_requires_complete_ordered_artifact_bound_chain(tmp_path):
    previous, candidate, root, receipts, registry = replacement_transition_bundle(tmp_path)
    validated = validate_transition_receipt_bundle(
        receipts, candidate, previous_operation=previous,
        expected_previous_receipt_sha256="b" * 64,
        verifier_registry=registry, evidence_root=root,
    )
    assert validated == receipts
    assert receipts[1].previous_receipt_sha256 == receipts[0].receipt_sha256


def test_transition_receipt_bundle_rejects_missing_or_extra_evidence(tmp_path):
    previous, candidate, root, receipts, registry = replacement_transition_bundle(tmp_path)
    args = dict(
        previous_operation=previous,
        expected_previous_receipt_sha256="b" * 64,
        verifier_registry=registry, evidence_root=root,
    )
    with pytest.raises(TransactionReceiptError, match="incomplete or contains extra"):
        validate_transition_receipt_bundle(receipts[:1], candidate, **args)
    with pytest.raises(TransactionReceiptError, match="incomplete or contains extra"):
        validate_transition_receipt_bundle(receipts + (receipts[1],), candidate, **args)


def test_transition_receipt_bundle_rejects_reordered_or_duplicate_evidence(tmp_path):
    previous, candidate, root, receipts, registry = replacement_transition_bundle(tmp_path)
    args = dict(
        previous_operation=previous,
        expected_previous_receipt_sha256="b" * 64,
        verifier_registry=registry, evidence_root=root,
    )
    with pytest.raises(TransactionReceiptError, match="missing, duplicated or out of order"):
        validate_transition_receipt_bundle(tuple(reversed(receipts)), candidate, **args)
    duplicate_id = replace(receipts[1], receipt_id=receipts[0].receipt_id)
    unsigned = duplicate_id.unsigned_dict()
    duplicate_id = replace(
        duplicate_id,
        receipt_sha256=sha256(
            json.dumps(
                unsigned, ensure_ascii=True, allow_nan=False, sort_keys=True, separators=(",", ":")
            ).encode("ascii")
        ).hexdigest(),
    )
    with pytest.raises(TransactionReceiptError, match="duplicate receipt IDs"):
        validate_transition_receipt_bundle((receipts[0], duplicate_id), candidate, **args)


def test_transition_receipt_bundle_rejects_broken_internal_predecessor_link(tmp_path):
    previous, candidate, root, _, registry = replacement_transition_bundle(tmp_path)
    _, _, _, receipts, _ = replacement_transition_bundle(
        tmp_path / "second", second_predecessor="c" * 64,
    )
    with pytest.raises(TransactionReceiptError, match="predecessor"):
        validate_transition_receipt_bundle(
            receipts, candidate, previous_operation=previous,
            expected_previous_receipt_sha256="b" * 64,
            verifier_registry=registry, evidence_root=tmp_path / "second" / "bundle-evidence",
        )


def test_transition_receipt_bundle_rejects_evidence_artifact_byte_change(tmp_path):
    previous, candidate, root, receipts, registry = replacement_transition_bundle(tmp_path)
    artifact = root / candidate.operation_id / "replacements.json"
    artifact.write_bytes(b"tampered evidence")
    with pytest.raises(TransactionReceiptError, match="SHA-256 mismatch"):
        validate_transition_receipt_bundle(
            receipts, candidate, previous_operation=previous,
            expected_previous_receipt_sha256="b" * 64,
            verifier_registry=registry, evidence_root=root,
        )


def test_artifact_verifier_checks_exact_bytes_and_root_containment(tmp_path):
    root = tmp_path / "evidence"
    target = root / "op-20261125-001" / "prepared.bin"
    target.parent.mkdir(parents=True)
    target.write_bytes(b"fictional evidence")
    receipt = create_transaction_receipt(**receipt_fields())
    assert verify_receipt_artifact_bytes(receipt, root) == receipt.evidence_sha256
    target.write_bytes(b"changed")
    with pytest.raises(TransactionReceiptError, match="SHA-256 mismatch"):
        verify_receipt_artifact_bytes(receipt, root)


def test_artifact_verifier_rejects_symlink_escape(tmp_path):
    root = tmp_path / "evidence"
    root.mkdir()
    outside = tmp_path / "outside.bin"
    outside.write_bytes(b"fictional evidence")
    link = root / "escape.bin"
    try:
        link.symlink_to(outside)
    except (OSError, NotImplementedError):
        pytest.skip("Symlinks unavailable on this platform")
    receipt = create_transaction_receipt(**receipt_fields(evidence_artifact="escape.bin"))
    with pytest.raises(TransactionReceiptError, match="escapes evidence root"):
        verify_receipt_artifact_bytes(receipt, root)


def test_receipt_is_not_an_authorization_surface():
    import inspect
    from rehab_excel import daily_input_transaction_receipt as module
    source = inspect.getsource(module)
    assert "does NOT authenticate" in source
    assert "DailyInputJournalApplyEnabled = True" not in source
    assert "ThisWorkbook.Save" not in source
    assert not hasattr(module, "enable_apply")

def test_binding_rechecks_digest_even_for_direct_dataclass_instances():
    receipt = create_transaction_receipt(**input_ledger_receipt_fields())
    forged = replace(receipt, verifier_version="v2")
    with pytest.raises(TransactionReceiptError, match="SHA-256 mismatch"):
        validate_receipt_binding(
            forged, operation(),
            previous_operation=previous_operation(),
            expected_previous_receipt_sha256="b" * 64,
            verifier_registry={"native-reopen-verifier": "v2"},
        )


def test_prepared_genesis_receipt_validates_without_fake_previous_operation(tmp_path):
    from rehab_excel.daily_input_operation import DailyInputOperationPhase

    root = tmp_path / "prepared-evidence"
    target = root / "op-20261125-001" / "prepared.bin"
    target.parent.mkdir(parents=True)
    target.write_bytes(b"fictional prepared snapshot")
    receipt = create_transaction_receipt(**receipt_fields(
        evidence_sha256=sha256(target.read_bytes()).hexdigest(),
    ))
    op = DailyInputOperation(
        "op-20261125-001", "a" * 64, "2026-11-25",
        phase=DailyInputOperationPhase.PREPARED, revision=0,
    )

    assert validate_prepared_snapshot_receipt(
        receipt, op,
        verifier_registry={"native-reopen-verifier": "v1"},
        evidence_root=root,
    ) == receipt


@pytest.mark.parametrize("operation_overrides", [
    {"revision": 1},
    {"phase": Phase.COMPLETE},
    {"source_sha256": "b" * 64},
    {"operation_id": "different-operation"},
    {"service_date": "2026-11-26"},
])
def test_prepared_genesis_receipt_rejects_operation_identity_or_phase_drift(
    tmp_path, operation_overrides,
):
    from rehab_excel.daily_input_operation import DailyInputOperationPhase

    root = tmp_path / "prepared-evidence"
    target = root / "op-20261125-001" / "prepared.bin"
    target.parent.mkdir(parents=True)
    target.write_bytes(b"fictional prepared snapshot")
    receipt = create_transaction_receipt(**receipt_fields(
        evidence_sha256=sha256(target.read_bytes()).hexdigest(),
    ))
    base = {
        "operation_id": "op-20261125-001",
        "source_sha256": "a" * 64,
        "service_date": "2026-11-25",
        "phase": DailyInputOperationPhase.PREPARED,
        "revision": 0,
    }
    base.update(operation_overrides)
    op = DailyInputOperation(**base)

    with pytest.raises(TransactionReceiptError, match="PREPARED genesis|PREPARED receipt"):
        validate_prepared_snapshot_receipt(
            receipt, op,
            verifier_registry={"native-reopen-verifier": "v1"},
            evidence_root=root,
        )


def test_prepared_genesis_receipt_rejects_unpinned_verifier_and_changed_snapshot(tmp_path):
    root = tmp_path / "prepared-evidence"
    target = root / "op-20261125-001" / "prepared.bin"
    target.parent.mkdir(parents=True)
    target.write_bytes(b"fictional prepared snapshot")
    receipt = create_transaction_receipt(**receipt_fields(
        evidence_sha256=sha256(target.read_bytes()).hexdigest(),
    ))
    op = previous_operation()
    args = {"evidence_root": root}

    with pytest.raises(TransactionReceiptError, match="not pinned"):
        validate_prepared_snapshot_receipt(
            receipt, op, verifier_registry={"native-reopen-verifier": "v2"}, **args,
        )
    target.write_bytes(b"changed fictional snapshot")
    with pytest.raises(TransactionReceiptError, match="SHA-256 mismatch"):
        validate_prepared_snapshot_receipt(
            receipt, op, verifier_registry={"native-reopen-verifier": "v1"}, **args,
        )


def test_prepared_genesis_validator_remains_non_authorizing():
    import inspect
    from rehab_excel import daily_input_transaction_receipt as module

    source = inspect.getsource(module.validate_prepared_snapshot_receipt)
    assert "does not validate a phase report/attestation" in source
    assert "does not authorize any workbook mutation" in source
    assert "DailyInputJournalApplyEnabled = True" not in source
