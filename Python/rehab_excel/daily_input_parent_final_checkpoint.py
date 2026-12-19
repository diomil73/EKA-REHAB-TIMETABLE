"""Read-only final checkpoint verification for the parent-owned Apply path.

This does not mark COMPLETE, save, promote or authorize. It independently
checks the dated source, views, full history, archive and workbook identity
against the previously verified replaced/archived state, not a new baseline
invented from the final workbook.
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import datetime, timezone
from uuid import uuid4
import os
from pathlib import Path

from rehab_core.daily_state import DailySessionStatus
from .authoritative_commit import file_sha256
from .daily_input_applied_archive_native import verify_applied_archive_native_readonly
from .daily_input_full_rollback_audit import _package_members, _read_journal
from .daily_input_journal import JOURNAL_SHEET, append_operation_journal
from .daily_input_operation import DailyInputOperationPhase as Phase, advance_daily_input_operation
from .daily_input_parent_applied_archive import (
    ParentAppliedArchivePlan, _require_same_nonarchive_facts, _require_parent_disk_binding,
)
from .daily_input_parent_initial_checkpoint import _bind_same_initial_facts
from .daily_input_phase_evidence import EvidenceKind
from .daily_input_phase_verifier_contract import (
    DailyInputPhaseVerifierReport, VERIFIER_CONTRACTS, create_phase_verifier_report,
    decode_phase_verifier_report,
)
from .daily_input_journal_sheet import read_native_journal_rows, require_phase_authorization, stage_evidence_bound_native_operation_revision
from .daily_input_projection_preflight import build_daily_input_projection_preflight, _provider_roster
from .daily_input_projection_preflight_native import (
    DailyInputProjectionPreflightNativeReadback,
    verify_daily_input_projection_preflight_native_readonly,
)
from .finalized_day_snapshots import read_finalized_day_snapshots
from .master_daily_projection import build_master_daily_cells


class ParentFinalCheckpointError(RuntimeError):
    """Stop the operation and retain all evidence; never infer completion."""


@dataclass(frozen=True)
class ParentFinalCheckpointReadback:
    path: Path
    sha256: str
    native_excel_version: str
    prior_rows: tuple = field(repr=False)
    readback: DailyInputProjectionPreflightNativeReadback = field(repr=False)


def _require_exact_final_history(plan, phase, actual_rows):
    """Only the archive revision, or the archive then COMPLETE, may be added."""
    if type(plan) is not ParentAppliedArchivePlan or phase not in (Phase.APPLIED_ARCHIVE_VERIFIED, Phase.COMPLETE):
        raise ParentFinalCheckpointError("Exact parent plan and final journal phase required")
    archive_op = advance_daily_input_operation(plan.operation, Phase.APPLIED_ARCHIVE_VERIFIED)
    rows = append_operation_journal(plan.prior_rows, archive_op)
    if phase == Phase.COMPLETE:
        rows = append_operation_journal(rows, advance_daily_input_operation(archive_op, Phase.COMPLETE))
    if actual_rows != rows:
        raise ParentFinalCheckpointError("Final journal differs from exact intended history")
    return rows


def _require_same_ancillary_parts(archive, final):
    # Excel may reserialize worksheet/shared-string tables, cache chains,
    # workbook selection state and document metadata during the parent Save.
    # Actual sheet literal/formula/format/protection/defined-name equality
    # is verified separately. Other package parts (including controls and
    # drawings, VBA and styles) must remain bit-for-bit unchanged.
    from .package_probe import WorkbookPackageProbe
    old, _ = _package_members(archive, require_vba=True)
    new, _ = _package_members(final, require_vba=True)
    def stable(parts, path):
        probe = WorkbookPackageProbe(path)
        omitted = {probe.sheet_part(name) for name in probe.sheet_names}
        omitted.update(("xl/sharedStrings.xml", "xl/calcChain.xml", "xl/workbook.xml",
                        "docProps/core.xml", "docProps/app.xml"))
        return {key: value for key, value in parts.items() if key not in omitted}
    if stable(old, archive) != stable(new, final):
        raise ParentFinalCheckpointError("Final checkpoint changed ancillary package parts")


def verify_parent_final_checkpoint(
    workbook_path, *, plan, resolved_readback, archive_path, archive_report,
    expected_phase=Phase.APPLIED_ARCHIVE_VERIFIED,
    source_excel_factory=None, input_ledger_excel_factory=None, master_excel_factory=None,
    therapist_excel_factory=None, archive_excel_factory=None, journal_excel_factory=None,
):
    """Run all existing native verifiers on the exact final XLSM bytes.

    Run before a COMPLETE claim on the APPLIED_ARCHIVE_VERIFIED checkpoint,
    and again after the parent saves the terminal journal revision. No
    report produced here replaces an independently trusted phase receipt.
    """
    if (type(plan) is not ParentAppliedArchivePlan
            or type(resolved_readback) is not DailyInputProjectionPreflightNativeReadback
            or type(archive_report) is not DailyInputPhaseVerifierReport
            or type(expected_phase) is not Phase):
        raise ParentFinalCheckpointError("Exact resolved and archive evidence required")
    if decode_phase_verifier_report(archive_report.to_json()) != archive_report:
        raise ParentFinalCheckpointError("Archive report integrity differs")
    resolved = resolved_readback.preflight
    archive_op = advance_daily_input_operation(plan.operation, Phase.APPLIED_ARCHIVE_VERIFIED)
    if (resolved_readback.source_workbook_sha256 != plan.source_sha256
            or resolved.source_workbook_sha256 != plan.source_sha256
            or resolved.service_date != plan.candidate.service_date
            or resolved.pending_reconciliation_clocks
            or any(state.status == DailySessionStatus.THERAPIST_ABSENT for state in resolved.states)
            or archive_report.evidence_kind != EvidenceKind.APPLIED_ARCHIVE_REOPEN.value
            or archive_report.operation_id != archive_op.operation_id
            or archive_report.service_date != archive_op.service_date
            or archive_report.source_workbook_sha256 != archive_op.source_sha256
            or archive_report.journal_revision != archive_op.revision
            or archive_report.journal_phase != archive_op.phase.value
            or archive_report.verification_result != "VERIFIED"):
        raise ParentFinalCheckpointError("Unresolved or mismatched final evidence")
    raw_final, raw_archive = Path(workbook_path), Path(archive_path)
    if raw_final.is_symlink() or raw_archive.is_symlink():
        raise ParentFinalCheckpointError("Symbolic link checkpoint refused")
    final, archive = raw_final.resolve(strict=True), raw_archive.resolve(strict=True)
    digest = file_sha256(final)
    if (final.suffix.casefold() != ".xlsm" or archive.suffix.casefold() != ".xlsm"
            or final.samefile(archive) or final.samefile(plan.source)
            or file_sha256(archive) != archive_report.evidence_sha256
            or file_sha256(plan.source) != plan.source_sha256
            or _read_journal(archive) != plan.prior_rows):
        raise ParentFinalCheckpointError("Final checkpoint lineage differs")
    rows = _require_exact_final_history(plan, expected_phase, _read_journal(final))
    _require_same_nonarchive_facts(plan.source, archive)
    _require_same_nonarchive_facts(archive, final, excluded_sheet=JOURNAL_SHEET)
    _require_same_ancillary_parts(archive, final)
    if read_finalized_day_snapshots(final) != plan.finalized_history:
        raise ParentFinalCheckpointError("Apply inadvertently changed day finalization")

    # The final preflight uses strict no-pending mode. Only the diagnostic
    # allow-reconciliation flag can differ from the earlier resolved facts.
    expected = replace(resolved, allow_reconciliation_pending=False)
    final_facts = build_daily_input_projection_preflight(
        final, service_date=resolved.service_date, baseline_date=resolved.baseline_date,
        approved_shared_memberships=resolved.approved_shared_memberships,
        allow_empty_day=resolved.allow_empty_day, allow_reconciliation_pending=False,
    )
    rebound = _bind_same_initial_facts(expected, final_facts)
    _, labels = _provider_roster(resolved.settings, resolved.students)
    master = build_master_daily_cells(
        plan.source, service_date=resolved.service_date, projection=resolved.expected_projection,
        entries=resolved.effective_base_entries, patients=resolved.patients,
        provider_labels=labels, states=resolved.states,
    )
    verified = verify_daily_input_projection_preflight_native_readonly(
        final, preflight=rebound, expected_master_daily_cells=master,
        source_excel_factory=source_excel_factory, input_ledger_excel_factory=input_ledger_excel_factory,
        master_excel_factory=master_excel_factory, therapist_excel_factory=therapist_excel_factory,
    )
    archive_verified = verify_applied_archive_native_readonly(
        final, expected_update=plan.update, excel_factory=archive_excel_factory,
    )
    from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly
    version = verify_native_excel_readonly(final, rows, excel_factory=journal_excel_factory)
    if (verified.preflight != rebound or verified.source_workbook_sha256 != digest
            or archive_verified.workbook_sha256 != digest or not version
            or file_sha256(final) != digest or file_sha256(archive) != archive_report.evidence_sha256
            or file_sha256(plan.source) != plan.source_sha256
            or (plan.prepared_snapshot is not None
                and file_sha256(plan.prepared_snapshot) != plan.prepared_snapshot_sha256)):
        raise ParentFinalCheckpointError("Final evidence changed or independent readback differs")
    return ParentFinalCheckpointReadback(final, digest, version, rows, verified)


def capture_parent_final_checkpoint(workbook, *, plan, resolved_readback, archive_path,
                                    archive_report, evidence_root, **native_factories):
    """Parent-owned evidence copy of APPLIED_ARCHIVE_VERIFIED; no Save.

    The report is published only after the actual source/views/history/archive
    native checks and package guard pass. It remains non-authorizing.
    """
    if type(plan) is not ParentAppliedArchivePlan:
        raise ParentFinalCheckpointError("Exact parent archive plan required")
    root = Path(evidence_root)
    if root.is_symlink() or not root.is_dir():
        raise ParentFinalCheckpointError("Existing evidence directory required")
    root = root.resolve(strict=True)
    live = Path(str(workbook.FullName)).resolve(strict=True)
    _require_parent_disk_binding(live, plan)
    if bool(workbook.ReadOnly):
        raise ParentFinalCheckpointError("Writable transaction parent required")
    expected = _require_exact_final_history(
        plan, Phase.APPLIED_ARCHIVE_VERIFIED,
        read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)),
    )
    folder = root / ("final-checkpoint-" + uuid4().hex)
    folder.mkdir(exist_ok=False)
    saved = folder / "pre-complete.xlsm"
    workbook.SaveCopyAs(str(saved))
    verified = verify_parent_final_checkpoint(
        saved, plan=plan, resolved_readback=resolved_readback, archive_path=archive_path,
        archive_report=archive_report, **native_factories,
    )
    _require_parent_disk_binding(live, plan)
    if read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != expected:
        raise ParentFinalCheckpointError("Live journal changed during final evidence capture")
    archive_op = advance_daily_input_operation(plan.operation, Phase.APPLIED_ARCHIVE_VERIFIED)
    complete = advance_daily_input_operation(archive_op, Phase.COMPLETE)
    contract = VERIFIER_CONTRACTS[EvidenceKind.FINAL_WORKBOOK_REOPEN]
    report = create_phase_verifier_report(
        report_id="final-" + uuid4().hex, operation_id=complete.operation_id,
        source_workbook_sha256=complete.source_sha256, service_date=complete.service_date,
        journal_revision=complete.revision, journal_phase=complete.phase.value,
        evidence_kind=contract.evidence_kind.value, verifier_id=contract.verifier_id,
        contract_version=contract.contract_version, verification_method=contract.verification_method,
        verification_result="VERIFIED", evidence_artifact=saved.relative_to(root).as_posix(),
        evidence_sha256=verified.sha256, inspected_scope=list(contract.required_scope),
        native_excel_version=verified.native_excel_version, package_audit_sha256=None,
        prepared_snapshot_sha256=None,
        verified_at_utc=datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00","Z"),
    )
    with (folder / "final-report.json").open("x", encoding="utf-8", newline="\n") as out:
        out.write(report.to_json()+"\n")
        out.flush()
        os.fsync(out.fileno())
    return verified, report


def stage_verified_parent_complete(workbook, *, plan, final_readback, report, claim, evidence_root):
    """Only the pinned trusted gate can authorize COMPLETE. Never saves.

    The actual final Save and independent terminal reopen must still be owned
    by the outer transaction. No return here is an operational success.
    """
    if (type(plan) is not ParentAppliedArchivePlan
            or type(final_readback) is not ParentFinalCheckpointReadback
            or type(report) is not DailyInputPhaseVerifierReport):
        raise ParentFinalCheckpointError("Exact final native readback and report required")
    archive_op = advance_daily_input_operation(plan.operation, Phase.APPLIED_ARCHIVE_VERIFIED)
    complete = advance_daily_input_operation(archive_op, Phase.COMPLETE)
    prefix = _require_exact_final_history(plan, Phase.APPLIED_ARCHIVE_VERIFIED, final_readback.prior_rows)
    require_phase_authorization(complete, expected_prior_rows=prefix, reports=(report,), claims=(claim,))
    root = Path(evidence_root).resolve(strict=True)
    artifact = final_readback.path
    if (artifact.is_symlink() or artifact.resolve(strict=True) != root / report.evidence_artifact
            or report.evidence_sha256 != final_readback.sha256
            or file_sha256(artifact) != final_readback.sha256 or _read_journal(artifact) != prefix):
        raise ParentFinalCheckpointError("Trusted final evidence no longer matches")
    live = Path(str(workbook.FullName)).resolve(strict=True)
    _require_parent_disk_binding(live, plan)
    if bool(workbook.ReadOnly) or read_native_journal_rows(workbook.Worksheets(JOURNAL_SHEET)) != prefix:
        raise ParentFinalCheckpointError("Live parent no longer matches exact final prefix")
    folder = root / ("complete-witness-" + uuid4().hex)
    folder.mkdir(exist_ok=False)
    witness = folder / "before-complete.xlsm"
    workbook.SaveCopyAs(str(witness))
    _require_same_nonarchive_facts(artifact, witness, excluded_sheet=None)
    _require_same_ancillary_parts(artifact,witness)
    _require_parent_disk_binding(live, plan)
    if _read_journal(witness) != prefix or file_sha256(artifact) != final_readback.sha256:
        raise ParentFinalCheckpointError("Final witness changed during handoff")
    return stage_evidence_bound_native_operation_revision(
        workbook, complete, expected_prior_rows=prefix, reports=(report,), claims=(claim,),
    )


def reconstruct_parent_complete_candidate(*, plan, final_readback, final_report, claim,
                                          native_witness, output_path, evidence_root,
                                          resolved_readback, archive_path, archive_report,
                                          **native_factories):
    """Build NEW terminal package from verified APPLIED bytes + native journal.

    As in the already native-verified recovery reconstruction, never promote
    a second Excel serialization of the business workbook. The native witness
    supplies only the exact independently reopened journal. Failure preserves
    every input and any partial output; no canonical workbook is replaced.
    """
    if (type(plan) is not ParentAppliedArchivePlan
            or type(final_readback) is not ParentFinalCheckpointReadback
            or type(final_report) is not DailyInputPhaseVerifierReport):
        raise ParentFinalCheckpointError("Exact verified final checkpoint required")
    archive_op = advance_daily_input_operation(plan.operation, Phase.APPLIED_ARCHIVE_VERIFIED)
    complete = advance_daily_input_operation(archive_op, Phase.COMPLETE)
    prefix = _require_exact_final_history(plan, Phase.APPLIED_ARCHIVE_VERIFIED, final_readback.prior_rows)
    require_phase_authorization(complete, expected_prior_rows=prefix,
                                reports=(final_report,), claims=(claim,))
    from zipfile import ZipFile
    from .daily_input_rollback_candidate import _journal_xml_for_history
    from tools.verify_daily_input_journal_prepared import verify_native_excel_readonly
    root = Path(evidence_root).resolve(strict=True)
    raw = (final_readback.path, Path(native_witness), Path(output_path))
    if any(p.is_symlink() for p in raw):
        raise ParentFinalCheckpointError("Symbolic link terminal evidence refused")
    source, witness, output = (p.resolve() for p in raw)
    for path in (source, witness, output):
        path.relative_to(root)
    if (len({source,witness,output}) != 3 or source.samefile(witness)
            or any(p.suffix.casefold() != ".xlsm" for p in (source,witness,output))
            or output.exists() or not output.parent.is_dir()
            or source != root / final_report.evidence_artifact
            or final_report.evidence_sha256 != final_readback.sha256
            or file_sha256(source) != final_readback.sha256
            or _read_journal(source) != prefix):
        raise ParentFinalCheckpointError("Terminal evidence identity or output path differs")
    expected = append_operation_journal(prefix, complete)
    witness_digest = file_sha256(witness)
    if _read_journal(witness) != expected:
        raise ParentFinalCheckpointError("Native witness does not contain exact COMPLETE")
    _package_members(witness,require_vba=True)
    version = verify_native_excel_readonly(
        witness,expected,excel_factory=native_factories.get("journal_excel_factory"),
    )
    if not version or file_sha256(witness) != witness_digest or file_sha256(source) != final_readback.sha256:
        raise ParentFinalCheckpointError("Native terminal witness changed")
    parts, journal = _package_members(source,require_vba=True)
    terminal_journal = _journal_xml_for_history(parts[journal],expected)
    with ZipFile(source,"r") as original, ZipFile(output,"x") as target:
        for info in original.infolist():
            target.writestr(info,terminal_journal if info.filename==journal else parts[info.filename])
    rebuilt, rebuilt_journal = _package_members(output,require_vba=True)
    if (rebuilt_journal != journal or parts.keys()!=rebuilt.keys()
            or any(parts[k]!=rebuilt[k] for k in parts if k!=journal)):
        raise ParentFinalCheckpointError("Terminal reconstruction changed nonjournal bytes")
    verified = verify_parent_final_checkpoint(
        output,plan=plan,resolved_readback=resolved_readback,archive_path=archive_path,
        archive_report=archive_report,expected_phase=Phase.COMPLETE,**native_factories,
    )
    if (file_sha256(witness)!=witness_digest or file_sha256(source)!=final_readback.sha256
            or verified.prior_rows!=expected or file_sha256(output)!=verified.sha256):
        raise ParentFinalCheckpointError("Terminal reconstruction evidence changed")
    return verified
