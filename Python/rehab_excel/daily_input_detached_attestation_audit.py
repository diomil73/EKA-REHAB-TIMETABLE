"""Public-key audit of detached phase evidence; deliberately NOT authorization.

No signing key, default trust anchor, enrolled execution identity, journal write,
or production call site. The pin, policy bytes and UTC clock MUST come from a
future independently administered host, never from a workbook or report.
Even a successful audit does not change the existing deny-by-default gate.
"""
from __future__ import annotations

from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from hashlib import sha256
import base64
import json
import re

from .daily_input_journal import append_operation_journal, decode_operation_journal
from .daily_input_operation import DailyInputOperation, DailyInputOperationPhase
from .daily_input_phase_evidence import EvidenceKind, required_evidence_for_transition
from .daily_input_phase_verifier_contract import (
    VERIFIER_CONTRACTS, decode_phase_verifier_report, validate_phase_verifier_report_binding,
)
from .daily_input_verifier_attestation import (
    VerifierAttestationError, decode_untrusted_attestation_claim, _utc,
)

POLICY_SCHEMA = "diomil-detached-verifier-public-policy-v1"
DOMAIN = b"DIOMIL-DETACHED-VERIFIER-ATTESTATION-V1\x00"
_HEX = re.compile(r"[0-9a-f]{64}")
_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9._:-]{0,127}")
_POLICY_FIELDS = {"schema", "valid_from_utc", "valid_until_utc", "max_claim_seconds", "grants", "revoked_key_ids"}
_GRANT_FIELDS = {"key_id", "public_key_b64", "verifier_id", "contract_version", "evidence_kind", "build_sha256"}


def _require(condition, message):
    if not condition:
        raise VerifierAttestationError(message)


def _canonical(value):
    return json.dumps(value, sort_keys=True, separators=(",", ":"), ensure_ascii=True,
                      allow_nan=False).encode("ascii")


def _digest(data):
    return sha256(data).hexdigest()


def _raw_key(text):
    _require(type(text) is str, "Invalid public key encoding")
    try:
        raw = base64.b64decode(text, validate=True)
    except (ValueError, TypeError) as exc:
        raise VerifierAttestationError("Invalid public key encoding") from exc
    _require(len(raw) == 32 and base64.b64encode(raw).decode("ascii") == text,
             "Invalid Ed25519 public key")
    return raw


def _policy(raw, pin, now):
    _require(type(raw) is bytes and type(pin) is str and _HEX.fullmatch(pin)
             and _digest(raw) == pin, "Independent policy pin mismatch")
    try:
        data = json.loads(raw.decode("ascii"))
        _require(type(data) is dict and set(data) == _POLICY_FIELDS and _canonical(data) == raw,
                 "Noncanonical or unexpected public policy")
        _require(data["schema"] == POLICY_SCHEMA, "Unknown policy schema")
        start, end = _utc(data["valid_from_utc"]), _utc(data["valid_until_utc"])
        _require(start <= now < end, "Public policy not currently valid")
        limit = data["max_claim_seconds"]
        _require(type(limit) is int and 0 < limit <= 86400, "Invalid claim lifetime policy")
        revoked = data["revoked_key_ids"]
        _require(type(revoked) is list and all(type(k) is str and _ID.fullmatch(k) for k in revoked)
                 and len(set(revoked)) == len(revoked), "Invalid revoked key set")
        grants = data["grants"]
        _require(type(grants) is list and bool(grants), "No public verifier grants")
        identities, key_bytes, grant_ids = {}, {}, set()
        for grant in grants:
            _require(type(grant) is dict and set(grant) == _GRANT_FIELDS, "Invalid public grant fields")
            key = grant["key_id"]
            _require(type(key) is str and _ID.fullmatch(key), "Invalid grant key ID")
            _require(type(grant["build_sha256"]) is str and _HEX.fullmatch(grant["build_sha256"]),
                     "Invalid pinned verifier build")
            contract = VERIFIER_CONTRACTS[EvidenceKind(grant["evidence_kind"])]
            _require((grant["verifier_id"], grant["contract_version"]) ==
                     (contract.verifier_id, contract.contract_version), "Unknown pinned contract")
            pub = _raw_key(grant["public_key_b64"])
            _require(key not in identities or identities[key] == pub, "Ambiguous public key ID")
            _require(pub not in key_bytes or key_bytes[pub] == key, "Public key alias refused")
            identity = (key, grant["evidence_kind"], grant["verifier_id"], grant["contract_version"],
                        grant["build_sha256"])
            _require(identity not in grant_ids, "Duplicate public grant")
            identities[key], key_bytes[pub] = pub, key
            grant_ids.add(identity)
        return start, end, limit, frozenset(revoked), identities, grant_ids
    except (UnicodeError, ValueError, TypeError, KeyError) as exc:
        if isinstance(exc, VerifierAttestationError):
            raise
        raise VerifierAttestationError("Invalid pinned public policy") from exc


def detached_claim_signing_bytes(claim, *, operation, prior_rows, policy_sha256):
    """Sign full candidate journal history and pinned policy as well as claim.

    The legacy claim fields alone omit operator decision/failure details and
    prior journal prefix; bind all of those using the exact canonical rows.
    """
    from .daily_input_verifier_attestation import UntrustedVerifierAttestationClaim
    _require(type(claim) is UntrustedVerifierAttestationClaim, "Invalid detached claim type")
    data = asdict(claim)
    data.pop("signature_b64")
    _require(type(policy_sha256) is str and _HEX.fullmatch(policy_sha256),
             "Invalid signed policy digest")
    _require(type(operation) is DailyInputOperation and type(prior_rows) is tuple,
             "Exact signed journal candidate required")
    proposed = append_operation_journal(prior_rows, operation)
    return DOMAIN + _canonical({"claim": data, "policy_sha256": policy_sha256,
                               "candidate_journal_sha256": _digest(_canonical(proposed))})


@dataclass(frozen=True)
class DetachedPhaseAudit:
    """Audit record ONLY; cannot be passed as a phase authorization."""
    operation_id: str
    revision: int
    phase: str
    policy_sha256: str
    report_sha256s: tuple[str, ...]
    evidence_sha256s: tuple[str, ...]


def audit_detached_phase_evidence(*, operation, prior_rows, proofs, policy_bytes,
                                  independently_pinned_policy_sha256, trusted_now_utc):
    """Audit exact transition + independent key/build policy, signatures and artifact bytes.

    proofs: tuple of (canonical report bytes, canonical claim bytes, artifact bytes).
    No filesystem/network/clock reads; host MUST supply trusted policy pin and time.
    Artifacts are checked by digest, NOT rerun by this function. Existing native
    adapters and authenticated execution remain prerequisites for production.
    """
    _require(type(operation) is DailyInputOperation, "Exact operation required")
    _require(type(trusted_now_utc) is datetime and trusted_now_utc.tzinfo is timezone.utc,
             "Explicit trusted UTC clock required")
    _require(type(prior_rows) is tuple and type(proofs) is tuple, "Exact prior/proof tuples required")
    policy_start, policy_end, limit, revoked, keys, grants = _policy(
        policy_bytes, independently_pinned_policy_sha256, trusted_now_utc)
    try:
        prior = decode_operation_journal(prior_rows)
        _require(not prior or prior[-1] != operation, "Phase audit replay refused")
        append_operation_journal(prior_rows, operation)
        previous = None if operation.phase == DailyInputOperationPhase.PREPARED else prior[-1]
        required = ((EvidenceKind.PREPARED_SNAPSHOT,) if previous is None
                    else required_evidence_for_transition(previous, operation))
        _require(len(proofs) == len(required), "Wrong number of required phase proofs")
        audited = {}
        for proof in proofs:
            _require(type(proof) is tuple and len(proof) == 3 and all(type(x) is bytes for x in proof),
                     "Canonical proof and artifact bytes required")
            report_raw, claim_raw, artifact = proof
            report = decode_phase_verifier_report(report_raw)
            contract = validate_phase_verifier_report_binding(report, operation, previous_operation=previous)
            kind = contract.evidence_kind
            _require(kind in required and kind not in audited, "Duplicate or unexpected phase proof")
            claim = decode_untrusted_attestation_claim(claim_raw)
            fields = ("verifier_id", "contract_version", "evidence_kind", "report_sha256",
                      "source_workbook_sha256", "operation_id", "service_date", "journal_revision", "journal_phase")
            _require(all(getattr(claim, field) == getattr(report, field) for field in fields),
                     "Signed claim differs from exact report")
            _require(_digest(artifact) == report.evidence_sha256, "Evidence artifact bytes differ")
            signer = claim.signer_key_id
            grant = (signer, claim.evidence_kind, claim.verifier_id, claim.contract_version,
                     claim.verifier_build_sha256)
            _require(signer not in revoked and grant in grants, "Signer or build not pinned / revoked")
            issued, expires = _utc(claim.issued_at_utc), _utc(claim.expires_at_utc)
            verified = datetime.fromisoformat(report.verified_at_utc.replace("Z", "+00:00"))
            _require(policy_start <= verified <= issued <= trusted_now_utc < expires <= policy_end
                     and (expires - verified).total_seconds() <= limit, "Stale or future verifier proof")
            try:
                from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
                from cryptography.exceptions import InvalidSignature
            except ImportError as exc:
                raise VerifierAttestationError("Ed25519 provider unavailable") from exc
            try:
                Ed25519PublicKey.from_public_bytes(keys[signer]).verify(
                    base64.b64decode(claim.signature_b64, validate=True),
                    detached_claim_signing_bytes(claim, operation=operation, prior_rows=prior_rows,
                        policy_sha256=independently_pinned_policy_sha256))
            except (InvalidSignature, ValueError) as exc:
                raise VerifierAttestationError("Detached signature invalid") from exc
            audited[kind] = (report.report_id, report.report_sha256, report.evidence_sha256)
        _require(set(audited) == set(required)
                 and len({v[0] for v in audited.values()}) == len(required), "Incomplete or repeated report identity")
        return DetachedPhaseAudit(operation.operation_id, operation.revision, operation.phase.value,
            independently_pinned_policy_sha256, tuple(audited[k][1] for k in required),
            tuple(audited[k][2] for k in required))
    except (ValueError, TypeError, IndexError, KeyError, AttributeError) as exc:
        if isinstance(exc, VerifierAttestationError):
            raise
        raise VerifierAttestationError("Detached phase evidence audit failed") from exc
