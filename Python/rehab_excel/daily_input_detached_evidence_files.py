"""Read-only file transport for detached signature auditing, not an authorizer.

The caller supplies an independent public policy pin/clock. Evidence-root
files are untrusted; no key, policy discovery, journal or Excel write occurs.
"""
from __future__ import annotations

from pathlib import Path, PurePosixPath
import os
import stat

from .daily_input_detached_attestation_audit import audit_detached_phase_evidence
from .daily_input_phase_verifier_contract import decode_phase_verifier_report
from .daily_input_verifier_attestation import VerifierAttestationError


def _require(condition, message):
    if not condition:
        raise VerifierAttestationError(message)


def _regular(st):
    # Reject Windows reparse points (including junctions), not just POSIX links.
    return stat.S_ISREG(st.st_mode) and not (getattr(st,"st_file_attributes",0) & 0x400)


def _directory(st):
    return stat.S_ISDIR(st.st_mode) and not (getattr(st,"st_file_attributes",0) & 0x400)


def _identity(st):
    return (st.st_dev,st.st_ino,st.st_size,st.st_mtime_ns,st.st_ctime_ns)


def _path(root, locator):
    _require(type(locator) is str and locator and "\\" not in locator and ":" not in locator,
             "Invalid relative evidence locator")
    relative=PurePosixPath(locator)
    _require(not relative.is_absolute() and relative.as_posix()==locator
             and all(part not in ("",".","..") for part in relative.parts),
             "Invalid relative evidence locator")
    p=root
    for part in relative.parts[:-1]:
        p=p/part
        _require(_directory(p.lstat()),"Linked or non-directory evidence ancestor")
    p=p/relative.parts[-1]
    _require(_regular(p.lstat()) and p.resolve(strict=True).is_relative_to(root),
             "Linked or non-regular evidence file")
    return p


def _read(root, locator, limit):
    p=_path(root,locator)
    before=p.lstat()
    _require(_regular(before) and before.st_size<=limit,"Evidence file exceeds bound or is not regular")
    flags=os.O_RDONLY | getattr(os,"O_BINARY",0) | getattr(os,"O_NOFOLLOW",0)
    fd=os.open(p,flags)
    with os.fdopen(fd,"rb") as stream:
        initial=os.fstat(stream.fileno())
        _require(_regular(initial) and _identity(initial)==_identity(before),"Evidence file identity changed on open")
        data=stream.read(limit+1)
        final=os.fstat(stream.fileno())
        _require(len(data)==before.st_size<=limit and _identity(final)==_identity(before),
                 "Evidence file changed during bounded read")
    _require(_path(root,locator)==p and _identity(p.lstat())==_identity(before),
             "Evidence file changed after read")
    return p,before,data


def _canonical_report(raw):
    # Native report adapters write exactly one terminal LF; the signed report
    # itself is canonical JSON with no trailing newline. No arbitrary strip.
    return raw[:-1] if raw.endswith(b"\n") else raw


def audit_detached_phase_evidence_files(*, evidence_root, proof_locators, operation,
        prior_rows, policy_bytes, independently_pinned_policy_sha256, trusted_now_utc,
        max_artifact_bytes=128*1024*1024):
    """Load exact (report, claim) relative file pairs and report-bound artifacts.

    Only detached audit results are returned, never authorized journal rows.
    Byte digests/signatures bind the snapshotted evidence; portable file checks
    detect ordinary concurrent changes, not a hostile machine/administrator.
    """
    _require(type(max_artifact_bytes) is int and 0<max_artifact_bytes<=512*1024*1024,
             "Explicit bounded evidence size required")
    _require(type(proof_locators) is tuple and 0<len(proof_locators)<=2,
             "Exact proof file pairs required")
    try:
        raw_root=Path(evidence_root).absolute()
        _require(all(_directory(p.lstat()) for p in (raw_root,*raw_root.parents)),
                 "Linked or non-directory evidence root")
        root=raw_root.resolve(strict=True)
        snapshots={}
        envelopes=set()
        proofs=[]
        def read(locator,limit,*,envelope=False):
            p,st,data=_read(root,locator,limit)
            ident=(st.st_dev,st.st_ino)
            _require(ident not in snapshots or snapshots[ident][0]==p,
                     "Hard-linked evidence alias")
            if envelope:
                _require(ident not in snapshots,"Repeated or overlapping report/claim file")
                envelopes.add(ident)
            else:
                _require(ident not in envelopes,"Evidence artifact overlaps proof envelope")
            _require(ident not in snapshots or snapshots[ident][1:]==(_identity(st),locator),
                     "Evidence snapshot identity changed")
            snapshots[ident]=(p,_identity(st),locator)
            return data
        for pair in proof_locators:
            _require(type(pair) is tuple and len(pair)==2,"Invalid proof locator pair")
            report_raw=_canonical_report(read(pair[0],128*1024,envelope=True))
            claim_raw=read(pair[1],128*1024,envelope=True)
            report=decode_phase_verifier_report(report_raw)
            artifact=read(report.evidence_artifact,max_artifact_bytes)
            proofs.append((report_raw,claim_raw,artifact))
        result=audit_detached_phase_evidence(operation=operation,prior_rows=prior_rows,proofs=tuple(proofs),
            policy_bytes=policy_bytes,independently_pinned_policy_sha256=independently_pinned_policy_sha256,
            trusted_now_utc=trusted_now_utc)
        _require(all(_path(root,loc)==p and _identity(p.lstat())==identity
                     for p,identity,loc in snapshots.values()),"Evidence files changed during detached audit")
        return result
    except (OSError,ValueError,TypeError,AttributeError,IndexError) as exc:
        if isinstance(exc,VerifierAttestationError):
            raise
        raise VerifierAttestationError("Detached file evidence unavailable or invalid") from exc
