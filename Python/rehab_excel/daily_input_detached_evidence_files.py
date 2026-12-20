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


def _windows_handle_identity(handle):
    """Use one Win32 metadata source for BOTH pathname and actual read handle.

    On Windows CPython's lstat and CRT fstat do not necessarily expose the same
    file ID/creation/change-time fields. Never fall back to size/time alone.
    """
    import ctypes as c
    from ctypes import wintypes as w

    class FileIdInfo(c.Structure):
        _fields_=[("volume",c.c_uint64),("file_id",c.c_ubyte*16)]

    class FileBasicInfo(c.Structure):
        _fields_=[("creation",c.c_int64),("access",c.c_int64),
                  ("write",c.c_int64),("change",c.c_int64),("attributes",w.DWORD)]

    class FileStandardInfo(c.Structure):
        _fields_=[("allocation",c.c_int64),("size",c.c_int64),("links",w.DWORD),
                  ("delete_pending",c.c_ubyte),("directory",c.c_ubyte)]

    kernel=c.WinDLL("kernel32",use_last_error=True)
    query=kernel.GetFileInformationByHandleEx
    query.argtypes=[w.HANDLE,c.c_int,w.LPVOID,w.DWORD]
    query.restype=w.BOOL
    identity,basic,standard=FileIdInfo(),FileBasicInfo(),FileStandardInfo()
    for kind,info in ((18,identity),(0,basic),(1,standard)):
        if not query(handle,kind,c.byref(info),c.sizeof(info)):
            raise c.WinError(c.get_last_error())
    # No directory, reparse point, pending deletion or unidentified file.
    fid=bytes(identity.file_id)
    _require(any(fid) and not (basic.attributes & 0x410)
             and not standard.directory and not standard.delete_pending
             and standard.size>=0 and standard.links>0,
             "Windows evidence handle is not an identifiable regular file")
    return (identity.volume,fid,standard.size,basic.write,basic.change,basic.creation)


def _snapshot_path(path):
    if os.name!="nt":
        st=path.lstat()
        _require(_regular(st),"Evidence path is not a regular file")
        return _identity(st)
    import ctypes as c
    from ctypes import wintypes as w
    kernel=c.WinDLL("kernel32",use_last_error=True)
    create=kernel.CreateFileW
    create.argtypes=[w.LPCWSTR,w.DWORD,w.DWORD,w.LPVOID,w.DWORD,w.DWORD,w.HANDLE]
    create.restype=w.HANDLE
    close=kernel.CloseHandle
    close.argtypes=[w.HANDLE]
    close.restype=w.BOOL
    # Metadata-only handle, all sharing enabled, open existing reparse point
    # itself rather than silently following it.
    handle=create(str(path),0x80,7,None,3,0x00200000,None)
    if handle==c.c_void_p(-1).value:
        raise c.WinError(c.get_last_error())
    try:
        return _windows_handle_identity(handle)
    finally:
        close(handle)


def _snapshot_fd(fd):
    if os.name=="nt":
        import msvcrt
        return _windows_handle_identity(msvcrt.get_osfhandle(fd))
    st=os.fstat(fd)
    _require(_regular(st),"Evidence descriptor is not a regular file")
    return _identity(st)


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
    before=_snapshot_path(p)
    _require(before[2]<=limit,"Evidence file exceeds bound")
    flags=os.O_RDONLY | getattr(os,"O_BINARY",0) | getattr(os,"O_NOFOLLOW",0)
    fd=os.open(p,flags)
    with os.fdopen(fd,"rb") as stream:
        initial=_snapshot_fd(stream.fileno())
        _require(initial==before,"Evidence file identity changed on open")
        data=stream.read(limit+1)
        final=_snapshot_fd(stream.fileno())
        _require(len(data)==before[2]<=limit and final==before,
                 "Evidence file changed during bounded read")
    _require(_path(root,locator)==p and _snapshot_path(p)==before,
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
            p,identity,data=_read(root,locator,limit)
            ident=identity[:2]
            _require(ident not in snapshots or snapshots[ident][0]==p,
                     "Hard-linked evidence alias")
            if envelope:
                _require(ident not in snapshots,"Repeated or overlapping report/claim file")
                envelopes.add(ident)
            else:
                _require(ident not in envelopes,"Evidence artifact overlaps proof envelope")
            _require(ident not in snapshots or snapshots[ident][1:]==(identity,locator),
                     "Evidence snapshot identity changed")
            snapshots[ident]=(p,identity,locator)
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
        _require(all(_path(root,loc)==p and _snapshot_path(p)==identity
                     for p,identity,loc in snapshots.values()),"Evidence files changed during detached audit")
        return result
    except (OSError,ValueError,TypeError,AttributeError,IndexError) as exc:
        if isinstance(exc,VerifierAttestationError):
            raise
        raise VerifierAttestationError("Detached file evidence unavailable or invalid") from exc
