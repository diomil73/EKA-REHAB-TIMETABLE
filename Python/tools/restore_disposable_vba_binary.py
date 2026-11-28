"""Create a NEW disposable XLSM with its VBA binary restored from approved preview.

The input XLSM (with the new shape) is NEVER overwritten. The donor XLSM
is NEVER overwritten. No Excel COM or macros are involved. Preserve all
non-VBA archive member uncompressed bytes from the candidate exactly.
The resulting XLSM remains UNTRUSTED until independent native VBA + form audit.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import os
from tempfile import NamedTemporaryFile
from zipfile import ZipFile, BadZipFile
import sys

ROOT = Path(__file__).resolve().parents[2]
PREVIEWS = (ROOT / "Excel" / "previews").resolve()
VBA_MEMBER = "xl/vbaProject.bin"
MAX_TOTAL_UNCOMPRESSED = 512 * 1024 * 1024


def digest(path: Path) -> str:
    h = sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def validated(path: Path, *, must_exist: bool) -> Path:
    path = path.resolve()
    if not path.is_relative_to(PREVIEWS) or path.suffix.lower() != ".xlsm":
        raise ValueError("Only XLSM under Excel/previews allowed")
    if must_exist and not path.is_file():
        raise ValueError("Required input XLSM missing")
    if not must_exist and path.exists():
        raise ValueError("Output must be new and nonexistent")
    return path


def members(archive: ZipFile) -> dict[str, object]:
    info = archive.infolist()
    names = [i.filename for i in info]
    if len(names) != len(set(names)) or VBA_MEMBER not in names:
        raise ValueError("Ambiguous ZIP members or missing VBA project")
    if sum(i.file_size for i in info) > MAX_TOTAL_UNCOMPRESSED:
        raise ValueError("Workbook ZIP exceeds maximum uncompressed size")
    return {i.filename: i for i in info}


def restore(donor: Path, candidate: Path, output: Path) -> int:
    temp = None
    try:
        donor = validated(donor, must_exist=True)
        candidate = validated(candidate, must_exist=True)
        output = validated(output, must_exist=False)
        if len({donor, candidate, output}) != 3:
            raise ValueError("Donor, candidate and output must be distinct")
        donor_sha, candidate_sha = digest(donor), digest(candidate)
        with ZipFile(donor) as z_donor, ZipFile(candidate) as z_candidate:
            donor_items = members(z_donor)
            candidate_items = members(z_candidate)
            if set(donor_items) != set(candidate_items):
                # Workbook topology must remain unchanged by a one-shape addition.
                raise ValueError("ZIP member inventory changed")
            if any(name.lower().find("vbasignature") >= 0 for name in candidate_items):
                raise ValueError("Signed VBA project not supported")
            donor_vba = z_donor.read(VBA_MEMBER)
            if not donor_vba:
                raise ValueError("Missing donor VBA content")
            with NamedTemporaryFile(prefix="diomil_vba_restore_", suffix=".xlsm",
                                    dir=output.parent, delete=False) as tmp:
                temp = Path(tmp.name)
            with ZipFile(temp, "w") as z_output:
                z_output.comment = z_candidate.comment
                for info in z_candidate.infolist():
                    data = donor_vba if info.filename == VBA_MEMBER else z_candidate.read(info.filename)
                    z_output.writestr(info, data)

        with ZipFile(output if False else temp) as z_out, ZipFile(candidate) as z_cand:
            out_items = members(z_out)
            if set(out_items) != set(candidate_items):
                raise ValueError("Restored archive member inventory mismatch")
            for name in candidate_items:
                if name == VBA_MEMBER:
                    if z_out.read(name) != donor_vba:
                        raise ValueError("Donor VBA binary not restored")
                elif z_out.read(name) != z_cand.read(name):
                    raise ValueError("Non-VBA member unexpectedly changed")
        if digest(donor) != donor_sha or digest(candidate) != candidate_sha:
            raise ValueError("Input workbook changed during restore")
        # Output is known absent; never overwrite.
        if output.exists():
            raise ValueError("Output appeared concurrently")
        os.link(temp, output)
        print("RESTORED_VBA_BINARY_MATCHES_DONOR=YES")
        print("ALL_NON_VBA_MEMBERS_MATCH_CANDIDATE=YES")
        print("DONOR_AND_CANDIDATE_UNCHANGED=YES")
        print("NATIVE_VBA_AND_USERFORM_AUDIT_REQUIRED=YES")
        return 0
    except (Exception,) as exc:
        print(f"VBA_BINARY_RESTORE=SAFETY_STOP: {type(exc).__name__}: {exc}")
        return 2
    finally:
        if temp is not None:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--donor", type=Path, required=True)
    parser.add_argument("--candidate", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    return restore(args.donor, args.candidate, args.output)


if __name__ == "__main__":
    raise SystemExit(main())
