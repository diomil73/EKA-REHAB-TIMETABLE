"""Conservative read-only OPC inventory for a private V5 XLSM.

Never prints workbook content, paths, or exception messages. This inventory is not
a privacy certification: opaque parts and embedded content require private review.
"""
from __future__ import annotations

import argparse
from collections import Counter
import hashlib
from pathlib import Path, PurePosixPath
import posixpath
import re
from urllib.parse import unquote, urlsplit
import sys
import zipfile
import xml.etree.ElementTree as ET

REPO_ROOT = Path(__file__).resolve().parents[2]
MAX_MEMBER_BYTES = 64 * 1024 * 1024
MAX_TOTAL_BYTES = 512 * 1024 * 1024
MAX_RATIO = 1000
MAX_MEMBERS = 10000
EMAIL_PATTERN = re.compile(r"(?i)\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b")
PHONE_PATTERN = re.compile(r"(?<!\d)(?:\+\d[\d .()/-]{6,}\d|\d{2,4}[ .()/-]\d{2,4}[ .()/-]\d{2,6})(?!\d)")
IDENTIFIER_PATTERN = re.compile(r"(?<!\d)(?:\d{9}|\d{11})(?!\d)")

CATEGORIES = (
    "worksheets", "shared_strings", "charts", "drawings", "comments",
    "pivot", "names_and_properties", "external_and_connections",
    "custom_xml", "vba", "embeddings", "media", "relationships",
    "other_xml", "other_binary",
)


class SafetyStop(Exception):
    """Stop without exposing clinical content."""


def _category(name: str) -> str:
    n = name.casefold()
    if n.startswith("xl/worksheets/"):
        return "worksheets"
    if n == "xl/sharedstrings.xml":
        return "shared_strings"
    if n.startswith("xl/charts/"):
        return "charts"
    if n.startswith("xl/drawings/"):
        return "drawings"
    if "comment" in n or "person" in n:
        return "comments"
    if "pivot" in n:
        return "pivot"
    if n.startswith("docprops/") or n == "xl/workbook.xml":
        return "names_and_properties"
    if n.startswith("xl/externallinks/") or n.startswith("xl/connections") or "querytables" in n:
        return "external_and_connections"
    if n.startswith("customxml/"):
        return "custom_xml"
    if "vbaproject" in n or n.endswith(".vba"):
        return "vba"
    if n.startswith("xl/embeddings/") or n.startswith("xl/activex/"):
        return "embeddings"
    if n.startswith("xl/media/"):
        return "media"
    if n.endswith(".rels"):
        return "relationships"
    return "other_xml" if n.endswith(".xml") else "other_binary"


def _safe_member(name: str) -> bool:
    p = PurePosixPath(name)
    return (
        bool(name) and not name.startswith("/") and "\\" not in name
        and not name.endswith("/") and all(piece not in ("", ".", "..") for piece in name.split("/"))
        and p.as_posix() == name
    )




def _scan_xml_text(data: bytes, *, probe_tokens: tuple[str, ...] = ()) -> int:
    """Return only an aggregate hit count; never return or log matched text."""
    root = ET.fromstring(data)
    hits = 0
    for element in root.iter():
        candidates = [element.text or "", element.tail or "", *element.attrib.values()]
        for value in candidates:
            if EMAIL_PATTERN.search(value) or PHONE_PATTERN.search(value) or IDENTIFIER_PATTERN.search(value):
                hits += 1
            if any(token and token.casefold() in value.casefold() for token in probe_tokens):
                hits += 1
    return hits


def _validate_relationships(name: str, data: bytes, members: set[str]) -> None:
    """Check that every internal OPC relationship resolves to an existing part."""
    if name == "_rels/.rels":
        base_dir = ""
    else:
        folder, separator, leaf = name.rpartition("/_rels/")
        if not separator or not leaf.endswith(".rels"):
            raise SafetyStop("invalid_relationship_part")
        source_part = folder + "/" + leaf[:-5]
        if source_part.casefold() not in members:
            raise SafetyStop("missing_relationship_source")
        base_dir = posixpath.dirname(source_part)
    root = ET.fromstring(data)
    if root.tag != "{http://schemas.openxmlformats.org/package/2006/relationships}Relationships":
        # Synthetic minimal fixtures use an unqualified root with no targets.
        if root.tag != "Relationships" or len(root):
            raise SafetyStop("invalid_relationship_root")
        return
    ids: set[str] = set()
    for element in root:
        if element.tag != "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship":
            raise SafetyStop("invalid_relationship_entry")
        rel_id = element.get("Id")
        target = element.get("Target")
        mode = element.get("TargetMode", "Internal")
        if not rel_id or rel_id in ids or not target or mode not in ("Internal", "External"):
            raise SafetyStop("invalid_relationship_entry")
        ids.add(rel_id)
        if mode == "External":
            continue  # External links are inventoried, never marked privacy-cleared.
        parsed = urlsplit(target)
        if parsed.scheme or parsed.netloc or parsed.query or "\\" in target:
            raise SafetyStop("invalid_relationship_target")
        decoded = unquote(parsed.path)
        if not decoded or "%" in decoded or "\\" in decoded:
            raise SafetyStop("invalid_relationship_target")
        if decoded.startswith("/"):
            candidate = decoded.lstrip("/")
        else:
            candidate = posixpath.join(base_dir, decoded)
        canonical = posixpath.normpath(candidate)
        if canonical in (".", "..") or canonical.startswith("../") or not _safe_member(canonical):
            raise SafetyStop("unsafe_relationship_target")
        if canonical.casefold() not in members:
            raise SafetyStop("missing_relationship_target")

def inspect(
    path: Path,
    *,
    private_root: Path | None = None,
    probe_tokens: tuple[str, ...] = (),
) -> tuple[str, Counter[str], int, int, int]:
    if (
        not isinstance(probe_tokens, tuple)
        or any(not isinstance(token, str) or not token or len(token) > 128 for token in probe_tokens)
    ):
        raise SafetyStop("invalid_probe_tokens")
    if path.is_symlink() or not path.is_file() or path.suffix.casefold() != ".xlsm":
        raise SafetyStop("invalid_input")
    resolved = path.resolve()
    if resolved == REPO_ROOT or REPO_ROOT in resolved.parents:
        raise SafetyStop("repository_input_forbidden")
    if private_root is not None:
        if private_root.is_symlink() or not private_root.is_dir():
            raise SafetyStop("invalid_private_root")
        root = private_root.resolve()
        if root == REPO_ROOT or REPO_ROOT in root.parents:
            raise SafetyStop("repository_input_forbidden")
        if root not in resolved.parents:
            raise SafetyStop("outside_private_root")
    try:
        with path.open("rb") as stream:
            before = hashlib.file_digest(stream, "sha256").hexdigest()
    except OSError:
        raise SafetyStop("unreadable_input") from None
    counts: Counter[str] = Counter({name: 0 for name in CATEGORIES})
    xml_count = 0
    opaque_count = 0
    textual_findings = 0
    try:
        with zipfile.ZipFile(path, "r") as archive:
            members = archive.infolist()
            if not members or len(members) > MAX_MEMBERS:
                raise SafetyStop("member_count")
            seen: set[str] = set()
            rels: list[tuple[str, bytes]] = []
            total = 0
            for item in members:
                if item.is_dir() or not _safe_member(item.filename):
                    raise SafetyStop("unsafe_member")
                normalized = item.filename.casefold()
                if normalized in seen:
                    raise SafetyStop("duplicate_member")
                seen.add(normalized)
                if item.flag_bits & 1:
                    raise SafetyStop("encrypted_member")
                if item.file_size > MAX_MEMBER_BYTES or item.file_size < 0:
                    raise SafetyStop("member_too_large")
                total += item.file_size
                if total > MAX_TOTAL_BYTES or (
                    item.file_size > 1_000_000 and
                    item.file_size / max(item.compress_size, 1) > MAX_RATIO
                ):
                    raise SafetyStop("size_or_ratio")
                category = _category(item.filename)
                counts[category] += 1
                # Reading every member forces ZIP checksum validation.
                data = archive.read(item)
                if item.filename.casefold().endswith((".xml", ".rels")):
                    try:
                        ET.fromstring(data)
                    except ET.ParseError:
                        raise SafetyStop("invalid_xml") from None
                    xml_count += 1
                    textual_findings += _scan_xml_text(data, probe_tokens=probe_tokens)
                    if item.filename.casefold().endswith(".rels"):
                        rels.append((item.filename, data))
                else:
                    opaque_count += 1
            for rel_name, rel_data in rels:
                _validate_relationships(rel_name, rel_data, seen)
            if "[content_types].xml" not in seen or "_rels/.rels" not in seen:
                raise SafetyStop("missing_opc_roots")
    except (OSError, EOFError, RuntimeError, zipfile.BadZipFile, zipfile.LargeZipFile, ValueError, ImportError):
        raise SafetyStop("unreadable_package") from None
    try:
        with path.open("rb") as stream:
            after = hashlib.file_digest(stream, "sha256").hexdigest()
    except OSError:
        raise SafetyStop("unreadable_input") from None
    if before != after:
        raise SafetyStop("input_changed")
    # Conservative regardless of structural success: personal data in opaque
    # binary/media contents cannot be cleared by a ZIP/XML inventory.
    return "REVIEW_REQUIRED", counts, xml_count, opaque_count, textual_findings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Read-only private V5 XLSM package inventory")
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--private-root", type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        status, counts, xml_count, opaque_count, textual_findings = inspect(args.workbook, private_root=args.private_root)
    except SafetyStop as exc:
        # Only the controlled reason code is printed, never an exception path/content.
        print("H10_V5_DEEP_PACKAGE_AUDIT=SAFETY_STOP")
        print(f"REASON_CODE={exc.args[0]}")
        print("PRIVACY_ACCEPTANCE=NO")
        return 2
    print(f"H10_V5_DEEP_PACKAGE_AUDIT={status}")
    print(f"XML_PARTS_PARSED={xml_count}")
    print(f"OPAQUE_PARTS_REQUIRING_REVIEW={opaque_count}")
    print(f"TEXTUAL_SENSITIVE_FINDINGS={textual_findings}")
    for category in CATEGORIES:
        print(f"COUNT_{category.upper()}={counts[category]}")
    print("INPUT_UNCHANGED=YES")
    print("WORKBOOK_SAVED=NO")
    print("MACROS_EXECUTED=NO")
    print("PRIVACY_ACCEPTANCE=NO")
    print("OPERATIONAL_ACCEPTANCE=NO")
    return 0


if __name__ == "__main__":
    sys.exit(main())
