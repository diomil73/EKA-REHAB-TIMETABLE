"""COM-free synthetic ZIP tests for VBA restoration into a new disposable XLSM."""
from pathlib import Path
from zipfile import ZipFile

from tools import restore_disposable_vba_binary as tool


def _zip(path: Path, *, vba: bytes, shape: bytes = b"original", extra=False):
    with ZipFile(path, "w") as archive:
        archive.writestr("xl/vbaProject.bin", vba)
        archive.writestr("xl/drawings/drawing1.xml", shape)
        if extra:
            archive.writestr("xl/extra.xml", b"extra")


def test_restores_only_vba_binary_without_mutating_inputs(tmp_path, monkeypatch):
    monkeypatch.setattr(tool, "PREVIEWS", tmp_path)
    donor, candidate, output = (tmp_path / x for x in ("donor.xlsm", "candidate.xlsm", "restored.xlsm"))
    _zip(donor, vba=b"old-project")
    _zip(candidate, vba=b"resaved-project", shape=b"existing-shapes-plus-master")
    before = (tool.digest(donor), tool.digest(candidate))
    assert tool.restore(donor, candidate, output) == 0
    assert (tool.digest(donor), tool.digest(candidate)) == before
    with ZipFile(output) as archive:
        assert archive.read("xl/vbaProject.bin") == b"old-project"
        assert archive.read("xl/drawings/drawing1.xml") == b"existing-shapes-plus-master"


def test_rejects_modified_zip_member_inventory(tmp_path, monkeypatch):
    monkeypatch.setattr(tool, "PREVIEWS", tmp_path)
    donor, candidate, output = (tmp_path / x for x in ("donor.xlsm", "candidate.xlsm", "restored.xlsm"))
    _zip(donor, vba=b"vba")
    _zip(candidate, vba=b"vba-modified", extra=True)
    assert tool.restore(donor, candidate, output) == 2
    assert not output.exists()


def test_never_overwrites_existing_output(tmp_path, monkeypatch):
    monkeypatch.setattr(tool, "PREVIEWS", tmp_path)
    donor, candidate, output = (tmp_path / x for x in ("donor.xlsm", "candidate.xlsm", "restored.xlsm"))
    _zip(donor, vba=b"old")
    _zip(candidate, vba=b"new")
    output.write_bytes(b"do not replace")
    assert tool.restore(donor, candidate, output) == 2
    assert output.read_bytes() == b"do not replace"
