"""Non-native proof of the narrow restored-witness resource gates."""
import pytest
from tools.fictional_restored_package import verify_anchor_delta, verify_chain_delta
from rehab_excel.daily_input_day_switch import DailyInputDaySwitchError


def drawing(rows=(1, 2, 4, 5), *, col=2, name="button"):
    a, b, c, d = rows
    return (f'<x:wsDr xmlns:x="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
            f'<x:twoCellAnchor><x:from><x:col>{col}</x:col><x:row>{a}</x:row></x:from>'
            f'<x:to><x:col>3</x:col><x:row>{b}</x:row></x:to><x:sp name="{name}"/></x:twoCellAnchor>'
            f'<x:twoCellAnchor><x:from><x:col>2</x:col><x:row>{c}</x:row></x:from>'
            f'<x:to><x:col>3</x:col><x:row>{d}</x:row></x:to><x:sp/></x:twoCellAnchor></x:wsDr>').encode()


def chain(content):
    return ('<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + content + '</calcChain>').encode()


def test_only_four_row_coordinates_allowed():
    verify_anchor_delta(drawing(), drawing((3, 4, 8, 9)))
    for altered in (drawing((3, 4, 8, 9), col=3), drawing((3, 4, 8, 9), name="other"),
                    drawing((1, 4, 8, 9)), drawing((3, 4, 8, 1048576))):
        with pytest.raises(DailyInputDaySwitchError):
            verify_anchor_delta(drawing(), altered)


def test_chain_removal_requires_actual_formula_removal():
    old = chain('<c r="H3" i="12"/><c r="I3"/><c r="B2" i="2"/>')
    new = chain('<c r="I3" i="12"/><c r="B2" i="2"/>')
    removed = {("12", "H3")}
    retained = {("12", "I3"), ("2", "B2")}
    verify_chain_delta(old, new, removed_formulas=removed, current_formulas=retained)
    with pytest.raises(DailyInputDaySwitchError):
        verify_chain_delta(old, new, removed_formulas=set(), current_formulas=retained)
    for altered in (chain('<c r="I3" i="12" l="1"/><c r="B2" i="2"/>'),
                    chain('<c r="I3" i="12"/>'),
                    chain('<c r="I3" i="12"/><c r="B2" i="2"/><c r="B2"/>'),
                    chain('<c r="I3" i="12"/><c r="B2" i="2"/><c r="C2"/>')):
        with pytest.raises(DailyInputDaySwitchError):
            verify_chain_delta(old, altered, removed_formulas=removed, current_formulas=retained)


def test_reconstruction_keeps_original_protected_members(tmp_path, monkeypatch):
    from zipfile import ZipFile
    from tools import fictional_restored_package as module
    source = {"xl/vbaProject.bin": b"original VBA",
              "xl/drawings/drawing3.xml": drawing(),
              "xl/worksheets/sheet1.xml": b"original worksheet"}
    witness = {"xl/vbaProject.bin": b"native VBA",
               "xl/drawings/drawing3.xml": drawing((3, 4, 8, 9)),
               "xl/worksheets/sheet1.xml": b"restored worksheet"}
    native, out = tmp_path / "native.xlsm", tmp_path / "corrected.xlsm"
    with ZipFile(native, "w") as archive:
        for name, value in witness.items():
            archive.writestr(name, value)
    prior = native.read_bytes()

    def parts(path, **kwargs):
        with ZipFile(path) as archive:
            return {name: archive.read(name) for name in archive.namelist()}, None
    monkeypatch.setattr(module, "_package_members", parts)
    protected = {name for name in source if module._protected(name)}
    module.write_reconstructed(source, witness, protected, native, out)
    assert parts(out)[0] == {**witness, **{n: source[n] for n in protected}}
    assert native.read_bytes() == prior
    with pytest.raises(FileExistsError):
        module.write_reconstructed(source, witness, protected, native, out)
