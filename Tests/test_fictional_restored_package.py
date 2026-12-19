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


def cache_package():
    from tools import fictional_restored_package as m
    rel = (f'<Relationship Id="rId3" Type="{m.CHAIN_REL}" Target="calcChain.xml"/>').encode()
    override = (f'<Override PartName="/{m.CHAIN}" ContentType="{m.CHAIN_TYPE}"/>').encode()
    rels = (b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            b'<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>\n'
            + rel + b'\n<Relationship Id="rId2" Type="vba" Target="vbaProject.bin"/>\n</Relationships>')
    types = (b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
             b'<Default Extension="xml" ContentType="application/xml"/>\n'
             + override + b'\n</Types>')
    parts = {m.CHAIN: chain('<c r="H3" i="12"/>'), m.WORKBOOK_RELS: rels, m.CONTENT_TYPES: types,
             "xl/workbook.xml": b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
             "xl/vbaProject.bin": b"VBA", "xl/drawings/drawing3.xml": drawing(),
             "xl/worksheets/sheet1.xml": b'<worksheet><c r="A1"><f>1+2</f><v>3</v></c></worksheet>'}
    return parts, rel, override


def test_optional_chain_removal_exact_and_immutable():
    from tools import fictional_restored_package as m
    parts, rel, override = cache_package()
    before = dict(parts)
    expected = dict(parts)
    del expected[m.CHAIN]
    expected[m.WORKBOOK_RELS] = expected[m.WORKBOOK_RELS].replace(rel, b"")
    expected[m.CONTENT_TYPES] = expected[m.CONTENT_TYPES].replace(override, b"")
    assert m.without_optional_calculation_chain(parts) == expected
    assert parts == before


def test_optional_chain_removal_rejects_ambiguous_or_unexpected_package():
    from tools import fictional_restored_package as m
    parts, rel, override = cache_package()
    for mutation in (
        {m.WORKBOOK_RELS: parts[m.WORKBOOK_RELS].replace(rel, b"")},
        {m.WORKBOOK_RELS: parts[m.WORKBOOK_RELS].replace(rel, rel + rel)},
        {m.WORKBOOK_RELS: parts[m.WORKBOOK_RELS].replace(rel, rel.replace(b'/>', b' TargetMode="External"/>'))},
        {m.WORKBOOK_RELS: parts[m.WORKBOOK_RELS].replace(rel, rel.replace(b'rId3', b'rId1'))},
        {m.CONTENT_TYPES: parts[m.CONTENT_TYPES].replace(override, b"")},
        {m.CONTENT_TYPES: parts[m.CONTENT_TYPES].replace(override, override + override)},
        {"xl/_rels/calcChain.xml.rels": parts[m.WORKBOOK_RELS]},
        {"_xmlsignatures/sig1.xml": b"signature"},
        {"xl/worksheets/_rels/sheet1.xml.rels": parts[m.WORKBOOK_RELS].replace(b'calcChain.xml', b'../calcChain.xml')},
        {"xl/workbook.xml": b'<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId3"/>'},
    ):
        with pytest.raises(DailyInputDaySwitchError):
            m.without_optional_calculation_chain({**parts, **mutation})


def test_reconstructed_zip_omits_only_optional_cache_and_restores_protected(tmp_path, monkeypatch):
    from zipfile import ZipFile
    from tools import fictional_restored_package as m
    original, _, _ = cache_package()
    witness = dict(original)
    witness[m.CHAIN] = chain('<c r="I3" i="12"/>')
    witness["xl/vbaProject.bin"] = b"native VBA"
    witness["xl/drawings/drawing3.xml"] = drawing((3, 4, 8, 9))
    witness["xl/worksheets/sheet1.xml"] = b"restored worksheet"
    native, out = tmp_path / "native.xlsm", tmp_path / "corrected.xlsm"
    with ZipFile(native, "w") as archive:
        for name, value in witness.items():
            archive.writestr(name, value)
    prior = native.read_bytes()

    def parts(path, **kwargs):
        with ZipFile(path) as archive:
            return {name: archive.read(name) for name in archive.namelist()}, None
    monkeypatch.setattr(m, "_package_members", parts)
    protected = {n for n in original if m._protected(n)}
    m.write_reconstructed(original, witness, protected, native, out, omit_optional_chain=True)
    expected = m.without_optional_calculation_chain({**witness, **{n: original[n] for n in protected}})
    assert parts(out)[0] == expected
    assert native.read_bytes() == prior


def test_real_ooxml_formula_workbook_reopens_without_optional_chain(tmp_path):
    from zipfile import ZipFile
    from openpyxl import Workbook, load_workbook
    from tools import fictional_restored_package as m
    path = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = 2
    workbook.active["B1"] = "=A1+1"
    workbook.save(path)
    workbook.close()
    with ZipFile(path) as archive:
        original = {name: archive.read(name) for name in archive.namelist()}
    _, rel, override = cache_package()
    with_cache = dict(original)
    with_cache[m.CHAIN] = chain('<c r="B1" i="1"/>')
    with_cache[m.WORKBOOK_RELS] = original[m.WORKBOOK_RELS].replace(
        b"</Relationships>", rel.replace(b'rId3', b'rId99') + b"</Relationships>")
    with_cache[m.CONTENT_TYPES] = original[m.CONTENT_TYPES].replace(b"</Types>", override + b"</Types>")
    cleaned = m.without_optional_calculation_chain(with_cache)
    assert cleaned == original
    output = tmp_path / "cleaned.xlsx"
    with ZipFile(output, "w") as archive:
        for name, value in cleaned.items():
            archive.writestr(name, value)
    reopened = load_workbook(output, data_only=False, read_only=True)
    try:
        assert reopened.active["A1"].value == 2
        assert reopened.active["B1"].value == "=A1+1"
    finally:
        reopened.close()
