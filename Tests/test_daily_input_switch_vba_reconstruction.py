"""ZIP-level reconstruction tests; no assertion of native Excel acceptance."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import pytest
from openpyxl import Workbook

from rehab_excel.daily_input_day_switch import DailyInputDaySwitchError
from rehab_excel.daily_input_switch_vba_reconstruction import (
    VBA_PART, NS, verify_vba_only_resource_drift, _write_reconstructed_package,
)


def _members(path):
    with ZipFile(path) as archive:
        return {name:archive.read(name) for name in archive.namelist()}


def _write(path,parts):
    with ZipFile(path,"w") as archive:
        for name,value in parts.items():
            archive.writestr(name,value)


def _fixture(tmp_path):
    seed=tmp_path/"seed.xlsx"
    wb=Workbook()
    wb.active.title="DAILY_INPUT"
    wb.active["A1"]="old"
    wb.create_sheet("DAILY_INPUT_JOURNAL")
    wb.save(seed)
    wb.close()
    old=_members(seed)
    # This is deliberately a package-unit fixture, NOT an application XLSM.
    old[VBA_PART]=b"original-vba"
    new=dict(old)
    new[VBA_PART]=b"modified-vba"
    new["xl/worksheets/sheet1.xml"]=new["xl/worksheets/sheet1.xml"].replace(b">old<",b">new<")
    source,witness=tmp_path/"source.xlsm",tmp_path/"witness.xlsm"
    _write(source,old)
    _write(witness,new)
    return source,witness,old,new


def test_reconstruction_changes_only_exact_vba_and_preserves_input_evidence(tmp_path):
    source,witness,old,new=_fixture(tmp_path)
    before=(source.read_bytes(),witness.read_bytes())
    a,b=verify_vba_only_resource_drift(source,witness)
    output=tmp_path/"reconstructed.xlsm"
    _write_reconstructed_package(a,b,witness,output)
    assert _members(output)=={**new,VBA_PART:old[VBA_PART]}
    assert (source.read_bytes(),witness.read_bytes())==before
    with pytest.raises(FileExistsError):
        _write_reconstructed_package(a,b,witness,output)


@pytest.mark.parametrize("kind",("relationship","sheet_codename","workbook_codename","ui_resource","other_part"))
def test_reconstruction_refuses_changed_bindings_or_unexpected_package_part(tmp_path,kind):
    source,witness,old,new=_fixture(tmp_path)
    if kind=="relationship":
        new["xl/_rels/workbook.xml.rels"]+=b" "
    elif kind=="sheet_codename":
        root=ET.fromstring(new["xl/worksheets/sheet1.xml"])
        root.find(NS+"sheetPr").set("codeName","DifferentSheet")
        new["xl/worksheets/sheet1.xml"]=ET.tostring(root)
    elif kind=="workbook_codename":
        root=ET.fromstring(new["xl/workbook.xml"])
        root.find(NS+"workbookPr").set("codeName","DifferentWorkbook")
        new["xl/workbook.xml"]=ET.tostring(root)
    elif kind=="ui_resource":
        old["xl/drawings/drawing1.xml"]=b"old"
        new["xl/drawings/drawing1.xml"]=b"new"
        _write(source,old)
    else:
        new["docProps/app.xml"]+=b" "
    _write(witness,new)
    with pytest.raises(DailyInputDaySwitchError):
        verify_vba_only_resource_drift(source,witness)
