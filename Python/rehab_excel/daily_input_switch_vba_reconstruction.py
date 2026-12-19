"""Preservation-first repair of a fictional native switch witness only.

A native Excel Save can rewrite the VBA project package even when macros are
disabled. We make NO inference that differing binary bytes are harmless.
Require all other resource/relationship bindings and native component source
identities to match, then create a NEW package with the exact original VBA
binary and every other member from the saved witness. The usual strict scope
and independent native business readbacks still apply to the reconstructed
copy; no Save, VBA execution, promotion or phase authorization.
"""
from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from hashlib import sha256

from openpyxl import load_workbook

from .authoritative_commit import file_sha256
from .application_contract import assert_application_contract
from .daily_input_day_switch import DailyInputDaySwitchError
from .daily_input_full_rollback_audit import _package_members
from .daily_input_parent_switch_storage import prepare_parent_switch_storage
from .daily_input_parent_switch_views import prepare_parent_switch_views
from .daily_input_switch_candidate import verify_saved_switch_candidate, _open_native
from .package_probe import WorkbookPackageProbe

VBA_PART="xl/vbaProject.bin"
NS="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
MARKER_SHEET="_DIOMIL_SYNTHETIC_PROVENANCE"
MARKER="DIOMIL_FICTIONAL_OPEN_DAY_V1"


def _require(ok, message):
    if not ok:
        raise DailyInputDaySwitchError(message)


def _protected(name):
    return (name.casefold().endswith((".bin",".vba"))
            or name.startswith(("xl/drawings/","xl/ctrlProps/","xl/activeX/","customUI/")))


def _binding_xml(data, *, workbook):
    root=ET.fromstring(data)
    if workbook:
        sheets=root.find(NS+"sheets")
        _require(sheets is not None,"Missing workbook sheet bindings")
        pr=root.find(NS+"workbookPr")
        return (None if pr is None else pr.get("codeName"),
                ET.tostring(sheets),
                tuple(ET.tostring(e) for e in root if e.tag.rsplit("}",1)[-1] in
                      {"externalReferences","pivotCaches","customWorkbookViews","extLst"}))
    pr=root.find(NS+"sheetPr")
    return (None if pr is None else pr.get("codeName"),
            tuple(ET.tostring(e) for e in root if e.tag.rsplit("}",1)[-1] in
                  {"drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects","controls","extLst"}))


def verify_vba_only_resource_drift(source, witness):
    """No writing; exact membership, relationships and VBA document bindings."""
    old,_=_package_members(source,require_vba=True)
    new,_=_package_members(witness,require_vba=True)
    _require(set(old)==set(new),"Switch changed package membership")
    changed={k for k in old if old[k]!=new[k]}
    _require({k for k in changed if _protected(k)}=={VBA_PART},
             "Not an isolated VBA-project resource delta")
    a,b=WorkbookPackageProbe(source),WorkbookPackageProbe(witness)
    _require(a.sheet_names==b.sheet_names,"Worksheet membership differs")
    sheet_parts=set()
    for name in a.sheet_names:
        ap,bp=a.sheet_part(name),b.sheet_part(name)
        _require(ap==bp,"Worksheet part mapping differs")
        sheet_parts.add(ap)
        _require(_binding_xml(old[ap],workbook=False)==_binding_xml(new[bp],workbook=False),
                 "Worksheet VBA/control binding differs")
    _require(_binding_xml(old["xl/workbook.xml"],workbook=True)==
             _binding_xml(new["xl/workbook.xml"],workbook=True),"Workbook VBA/sheet binding differs")
    # Other package parts, including *all* relationships, content types,
    # controls, drawings and signatures, must be byte-identical.
    allowed=sheet_parts|{VBA_PART,"xl/workbook.xml","xl/styles.xml","xl/sharedStrings.xml","docProps/core.xml"}
    _require(changed<=allowed,"Unexpected nonworksheet package delta")
    return old,new


def _native_vba_inventory(path, *, excel_factory=None):
    """Full component code/type identity, never run macros or print VBA."""
    def read(book):
        project=book.VBProject
        components=project.VBComponents
        inventory=[]
        for i in range(1,int(components.Count)+1):
            item=components.Item(i)
            module=item.CodeModule
            count=int(module.CountOfLines)
            code=str(module.Lines(1,count)) if count else ""
            code=code.replace("\r\n","\n").replace("\r","\n")
            inventory.append((str(item.Name),int(item.Type),sha256(code.encode("utf-8")).hexdigest()))
        _require(len({item[0].casefold() for item in inventory})==len(inventory),
                 "Ambiguous native VBA inventory")
        return tuple(sorted(inventory))
    return _open_native(path,read_only=True,action=read,excel_factory=excel_factory)


def _require_fictional_marker(path):
    wb=load_workbook(path,read_only=True,data_only=False,keep_vba=False)
    try:
        _require(MARKER_SHEET in wb.sheetnames and wb[MARKER_SHEET]["A1"].value==MARKER
                 and wb[MARKER_SHEET]["B1"].value=="NO_CLINICAL_SOURCE","Fresh fictional provenance required")
    finally:
        wb.close()


def _write_reconstructed_package(source_parts,witness_parts,witness,output):
    """Retain every witness member except exact source VBA project binary."""
    with ZipFile(witness) as archive, output.open("xb") as stream:
        with ZipFile(stream,"w") as dest:
            dest.comment=archive.comment
            for info in archive.infolist():
                dest.writestr(info,source_parts[VBA_PART] if info.filename==VBA_PART else witness_parts[info.filename])
    rebuilt,_=_package_members(output,require_vba=True)
    expected=dict(witness_parts)
    expected[VBA_PART]=source_parts[VBA_PART]
    _require(rebuilt==expected,"Reconstructed package differs outside original VBA")


def reconstruct_fictional_switch_candidate(source,witness,output,*,expected_current_date,target_date,
                                            baseline_date,initialize_new_target=False,
                                            old_approvals=(),new_approvals=(),excel_factory=None):
    """Verify preserved native witness and produce separate, strict final copy."""
    raw=tuple(Path(p) for p in (source,witness,output))
    _require(not any(p.is_symlink() for p in raw),"Symbolic link evidence refused")
    source,witness=raw[0].resolve(strict=True),raw[1].resolve(strict=True)
    output=raw[2].resolve()
    _require(len({source,witness,output})==3 and not output.exists()
             and source.parent==witness.parent==output.parent
             and source.parent.name.startswith("DIOMIL_SYNTHETIC_OPEN_DAY_")
             and all(p.name.startswith("fictional-") and p.suffix.casefold()==".xlsm"
                     for p in (source,witness,output)),"Distinct new isolated fictional XLSM required")
    before,observed=file_sha256(source),file_sha256(witness)
    for path in (source,witness):
        _require_fictional_marker(path)
        assert_application_contract(path)
    plan=prepare_parent_switch_storage(source,expected_current_date=expected_current_date,target_date=target_date,
                                       baseline_date=baseline_date,initialize_new_target=initialize_new_target)
    views=prepare_parent_switch_views(plan,old_approvals=old_approvals,new_approvals=new_approvals)
    old,new=verify_vba_only_resource_drift(source,witness)
    inventory=_native_vba_inventory(source,excel_factory=excel_factory)
    _require(bool(inventory) and inventory==_native_vba_inventory(witness,excel_factory=excel_factory),
             "Native VBA component identities/source differ")
    _require(file_sha256(source)==before and file_sha256(witness)==observed,"Evidence changed during inspection")
    _write_reconstructed_package(old,new,witness,output)
    # The strict existing scope gate is NOT bypassed; restored exact VBA
    # bytes must pass it along with all independent native business readers.
    result=verify_saved_switch_candidate(source,output,plan=plan,views=views,source_sha256=before,
                                        excel_factory=excel_factory)
    _require(inventory==_native_vba_inventory(output,excel_factory=excel_factory)
             and file_sha256(output)==result.output_sha256
             and file_sha256(source)==before and file_sha256(witness)==observed,
             "Reconstructed native identity or evidence changed")
    return result
