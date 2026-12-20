"""Pure fixture-package scope and resource tests; no real workbook or macros."""
import pytest
from tools.fictional_applied_replacement_package import final_package_map, verify_row_position_only
from rehab_excel.daily_input_day_switch import DailyInputDaySwitchError


class Probe:
    sheet_names = ("THERAPIST_DAILY",)
    def __init__(self, value):
        self.value = value
    def sheet_part(self, sheet):
        return "xl/worksheets/sheet1.xml"
    def formula_cells(self, sheet):
        return {"A1": "1+2"}
    def typed_cell_values(self, sheet):
        return {"A1": 3, "B2": self.value}


def parts():
    return {
        "xl/workbook.xml": b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><workbookPr/><sheets/></workbook>',
        "xl/worksheets/sheet1.xml": b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr/></worksheet>',
        "xl/vbaProject.bin": b"original",
        "xl/_rels/workbook.xml.rels": b"original relationships",
    }


def test_exact_applied_scope_restores_original_vba():
    old = parts()
    new = {**old, "xl/vbaProject.bin": b"native", "xl/sharedStrings.xml": b"new"}
    # Adding package members is not permitted.
    with pytest.raises(DailyInputDaySwitchError):
        final_package_map(old, new, old_probe=Probe("old"), new_probe=Probe("new"),
                          approved_cells={"THERAPIST_DAILY": {"B2"}})
    old["xl/sharedStrings.xml"] = b"old"
    expected = final_package_map(old, new, old_probe=Probe("old"), new_probe=Probe("new"),
                                 approved_cells={"THERAPIST_DAILY": {"B2"}})
    assert expected == {**new, "xl/vbaProject.bin": old["xl/vbaProject.bin"]}
    for mutation in ({}, {"THERAPIST_DAILY": {"C2"}}):
        with pytest.raises(DailyInputDaySwitchError):
            final_package_map(old, new, old_probe=Probe("old"), new_probe=Probe("new"),
                              approved_cells=mutation)
    with pytest.raises(DailyInputDaySwitchError):
        final_package_map(old, {**new, "xl/_rels/workbook.xml.rels": b"changed"},
                          old_probe=Probe("old"), new_probe=Probe("new"),
                          approved_cells={"THERAPIST_DAILY": {"B2"}})


def drawing(row, col=1):
    return (f'<x:wsDr xmlns:x="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
            f'<x:twoCellAnchor><x:from><x:col>{col}</x:col><x:row>{row}</x:row></x:from>'
            '<x:to><x:col>2</x:col><x:row>5</x:row></x:to></x:twoCellAnchor>'
            '<x:twoCellAnchor><x:from><x:row>8</x:row></x:from>'
            '<x:to><x:row>9</x:row></x:to></x:twoCellAnchor></x:wsDr>').encode()


def test_only_known_anchor_row_coordinate_drift():
    verify_row_position_only(drawing(1), drawing(2))
    with pytest.raises(DailyInputDaySwitchError):
        verify_row_position_only(drawing(1), drawing(2, col=3))
