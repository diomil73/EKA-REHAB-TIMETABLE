"""Focused, COM-free contract for the disposable psychology schema header layout.

This does not prove native Excel formatting or final visual acceptance.
"""
from types import SimpleNamespace

from tools import preview_psychology_schema as preview


class _Cell:
    def __init__(self, value=None):
        self.Value = value


class _Sheet:
    def __init__(self, headers):
        self._headers = dict(headers)
        self._cells = {}

    def Cells(self, row, col):
        return self._cells.setdefault((row, col), _Cell())


class _Workbook:
    def __init__(self, planner, settings):
        self._worksheets = {
            "PATIENT_PLANNER": planner,
            "SETTINGS": settings,
        }
        self.Application = SimpleNamespace(CutCopyMode=None)

    def Worksheets(self, name):
        return self._worksheets[name]


def test_new_psychology_columns_share_header_style_source(monkeypatch):
    planner = _Sheet({
        "ΕΦΑ_Ώρα": 18,
        "ΕΦΑ_Ημέρες": 19,
        "ΦΘ_Θεραπευτής": 5,
    })
    settings = _Sheet({"THERAPISTS_FTH": 1})
    workbook = _Workbook(planner, settings)
    copies = []

    monkeypatch.setattr(preview, "_header_map", lambda ws: ws._headers)
    monkeypatch.setattr(
        preview,
        "_last_header_column",
        lambda ws: 23 if ws is planner else 8,
    )
    monkeypatch.setattr(
        preview, "_copy_header_style_and_width",
        lambda ws, source, target: copies.append((ws, source, target)),
    )

    cols, settings_col = preview._apply_schema(workbook)

    assert cols == (24, 25, 26)
    assert settings_col == 9
    assert [planner.Cells(1, col).Value for col in cols] == list(preview.PLANNER_HEADERS)
    assert settings.Cells(1, 9).Value == "PSYCHOLOGISTS"
    assert copies[:3] == [
        (planner, 18, 24),
        (planner, 19, 25),
        (planner, 18, 26),
    ]
    assert (planner, 5, 26) not in copies
    assert copies[3:] == [(settings, 1, 9)]
    assert workbook.Application.CutCopyMode is False


def test_existing_complete_psychology_schema_does_not_reformat_headers(monkeypatch):
    planner = _Sheet({
        "Ψυχ_Ώρα": 24,
        "Ψυχ_Ημέρες": 25,
        "Ψυχ_Ψυχολόγος": 26,
    })
    settings = _Sheet({"PSYCHOLOGISTS": 9})
    workbook = _Workbook(planner, settings)
    copies = []

    monkeypatch.setattr(preview, "_header_map", lambda ws: ws._headers)
    monkeypatch.setattr(
        preview, "_copy_header_style_and_width", lambda *args: copies.append(args)
    )

    assert preview._apply_schema(workbook) == ((24, 25, 26), 9)
    assert copies == []
