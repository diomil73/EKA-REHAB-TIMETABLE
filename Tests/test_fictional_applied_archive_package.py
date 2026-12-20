"""Exact fixture-only archive package reconstruction, no native Excel."""
import pytest
from tools.fictional_applied_archive_package import exact_literal_package,SHARED
from rehab_excel.daily_input_day_switch import DailyInputDaySwitchError

ARCHIVE="xl/worksheets/sheet1.xml"
OTHER="xl/worksheets/sheet2.xml"
NAMESPACE="http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def sheet(cells):
    return f'<worksheet xmlns="{NAMESPACE}"><sheetData><row r="2">{cells}</row></sheetData></worksheet>'.encode()


def package():
    return {
        ARCHIVE:sheet('<c r="D2" s="1" t="s"><v>0</v></c><c r="E2" s="1" t="s"><v>1</v></c>'),
        OTHER:sheet('<c r="A2" t="s"><v>2</v></c>'),
        SHARED:f'<sst xmlns="{NAMESPACE}" count="3" uniqueCount="3"><si><t>old-digest</t></si><si><t>old-payload</t></si><si><t>unchanged</t></si></sst>'.encode(),
        "xl/vbaProject.bin":b"original-vba","xl/styles.xml":b"original-styles",
    }


def test_unique_shared_archive_literals_only():
    old=package()
    before=dict(old)
    changed=exact_literal_package(old,sheet_parts={ARCHIVE,OTHER},archive_part=ARCHIVE,
        changes={"D2":("old-digest","new-digest"),"E2":("old-payload","new-payload")})
    assert changed=={**old,SHARED:old[SHARED].replace(b"old-digest",b"new-digest").replace(b"old-payload",b"new-payload")}
    assert old==before


def test_reject_shared_archive_text_used_elsewhere():
    old=package()
    old[OTHER]=sheet('<c r="A2" t="s"><v>0</v></c>')
    with pytest.raises(DailyInputDaySwitchError):
        exact_literal_package(old,sheet_parts={ARCHIVE,OTHER},archive_part=ARCHIVE,
            changes={"D2":("old-digest","new-digest")})


def test_inline_archive_literals_only():
    old=package()
    old[ARCHIVE]=sheet('<c r="A2" s="1"/><c r="D2" s="1" t="inlineStr"><is><t>old-digest</t></is></c>'
        '<c r="E2" s="1" t="inlineStr"><is><t>old-payload</t></is></c>')
    changed=exact_literal_package(old,sheet_parts={ARCHIVE,OTHER},archive_part=ARCHIVE,
        changes={"D2":("old-digest","new-digest"),"E2":("old-payload","new-payload")})
    assert changed=={**old,ARCHIVE:old[ARCHIVE].replace(b"old-digest",b"new-digest").replace(b"old-payload",b"new-payload")}


def test_missing_wrong_prior_or_formula_escapes_stop():
    for changes in ({"D2":("wrong","new")},{"F2":("old","new")},{"D3":("old-digest","new")},
                    {"D2":("old-digest","<malformed")},{"D2":("old-digest","x"*32768)}):
        with pytest.raises(DailyInputDaySwitchError):
            exact_literal_package(package(),sheet_parts={ARCHIVE,OTHER},archive_part=ARCHIVE,changes=changes)
    old=package()
    old[ARCHIVE]=sheet('<c r="D2" t="s"><f>1</f><v>0</v></c>')
    with pytest.raises(DailyInputDaySwitchError):
        exact_literal_package(old,sheet_parts={ARCHIVE,OTHER},archive_part=ARCHIVE,
            changes={"D2":("old-digest","new")})


def test_real_inline_archive_workbook_reopens_exact(tmp_path):
    from zipfile import ZipFile
    from openpyxl import Workbook,load_workbook
    book=Workbook()
    book.active["D2"]="old-digest"
    book.active["E2"]="old-payload"
    other=book.create_sheet("OTHER")
    other["A2"]="=1+2"
    source=tmp_path/"source.xlsx"
    book.save(source)
    book.close()
    with ZipFile(source) as archive:
        old={n:archive.read(n) for n in archive.namelist()}
    changed=exact_literal_package(old,sheet_parts={ARCHIVE,OTHER},archive_part=ARCHIVE,
        changes={"D2":("old-digest","new-digest"),"E2":("old-payload","new-payload")})
    assert {n for n in old if old[n]!=changed[n]}=={ARCHIVE}
    output=tmp_path/"out.xlsx"
    with ZipFile(output,"w") as archive:
        for name,value in changed.items():
            archive.writestr(name,value)
    reopened=load_workbook(output,read_only=True,data_only=False)
    try:
        assert reopened.active["D2"].value=="new-digest"
        assert reopened.active["E2"].value=="new-payload"
        assert reopened["OTHER"]["A2"].value=="=1+2"
    finally:
        reopened.close()


def test_exact_archive_noop_and_changed_date_scope():
    from dataclasses import replace
    from datetime import date
    from tools.fictional_applied_archive_package import exact_archive_changes
    from rehab_excel.daily_input_applied_archive import AppliedArchiveUpdate
    from rehab_excel.daily_input_day_switch import DailyInputDayDraft

    today, tomorrow = date(2026, 11, 23), date(2026, 11, 24)
    day = DailyInputDayDraft(today, ((None,) * 6,), ((None,) * 5,))
    other = day.empty_for(tomorrow)
    updated = replace(day, therapist_rows=(("DEMO", None, None, None, None, None),))
    updated_other = replace(updated, service_date=tomorrow)
    assert exact_archive_changes(AppliedArchiveUpdate((day, other), (day, other)), today) == {}
    changes = exact_archive_changes(AppliedArchiveUpdate((day, other), (updated, other)), today)
    assert set(changes) == {"D2", "E2"}
    for update in (
        AppliedArchiveUpdate((other,), (other,)),
        AppliedArchiveUpdate((), ()),
        AppliedArchiveUpdate((day, other), (day, updated_other)),
        AppliedArchiveUpdate((day, other), (day,)),
    ):
        with pytest.raises(DailyInputDaySwitchError):
            exact_archive_changes(update, today)


def test_empty_literal_delta_preserves_entire_package():
    old = package()
    assert exact_literal_package(old, sheet_parts={ARCHIVE, OTHER},
        archive_part=ARCHIVE, changes={}) == old
