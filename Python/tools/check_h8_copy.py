"""Private H8 compatibility rehearsal. No VBA execution or production apply."""
from pathlib import Path
import hashlib
import shutil
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from rehab_excel.application_contract import (
    REQUIRED_APP_COMPONENTS, assert_application_contract, _assert_journal_sheet_contract,
    _assert_journal_module_identity, _assert_ledger_module_identity,
)
from rehab_excel.daily_change_ledger_in_place_vba import (
    VBA_CODE, LEDGER_SHEET, ensure_daily_change_ledger_sheet,
)
from rehab_excel.daily_restore_in_session_vba import build_in_session_modern_ledger_vba
from rehab_excel.daily_input_journal import JOURNAL_HEADERS, JOURNAL_SHEET
from rehab_excel.daily_input_journal_vba import install_daily_input_journal, JOURNAL_MODULE_NAME
from tools.export_therapist_history_ui import HEADERS, export_therapist_history_ui
from tools.export_patient_history_ui import HEADERS as PATIENT, export_patient_history_ui
from tools.prepare_daily_input_in_place import prepare_daily_input_payload

REPORT = 'modTherapistHistoryReport'
LEDGER = 'modDailyChangeLedger'
EXPECTED = tuple('PeriodStart PeriodEnd SnapshotVersion Therapist ReportedDays PlannedSlots ActualSlots PlannedSessions ActiveSessions Replacements Released Suspensions PlannedUtilPct ActualUtilPct UniquePatientsPerDay'.split())


def upgrade_report(code):
    # H8 displays the same first 14 fields. Never shift existing column indexes.
    old = 'If UBound(parts) <> 13 Then Err.Raise vbObjectError + 7601'
    split = 'lines = Split(Replace(rawText, vbCr, ""), vbLf)'
    if tuple(HEADERS) != EXPECTED or code.count(old) != 1 or code.count(split) != 1:
        raise ValueError('Unexpected therapist report version')
    check = 'If CStr(lines(0)) <> "' + '" & vbTab & "'.join(EXPECTED) + '" Then Err.Raise vbObjectError + 7602, , "Unexpected report header"'
    return code.replace(old, old.replace('<> 13', '<> 14')).replace(split, split+'\r\n    '+check)


def reports(book, folder):
    for kind, export, headers in [('patient', export_patient_history_ui, PATIENT),
                                  ('therapist', export_therapist_history_ui, EXPECTED)]:
        for mode in ('daily', 'weekly', 'monthly', 'overall'):
            output = folder / f'{kind}_{mode}.tsv'
            opts = {'include_registered_zero': True} if kind == 'patient' else {}
            export(book, output, mode=mode, **opts)
            rows = output.read_text(encoding='utf-8-sig').splitlines()
            if rows[0].split('\t') != list(headers) or any(
                    len(line.split('\t')) != len(headers) for line in rows[1:]):
                raise ValueError('TSV schema mismatch')
            print('H8_TSV_OK', kind, mode, 'EMPTY' if len(rows)==1 else 'DATA')


def source_of(module):
    return str(module.Lines(1, module.CountOfLines))


def journal_document(book, components):
    # Enumerate by index. Names are localized, and a newly inserted sheet can
    # have a blank CodeName until the project has been loaded again.
    docs = set()
    for i in range(1, components.Count + 1):
        component = components.Item(i)
        if int(component.Type) == 100:  # vbext_ct_Document
            docs.add(str(component.Name))
    journal = book.Worksheets.Item(JOURNAL_SHEET)
    code = str(journal.CodeName or '').strip()
    if code:
        if code not in docs:
            print('H8_MISMATCH=JOURNAL_TYPE_OR_NAME')
            raise ValueError('Sheet CodeName does not identify a document')
        print('H8_DOCUMENT=REOPEN_CODENAME')
        return code

    # Only infer identity if every other document is accounted for exactly
    # once, including ThisWorkbook. Never infer from a name prefix or index.
    owners = [str(book.CodeName or '').strip()]
    for i in range(1, book.Sheets.Count + 1):
        sheet = book.Sheets.Item(i)
        if sheet.Name != JOURNAL_SHEET:
            owners.append(str(sheet.CodeName or '').strip())
    unassigned = docs - set(owners)
    if (not all(owners) or len(set(owners)) != book.Sheets.Count
            or not set(owners) <= docs or len(unassigned) != 1):
        print('H8_MISMATCH=JOURNAL_OWNER_AMBIGUOUS')
        raise ValueError('Cannot identify the journal document uniquely')
    print('H8_DOCUMENT=UNIQUE_UNASSIGNED')
    return unassigned.pop()


PSY_HEADERS = ('Ψυχ_Ώρα', 'Ψυχ_Ημέρες', 'Ψυχ_Ψυχολόγος')


def prepare_h8_planner(book, install):
    """Complete only the known H8 layout, without inserting or moving columns."""
    planner = book.Worksheets.Item('PATIENT_PLANNER')
    master = book.Worksheets.Item('MASTER_SCHEDULE')
    target = planner.Range('X1:Z1')
    if (tuple(master.Range('K4:M4').Value2[0]) !=
            ('ΨΥΧΟΛΟΓΟΙ', 'ΑΠΟΓΕΥΜΑΤΙΝΟ ΠΡΟΓΡΑΜΜΑ', 'Κατάσταση')
            or tuple(planner.Range('V1:W1').Value2[0]) != ('Σχόλια 1', 'Σχόλια 2')):
        print('H8_PLANNER=UNKNOWN_LAYOUT')
        raise ValueError('Unexpected H8 headers')
    if tuple(target.Value2[0]) == PSY_HEADERS and target.HasFormula is False:
        print('H8_PLANNER=HEADERS_OK')
        return
    if not install:
        print('H8_PLANNER=READBACK_FAILED')
        raise ValueError('Missing saved psychology headers')
    count = book.Application.WorksheetFunction.CountA
    if (target.MergeCells is not False or count(planner.Range('X:Z'))
            or count(master.Range('K5:K1048576'))
            or any(str(v or '').strip().casefold().startswith('ψυχ_')
                   for v in planner.UsedRange.Rows(1).Value2[0])):
        print('H8_PLANNER=CONFLICT')
        raise ValueError('Cannot safely add H8 psychology headers')
    target.Value2 = (PSY_HEADERS,)
    if tuple(target.Value2[0]) != PSY_HEADERS:
        print('H8_PLANNER=WRITE_FAILED')
        raise ValueError('Psychology header write failed')
    print('H8_PLANNER=HEADERS_ADDED')


def inspect_copy(path, install):
    import win32com.client
    app = win32com.client.DispatchEx('Excel.Application')
    book = None
    try:
        app.AutomationSecurity = 3
        app.EnableEvents = app.DisplayAlerts = app.Visible = False
        book = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=not install)
        project = book.VBProject
        components = project.VBComponents
        names = {str(components.Item(i).Name) for i in range(1, components.Count+1)}
        sheets = tuple(str(book.Sheets(i).Name) for i in range(1, book.Sheets.Count+1))
        report = components.Item(REPORT).CodeModule
        ledger = components.Item(LEDGER).CodeModule
        facts = book.Worksheets(LEDGER_SHEET).UsedRange.Value2
        if install:
            if (book.ReadOnly or set(REQUIRED_APP_COMPONENTS)-names != {JOURNAL_MODULE_NAME}
                    or JOURNAL_SHEET in sheets or len(sheets) != 23
                    or 'DailyChangeLedgerSchemaVersion' in source_of(ledger)):
                raise ValueError('Expected unmodified H8 structure')
            daily = source_of(components.Item('modDailyInputAction').CodeModule)
            if not all(token in daily for token in ('ValidateDailyChangePayload parts',
                                                    'PersistDailyChangePayload parts')):
                raise ValueError('Missing ledger hooks')
            updated = upgrade_report(source_of(report))
            modern = build_in_session_modern_ledger_vba(VBA_CODE)
            prepare_h8_planner(book, True)
            ensure_daily_change_ledger_sheet(book)
            install_daily_input_journal(project)
            sheet = book.Worksheets.Add(After=book.Sheets(book.Sheets.Count))
            sheet.Name = JOURNAL_SHEET
            # Refresh the VBProject inventory before saving the new sheet.
            print('H8_VBA_DELTA_BEFORE_SAVE=', project.VBComponents.Count - len(names), sep='')
            for index, title in enumerate(JOURNAL_HEADERS, 1):
                sheet.Cells(1,index).Value2 = title
            sheet.Visible = 2
            sheet.Protect(DrawingObjects=True, Contents=True, Scenarios=True)
            for module, text in [(report,updated),(ledger,modern)]:
                module.DeleteLines(1, module.CountOfLines)
                module.AddFromString(text)
            _assert_journal_module_identity(project)
            _assert_journal_sheet_contract(book)
            _assert_ledger_module_identity(project)
            print('H8_JOURNAL_INDEX_BEFORE_SAVE=', sheet.Index, sep='')
            book.Save()
        elif 'If UBound(parts) <> 14 Then' not in source_of(report) or 'UniquePatientsPerDay' not in source_of(report):
            raise ValueError('Missing H8 report adaptation')
        if install:
            # This inventory predates the new worksheet. Its document identity
            # is verified in a fresh Excel process after the file has closed.
            return names, sheets, facts, None
        prepare_h8_planner(book, False)
        _assert_journal_sheet_contract(book)
        return names, sheets, facts, journal_document(book, components)
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            app.Quit()


def check_sheet_inventory(original, reopened):
    # The protected journal is addressed by name, never by tab index.
    # Require exactly one insertion and preserve every original tab in order.
    count = reopened.count(JOURNAL_SHEET)
    position = reopened.index(JOURNAL_SHEET) + 1 if count == 1 else 0
    retained = tuple(name for name in reopened if name != JOURNAL_SHEET)
    print(f'H8_SHEET_COUNTS BEFORE={len(original)} AFTER={len(reopened)} '
          f'JOURNALS={count} POSITION={position}')
    if JOURNAL_SHEET in original or count != 1:
        print('H8_SHEET_MISMATCH=JOURNAL_COUNT')
        return False
    if retained != original:
        reason = 'ORDER' if sorted(retained) == sorted(original) else 'INVENTORY'
        first = next((i for i, pair in enumerate(zip(original, retained), 1)
                      if pair[0] != pair[1]), min(len(original), len(retained)) + 1)
        print(f'H8_SHEET_MISMATCH={reason} FIRST_INDEX={first}')
        return False
    return True


def verify_reopen(before, after):
    names, sheets, facts, _ = before
    current, order, ledger, code = after
    expected = names | {JOURNAL_MODULE_NAME, code}
    # Excel creates a document module for the new sheet, in addition to
    # the standard journal module. CodeName is localized and workbook-specific.
    checks = {
        'JOURNAL_CODENAME': bool(code) and len(expected) == len(names) + 2,
        'COMPONENTS': current == expected,
        'SHEETS': check_sheet_inventory(sheets, order),
        'LEDGER': ledger == facts,
    }
    for key, passed in checks.items():
        print(f"H8_{key}={'PASS' if passed else 'FAIL'}")
    if not all(checks.values()):
        raise ValueError('Reopen integrity check failed')


def check(source):
    if source.suffix.lower() != '.xlsm' or not source.is_file():
        raise ValueError('Select an H8 xlsm copy')
    digest = hashlib.sha256(source.read_bytes()).digest()
    try:
        with tempfile.TemporaryDirectory(prefix='DIOMIL_H8_') as temp:
            folder = Path(temp)
            book = folder / source.name
            shutil.copyfile(source,book)
            if hashlib.sha256(book.read_bytes()).digest() != digest:
                raise RuntimeError('Copy mismatch')
            print('H8_STAGE=INSTALL_COPY')
            before = inspect_copy(book, True)
            print('H8_STAGE=REOPEN')
            verify_reopen(before, inspect_copy(book, False))
            print('H8_STAGE=CONTRACT')
            assert_application_contract(book)
            print('H8_CONTRACT=PASS')
            reports(book,folder)
            print('H8_STAGE=DAILY_PREPARE')
            prepare_daily_input_payload(book, folder/'candidate.tsv')
            print('H8_DAILY_PREPARE=PASS APPLY=NO')
    finally:
        if hashlib.sha256(source.read_bytes()).digest() != digest:
            raise RuntimeError('Source changed')
        print('H8_SOURCE_UNCHANGED=YES')


if __name__ == '__main__':
    from tkinter import Tk, filedialog
    root = Tk()
    root.withdraw()
    name = filedialog.askopenfilename(title='DIOMIL H8', filetypes=[('Excel H8', '*.xlsm')])
    root.destroy()
    if name:
        try:
            check(Path(name))
        except Exception as exc:
            import traceback
            frame = traceback.extract_tb(exc.__traceback__)[-1]
            print('H8_STOP', type(exc).__name__, Path(frame.filename).name, frame.lineno)
            sys.exit(1)
        print('H8_REHEARSAL=PASS')
