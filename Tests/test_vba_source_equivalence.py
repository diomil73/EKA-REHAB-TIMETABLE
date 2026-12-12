"""Safety regression: only VBA case changes outside string literals are tolerated."""
from rehab_excel.vba_source_equivalence import equivalent_vba_readback


def test_com_identifier_case_normalization_is_safe():
    source = 'Option Explicit\nPublic Sub RestoreDailyChange()\nCall ValidateDailyChangePayload(parts)\nEnd Sub'
    actual = 'Option Explicit\nPublic Sub restoredailychange()\nCall validatedailychangepayload(parts)\nEnd Sub'
    assert equivalent_vba_readback(source, actual)


def test_literal_case_change_is_never_equivalent():
    expected = 'MsgBox "ACTIVE"\nCall CheckStatus'
    actual = 'MsgBox "active"\nCall checkstatus'
    assert not equivalent_vba_readback(expected, actual)


def test_literal_escaped_quotes_are_protected():
    expected = 'MsgBox "Mr. ""A"" checked ACTIVE"'
    actual = 'msgbox "Mr. ""a"" checked ACTIVE"'
    assert not equivalent_vba_readback(expected, actual)
    assert equivalent_vba_readback(expected, 'msgbox "Mr. ""A"" checked ACTIVE"')


def test_code_lexical_changes_are_never_equivalent():
    expected = 'If Not DailyInputJournalApplyEnabled() Then Exit Sub'
    assert not equivalent_vba_readback(expected, 'If DailyInputJournalApplyEnabled() Then Exit Sub')
    assert not equivalent_vba_readback(expected, 'If Not DailyInputJournalApplyEnabled() Then Exit Function')
    assert not equivalent_vba_readback(expected, 'If Not DailyInputJournalApplyEnabled( ) Then Exit Sub')


def test_unicode_characters_and_line_count_protected():
    expected = 'MsgBox "Ασθενής"\nEnd Sub'
    assert not equivalent_vba_readback(expected, 'msgbox "ασθενής"\nEnd Sub')
    assert not equivalent_vba_readback(expected, 'msgbox "Ασθενής"\nEnd Sub\nCall Extra')


def test_comments_and_windows_line_endings_only_may_recase():
    assert equivalent_vba_readback(
        "Option Explicit\r\n' PRIVATE DECLARATION\r\nCall Run()\r\n",
        "option explicit\n' private declaration\ncall run()\n",
    )


def test_literal_apostrophes_do_not_break_comment_parsing():
    a = 'MsgBox "Patient\'s status is ACTIVE" \' note'
    b = 'msgbox "Patient\'s status is active" \' NOTE'
    assert not equivalent_vba_readback(a, b)
    assert equivalent_vba_readback(a, 'msgbox "Patient\'s status is ACTIVE" \' NOTE')


def test_malformed_string_never_matches_modified_source():
    assert not equivalent_vba_readback('MsgBox "unterminated', 'msgbox "unterminated')
