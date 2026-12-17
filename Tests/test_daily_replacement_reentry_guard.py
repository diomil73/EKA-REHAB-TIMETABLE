"""Guard the replacement-review reentry boundary; no Excel required."""
from rehab_excel.global_replacement_action_vba import GLOBAL_REPLACEMENT_MODULE_CODE
from rehab_excel.daily_input_journal_vba import JOURNAL_MODULE_CODE


def test_guided_review_does_not_invoke_another_daily_apply():
    source = GLOBAL_REPLACEMENT_MODULE_CODE
    review = source.split('If mode = "review_required" Then', 1)[1]
    review = review.split('ReviewUnavailable:', 1)[0]
    assert 'Application.Run "ShowDoubleBookingReview"' in review
    assert 'Application.Run "ApplyDailyInputPreview"' not in review
    assert 'ResolveDailyReplacementsInPlace = True' in review
    # The only success assignment must remain after the review's GoTo CleanUp.
    assert review.index('GoTo CleanUp') < review.rindex('ResolveDailyReplacementsInPlace = True')
    assert 'η ημερήσια συναλλαγή παραμένει εκκρεμής' in review


def test_journal_apply_gate_remains_closed():
    assert 'DailyInputJournalApplyEnabled = False' in JOURNAL_MODULE_CODE
