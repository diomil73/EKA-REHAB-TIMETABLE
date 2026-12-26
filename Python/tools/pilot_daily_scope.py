"""Calendar limits for new fictional daily edits. Never filter historical replay."""
from datetime import date


def check_daily_edit(today, target):
    if type(today) is not date or type(target) is not date:
        raise ValueError("Χρειάζεται ημερομηνία αναφοράς και ημέρα θεραπείας.")
    if (target - today).days not in (0, 1) or target.weekday() >= 5:
        raise ValueError("Αλλαγές μόνο για σήμερα ή αύριο και μόνο σε ημέρα θεραπείας.")


def check_pilot_request(rows, request, dates, navigation):
    """Use the verified fictional clock, not the date selected for viewing."""
    if request in navigation or request in ("REFRESH", "ASOF24"):
        return
    if not rows:
        raise ValueError("Επιλέξτε πρώτα ημέρα.")
    today = dates[1] if any(row[1] == "ASOF24" for row in rows) else dates[0]
    check_daily_edit(today, date.fromisoformat(rows[-1][0]))
