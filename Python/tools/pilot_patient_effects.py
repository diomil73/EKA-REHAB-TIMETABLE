"""Reversible fictional day overlay, independent of provider-owned session visibility."""
from dataclasses import dataclass, asdict
from datetime import datetime, time, timedelta
from rehab_core.base_schedule import pattern_applies_on_date
from rehab_core.patient_schedule import _duration_minutes
from rehab_core.programme_scope_policy import (
    Absence, AbsenceReason as Reason, AbsenceScope as Scope, Programme, PlannedSession, affected_session_ids)
from rehab_core.models import SessionCancellationKind as Kind

LABELS = {"TRANSFER":"Διακομισμένος", "LEAVE":"Προσωρινό εξιτήριο", "MEDICAL":"Ιατρική αναβολή",
          "DEPT":"Αναβολή τμήματος", "NOSHOW":"Δεν προσήλθε", "RESTORE":"Επαναφορά"}
FULL = {"TRANSFER":Reason.TRANSFER, "LEAVE":Reason.TEMPORARY_DISCHARGE, "MEDICAL":Reason.MEDICAL}
KINDS = {"DEPT":Kind.DEPARTMENT_POSTPONED, "NOSHOW":Kind.PATIENT_NO_SHOW}


def planned(entries, date):
    result = []
    for e in entries:
        if not pattern_applies_on_date(e.day_pattern, date):
            continue
        end = datetime.combine(date, e.start_time) + timedelta(minutes=_duration_minutes(e.treatment))
        result.append(PlannedSession(e.base_entry_id+"@"+date.isoformat(), e.patient_id, date,
            Programme.MORNING, e.treatment, e.start_time, end.time(), e.therapist_id))
    return tuple(result)


@dataclass(frozen=True)
class Effect:
    event: int
    operation: str
    reason: str
    scope: str
    selector: str
    sessions: tuple

    def records(self):
        for s in self.sessions:
            yield dict(event=self.event, operation=self.operation, reason=self.reason,
                       scope=self.scope, selector=self.selector, **asdict(s))


def decide(schedule, anchor, command, selector, current, event):
    rows = tuple(s for s in schedule if s.patient_id == anchor.patient_id and s.day == anchor.day)
    if command not in LABELS or anchor not in rows or len(set(s.session_id for s in rows)) != len(rows):
        raise ValueError("Invalid patient action or duplicate session")
    if command == "RESTORE":
        matches = {effect.event:effect for effect in current.values()
                   if effect.sessions[0].patient_id == anchor.patient_id and effect.sessions[0].day == anchor.day
                   and (selector == "LAST" or any(s.session_id == anchor.session_id for s in effect.sessions))}
        if not matches or selector not in ("LAST", "HERE"):
            raise ValueError("Δεν υπάρχει αντίστοιχη αλλαγή.")
        old = matches[max(matches)]
        for s in old.sessions:
            del current[s.session_id]
        return Effect(event, "RESTORE", old.reason, old.scope, old.selector, old.sessions)
    if selector == "DAY" and command in FULL:
        rule = Absence(anchor.patient_id, anchor.day, FULL[command], Scope.FULL_DAY)
        targets = affected_session_ids(rows, rule)
        scope = rule.scope.value
    elif command == "MEDICAL" and "-" in selector:
        start, end = selector.split("-")
        rule = Absence(anchor.patient_id, anchor.day, Reason.MEDICAL, Scope.TIME_WINDOW,
                       start=time.fromisoformat(start), end=time.fromisoformat(end))
        targets = affected_session_ids(rows, rule)
        scope = rule.scope.value
    elif command in ("MEDICAL", "DEPT", "NOSHOW"):
        if selector == "HERE":
            selected = [anchor]
        elif selector in ("PT", "ROBOT", "BOTH") and command == "DEPT":
            kinds = {"PT":["ΦΘ"], "ROBOT":["Ρομποτικό"], "BOTH":["ΦΘ","Ρομποτικό"]}[selector]
            selected = [s for s in rows if s.programme == Programme.MORNING and s.treatment in kinds]
            if sorted(s.treatment for s in selected) != sorted(kinds):
                raise ValueError("Λείπει θεραπεία ή υπάρχουν πολλαπλές συνεδρίες. Επιλέξτε συγκεκριμένη ώρα.")
        else:
            selected = [s for s in rows if s.programme == anchor.programme and s.start.strftime("%H:%M") == selector]
            if len(selected) != 1:
                raise ValueError("Χρειάζεται μία συγκεκριμένη συνεδρία.")
        reason = Reason.MEDICAL if command == "MEDICAL" else Reason.SESSION_DEFERRAL
        targets = tuple(affected_session_ids(rows, Absence(s.patient_id, s.day, reason, Scope.SESSION,
                        programme=s.programme, session_id=s.session_id))[0] for s in selected)
        scope = "SESSION" if len(targets) == 1 else "SESSIONS"
    else:
        raise ValueError("Μη έγκυρη αιτία ή διάρκεια.")
    if not targets or any(sid in current for sid in targets):
        raise ValueError("Δεν βρέθηκε συνεδρία ή υπάρχει ήδη αλλαγή. Ελέγξτε την ημέρα.")
    effect = Effect(event, command, KINDS[command].value if command in KINDS else FULL[command].value,
                    scope, selector, tuple(s for s in rows if s.session_id in targets))
    current.update(dict.fromkeys(targets, effect))
    return effect
