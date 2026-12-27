"""One fictional service date from the same event stream as the R05D PT grid."""
from dataclasses import replace
from datetime import datetime
from tools import pilot_day_cover as cover
from tools import pilot_multidisciplinary_day as public
from tools.pilot_daily_scope import check_pilot_request
from tools.pilot_patient_effects import planned, LABELS

day, interval, require = cover.day, cover.interval, cover.require


def project(path, facts, rows, request=None, *, clinics=None):
    """History is already validated. Check only a new command against the pilot clock."""
    rows = tuple(rows)
    if request is not None:
        check_pilot_request(rows, request, day.DATES, day.ACTIONS)
    from tools.pilot_registry_day import resolve
    source_people = facts[0]
    facts, rows, request = resolve(facts, rows, request)
    grid = cover.project(path, facts, rows, request)
    events = rows if request is None else rows + ((None, request, None, None),)
    clean = cover.plain(events)
    idx, _, pending, _ = interval.replay(facts, clean)
    index, week, effects, _ = cover.patient.replay(
        facts, interval.base.stripped(interval.normalized(clean)))
    require(index == idx == grid.index, "Different service dates")
    date = day.DATES[idx]
    active = {sid: a for sid, a in cover.replay(facts, events)[0].items()
              if a.replacement_date == date}
    waiting = {s.session_id for s in pending}
    require(active.keys() <= waiting and grid.route_labels == len(active)
            and grid.pending_count == len(waiting) - len(active), "Inconsistent cover state")
    # Include every specialty, even when the PT grid for this date is empty.
    slots = planned(week[idx][0], date)
    # Admissions effective on Tuesday must not change Monday's census.
    people = source_people if idx == 0 else facts[0]
    registry = {p.patient_id: p for p in people}
    require(len(registry) == len(people), "Duplicate patient ID")
    status = {pid: p.status for pid, p in registry.items()}
    hidden, effective = set(), []
    for s in slots:
        sid = s.session_id
        if sid in effects:
            effect = effects[sid]
            if effect.scope == "FULL_DAY":
                status[s.patient_id] = LABELS[effect.operation]
            hidden.add(sid)
        elif sid in active:
            a = active[sid]
            require(a.patient_id == s.patient_id and a.target_session_id == sid
                    and a.original_therapist_id == s.therapist_id, "Cover identity mismatch")
            duration = datetime.combine(date, s.end) - datetime.combine(date, s.start)
            s = replace(s, therapist_id=a.replacement_therapist_id, start=a.replacement_time,
                        end=(datetime.combine(date, a.replacement_time) + duration).time())
        elif sid in waiting:
            hidden.add(sid)
        effective.append(s)
    require(waiting <= {s.session_id for s in slots}, "Pending session absent from schedule")
    visible = [s for s in effective if s.session_id not in hidden]
    require(not public.conflicting_session_pairs(visible), "Overlapping patient appointments")
    roster = {pid: ((clinics or {}).get(pid, ""), p.room, p.display_name, status[pid])
              for pid, p in registry.items()}
    master = public.master_rows(effective, date, hidden, roster=roster,
                                role=public.AccessRole.OBSERVER, registry=registry)
    if grid.large_demo:
        # Keep visible history separate from active treatment and conflict lists.
        by_patient = dict(zip(roster, master, strict=True))
        for slot in effective:
            effect = effects.get(slot.session_id)
            if slot.session_id in hidden:
                medical_window = bool(effect and effect.operation == "MEDICAL"
                                      and effect.scope == "TIME_WINDOW")
                marks = by_patient[slot.patient_id].setdefault("deferred", {})
                marks.setdefault(public.column(slot), []).append(
                    dict(time=slot.start.strftime("%H:%M"), therapist=slot.therapist_id,
                         medical_window=medical_window, session_id=slot.session_id,
                         patient_id=slot.patient_id, service_date=date.isoformat(),
                         treatment=slot.treatment, scope=effect.scope if effect else "SESSION",
                         reason_code=effect.operation if effect else "PENDING_COVER"))
        if getattr(facts[2], "working", False):
            for slot in effective:
                sid = slot.session_id
                reason = effects[sid].operation if sid in effects else "PENDING_COVER" if sid in waiting else ""
                by_patient[slot.patient_id].setdefault("work_sessions", []).append(dict(
                    sid=sid, patient=slot.patient_id, treatment=slot.treatment, clock=slot.start.strftime("%H:%M"),
                    provider=slot.therapist_id or "", covered=sid in active, reason=reason))
        for row in master:
            row["legacy_status"] = row["status"]
            row["status"] = treatment_status(row)
    return grid, master


def treatment_status(row):
    """Report treatment exceptions without inferring attendance from admission."""
    reasons = {**LABELS, "TRANSFER": "Διακομιδή",
               "PENDING_COVER": "Εκκρεμεί αναπλήρωση"}
    groups = {}
    for kind, marks in row.get("deferred", {}).items():
        for mark in marks:
            reason = reasons[mark["reason_code"]]
            if mark["scope"] == "FULL_DAY":
                return reason + " — Όλη η ημέρα"
            groups.setdefault(reason, []).append(f'{kind} {mark["time"]}')
    if groups:
        return "\n".join(", ".join(slots) + " — " + reason
                         for reason, slots in groups.items())
    return "Στο πρόγραμμα" if any(row["treatments"].values()) else "Χωρίς θεραπείες"


def missed_sessions(master):
    """One reason per explicitly missed session in this projection, not per event."""
    return {mark["session_id"]: (mark["patient_id"], mark["service_date"],
                                 mark["treatment"], mark["reason_code"])
            for row in master for marks in row.get("deferred", {}).values()
            for mark in marks if mark["reason_code"] != "PENDING_COVER"}


def treatment_display(row, kind):
    """Return display text and the spans of deferred sessions in Excel UTF-16 units."""
    items = [(v, False) for v in row["treatments"][kind]]
    items.extend((v, True) for v in row.get("deferred", {}).get(kind, ()))
    lines, spans = [], []
    offset = 1
    for value, deferred in sorted(items, key=lambda pair: pair[0]["time"]):
        label = value["time"] + ("\n" + value["therapist"] if value["therapist"] else "")
        lines.append(label)
        length = len(label.encode("utf-16-le")) // 2
        if deferred:
            spans.append((offset, length))
        offset += length + 1
    return "\n".join(lines), spans


def matrices(grid, master):
    """Two rectangular Excel ranges. Only the working sheet carries operational cues."""
    heading = ("Θάλαμος", "Ασθενής", *public.COLUMNS, "Κατάσταση")
    output = [heading]
    for row in master:
        cells = []
        for kind in public.COLUMNS:
            cells.append(treatment_display(row, kind)[0])
        output.append((row["room"] or "", row["patient"], *cells, row["status"] or ""))
    daily = [[""] * 11 for _ in range(18)]
    entries = {c.cell: c.value or "" for c in grid.cells}
    for block in (0, 1):
        offset = 10 * block
        daily[offset] = ["Ώρα", *grid.headers[9*block:9*block+9], "Εκκρεμή"]
        for pos, clock in enumerate(day.THERAPIST_DAILY_TIMES, 1):
            values = [entries[col + str(offset+pos+1)] for col in "BCDEFGHIJ"]
            pending = [v.split(" · ", 1)[1] for v in values if v.startswith("ΕΚΚΡΕΜΕΙ · ")]
            daily[offset+pos] = [clock.strftime("%H:%M"), *values, "\n".join(pending)]
    daily[8][0] = grid.date
    daily[8][1] = f"Εκκρεμή {grid.pending_count}"
    daily[8][2] = f"Αναπληρώσεις {grid.route_labels}"
    if grid.large_demo:
        from tools.pilot_large_day import COMMANDS
        for address, (label, _) in COMMANDS.items():
            daily[int(address[1:])-1][ord(address[0])-65] = label
    if getattr(grid, "working", False):
        daily[8][3:6] = ("Προηγούμενη", "Σήμερα", "Επόμενη")
        daily[9][9:11] = ("Αντίγραφο", "Ιστορικό")
    return tuple(output), tuple(map(tuple, daily))
