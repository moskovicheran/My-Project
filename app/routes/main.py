import io
from datetime import date
from flask import Blueprint, render_template, redirect, url_for, flash, request, jsonify, send_file
from flask_login import login_required, current_user
from sqlalchemy import func, and_
from app.models import db, Transaction

main_bp = Blueprint('main', __name__)

INCOME_CATEGORIES = ['משכורת', 'פרילנס', 'השקעות', 'מתנה', 'אחר']

# Agents whose dashboard should hide the "רייק אישי" total and the
# percentage badge next to "הרייק שלי" — they only see their own earning.
# Same set also controls Excel exports: Rake column is replaced with
# "הרייק שלי (X%)" and net/percentage helper columns/rows are stripped.
AGENTS_HIDE_PERSONAL_BREAKDOWN = {'9319-6677', '7622-3272', '2348-7516'}  # Shlomi (sarbuvx), BlindersT, shiraz44

# TEMPORARY TRIAL — "send the report on WhatsApp" buttons beside the XLS
# buttons on the agent dashboard and on /admin/agent-view. Shown through
# this date INCLUSIVE; from the day after they stop rendering on their own
# and both pages return to their previous look. UI only — no new route, no
# writes, no schema. Extend the date to keep the trial running; to make it
# permanent delete this constant, the wa_share_trial arguments, the
# {% if wa_share_trial %} guards and app/templates/_wa_share.html.
WA_SHARE_TRIAL_LAST_DAY = date(2026, 12, 16)


def _wa_share_trial_active():
    """True while the temporary WhatsApp-share buttons should render."""
    return date.today() <= WA_SHARE_TRIAL_LAST_DAY


# Subset of the above who should still see the "(X%)" badge next to "הרייק שלי"
# on their dashboard card — the gross "רייק אישי" stays hidden, but they know
# which percentage their net earning represents.
AGENTS_SHOW_NET_PCT = {'2348-7516'}  # shiraz44


def _hide_breakdown_pct(sa_id):
    """Return the agent's own rakeback % when their Excel exports should
    show only that earning (no total Rake, no 'נטו סוכן' footer rows).
    Otherwise return None and callers leave the sheets untouched."""
    if sa_id not in AGENTS_HIDE_PERSONAL_BREAKDOWN:
        return None
    from app.models import RakeConfig
    rc = RakeConfig.query.filter(
        RakeConfig.entity_type.in_(['sub_agent', 'agent']),
        RakeConfig.entity_id == sa_id).first()
    return rc.rake_percent if rc else None


def _apply_hide_breakdown(sheets, pct):
    """Transform Excel sheets for agents who should only see their own
    rakeback percentage.

    - 'Rake' and 'רייק אישי' columns → 'הרייק שלי (X%)' with value * pct/100
    - drops helper columns: 'נטו לבעל המועדון', 'נשאר אצלי', 'אחוז בעל המועדון %',
      'אחוז רייק %', 'רייק מועדונים (נטו)'
    - drops footer rows whose first value starts with 'נטו סוכן'
    """
    if pct is None:
        return sheets
    new_col = f'הרייק שלי ({pct}%)'
    factor = pct / 100.0
    HIDE_COLS = {'נטו לבעל המועדון', 'נשאר אצלי', 'אחוז בעל המועדון %', 'מועדון מקבל %',
                 'אחוז רייק %', 'רייק מועדונים (נטו)'}
    out = {}
    for sheet_name, rows in sheets.items():
        new_rows = []
        for row in rows:
            first_val = str(next(iter(row.values()), '') or '')
            if first_val.startswith('נטו סוכן'):
                continue
            new_row = {}
            for k, v in row.items():
                if k in HIDE_COLS:
                    continue
                if k in ('Rake', 'רייק אישי'):
                    if isinstance(v, (int, float)):
                        new_row[new_col] = round(v * factor, 2)
                    else:
                        new_row[new_col] = v
                else:
                    new_row[k] = v
            new_rows.append(new_row)
        if new_rows:
            out[sheet_name] = new_rows
    return out


# Agents whose "קופסא מלאה" report must show the FULL rake only. Their export
# drops the 'Agent Rake' column (rake × the row agent's %), so the 'Rake'
# column — 100% of the rake — is the single rake figure in the file.
# Requested 2026-11-17 for TheGermanGiant, whose own deal is 85%.
FULL_BOX_NO_AGENT_RAKE = {'8637-7916'}  # TheGermanGiant


def _drop_agent_rake(sheets):
    """Strip the 'Agent Rake' column from every row of every sheet.

    It must go from EVERY row, the 'סה"כ' footer included: _make_excel takes
    its headers from rows[0].keys(), so a key left on one row would come back
    as a column (and a stale header on a shifted column).
    """
    return {name: [{k: v for k, v in row.items() if k != 'Agent Rake'}
                   for row in rows]
            for name, rows in sheets.items()}


def _rake_pcts_for(entity_id):
    """(cash %, tournament % or None) for an entity, or (None, None)."""
    from app.models import RakeConfig
    if not entity_id:
        return None, None
    rc = RakeConfig.query.filter(
        RakeConfig.entity_type.in_(['sub_agent', 'agent']),
        RakeConfig.entity_id == entity_id).first()
    if not rc:
        return None, None
    return rc.rake_percent, rc.mtt_rake_percent


def _rake_pct_for(entity_id):
    """The configured rake % for an agent / super-agent (sub_agent/agent
    RakeConfig), or None when nothing is configured for them."""
    if not entity_id or entity_id in ('', '-'):
        return None
    from app.models import RakeConfig
    rc = RakeConfig.query.filter(
        RakeConfig.entity_type.in_(['sub_agent', 'agent']),
        RakeConfig.entity_id == entity_id).first()
    return rc.rake_percent if rc else None


def _mtt_by_player(use_archive=False, archive_buckets=None, upload_ids=None):
    """{player_id: tournament rake} over the same window an export used.

    Same model and same date filter as the export's own Rake query, so the
    two decompose the same number. Returns {} if the column is missing
    (pre-migration), which makes every caller fall back to the cash %.
    """
    from app.models import DailyPlayerStats, ArchivedPlayerStats
    from sqlalchemy import func as sqlfunc
    M = ArchivedPlayerStats if use_archive else DailyPlayerStats
    try:
        q = M.query.with_entities(M.player_id, sqlfunc.sum(M.mtt_rake))
        if use_archive and archive_buckets:
            q = q.filter(_archive_filter(M, archive_buckets))
        elif upload_ids:
            q = q.filter(M.upload_id.in_(upload_ids))
        return {r[0]: float(r[1] or 0) for r in q.group_by(M.player_id).all()}
    except Exception:
        return {}


def _agent_rake_amount(rake, mtt, pct, mtt_pct):
    """Rake × the agent's deal, honouring a separate tournament rate."""
    rake = float(rake or 0)
    if mtt_pct is None:
        return round(rake * pct / 100.0, 2)
    m = max(0.0, min(float(mtt or 0), max(rake, 0.0)))
    return round((rake - m) * pct / 100.0 + m * mtt_pct / 100.0, 2)


def _insert_agent_rake(sheets, pct_by_sheet, mtt_pct_by_sheet=None,
                       mtt_by_id=None):
    """Add an 'Agent Rake' column (net = Rake × the agent's %) immediately
    BEFORE the 'Rake' column, for every sheet whose agent has a configured %.

    - pct_by_sheet: {sheet_name: pct_or_None}. A sheet whose pct is None (agent
      has no RakeConfig) is left untouched — no column is added (per request:
      "לא להציב כלום אם לא מוגדר").
    - mtt_pct_by_sheet / mtt_by_id: optional. When a sheet's agent has a
      separate tournament percentage, each row is split by that player's
      tournament rake instead of taking the cash rate on everything. Without
      them (or for a player with no tournament rake) the old arithmetic is
      used unchanged, so an export cannot shift unless a tournament % is
      actually configured.
    - Only sheets whose rows carry a numeric-friendly 'Rake' column are touched;
      non-numeric Rake cells (blank/total placeholders) stay blank.
    """
    mtt_pct_by_sheet = mtt_pct_by_sheet or {}
    mtt_by_id = mtt_by_id or {}
    out = {}
    for name, rows in sheets.items():
        pct = pct_by_sheet.get(name)
        if pct is None or not rows or 'Rake' not in rows[0]:
            out[name] = rows
            continue
        mtt_pct = mtt_pct_by_sheet.get(name)
        factor = pct / 100.0
        new_rows = []
        running = 0.0
        for row in rows:
            # A "נטו סוכן (X%)" footer already carries the NET in its Rake cell —
            # don't multiply it again; leave its Agent Rake blank.
            _first = str(next(iter(row.values()), '') or '')
            _is_net_row = _first.startswith('נטו סוכן')
            _is_total = _first.startswith('סה"כ') or _first.startswith('סה״כ')
            nr = {}
            for k, v in row.items():
                if k == 'Rake':
                    if _is_net_row:
                        nr['Agent Rake'] = ''
                    elif not isinstance(v, (int, float)):
                        nr['Agent Rake'] = ''
                    elif _is_total:
                        # The footer must equal the column above it, not a
                        # fresh multiplication — the rows above may each have
                        # used a different mix of cash and tournament rake.
                        nr['Agent Rake'] = round(running, 2)
                    elif mtt_pct is None:
                        nr['Agent Rake'] = round(v * factor, 2)
                        running += v * factor
                    else:
                        _amt = _agent_rake_amount(
                            v, mtt_by_id.get(row.get('ID')), pct, mtt_pct)
                        nr['Agent Rake'] = _amt
                        running += _amt
                nr[k] = v
            new_rows.append(nr)
        out[name] = new_rows
    return out


# Session key for the admin's "previous cycle" browsing mode. Holds an
# ArchivePeriod id; while set, every page that honours the date filter renders
# that closed cycle instead of the live one.
CYCLE_VIEW_KEY = 'cycle_view_period'

# Session key for the calendar filter. A filter is a mode, not a property of
# one page: once it is on it applies everywhere — the agent's box, the club
# card, a player's record, the exports — so clicking from the overview into an
# agent keeps the day you were looking at instead of silently reverting to the
# whole cycle. It lives in the session, so it ends when the user clears the
# picker or the browser session does. Same storage and lifetime as
# CYCLE_VIEW_KEY above, so the two modes behave alike.
STICKY_DATES_KEY = 'sticky_date_filter'


def _remember_dates(dates):
    """Arm (or disarm, on an empty list) the session-wide date filter."""
    from flask import session
    if dates:
        session[STICKY_DATES_KEY] = list(dates)
    else:
        session.pop(STICKY_DATES_KEY, None)


def _remembered_dates():
    """The filter the user switched on earlier in this session, if any."""
    from flask import session
    return list(session.get(STICKY_DATES_KEY) or [])


def cycle_view_period():
    """The archived cycle the admin is currently browsing, or None.

    Admin-only by construction: the key lives in that user's session. The
    period is re-read every request, so if it gets pruned (archives are culled
    at 90 days) the mode falls away on its own instead of rendering an empty
    site.
    """
    from flask import session
    from app.models import ArchivePeriod
    pid = session.get(CYCLE_VIEW_KEY)
    if not pid:
        return None
    if not (hasattr(current_user, 'role') and current_user.role == 'admin'):
        return None
    return ArchivePeriod.query.get(pid)


def cycle_view_dates(period):
    """Every upload date inside an archived cycle, as 'YYYY-MM-DD' strings —
    the shape `_resolve_date_uploads` expects."""
    from app.models import ArchivedUpload
    rows = (ArchivedUpload.query.with_entities(ArchivedUpload.upload_date)
            .filter(ArchivedUpload.period_id == period.id).distinct().all())
    return sorted({d[0].strftime('%Y-%m-%d') for d in rows if d[0]})


def requested_date_filter():
    """Dates this request should render.

    An explicit ?dates= always wins, so the calendar picker keeps working
    inside the mode — and it also ARMS the filter for every page that comes
    after it, until the user clears the picker or the session ends. That is
    what carries the chosen day from the overview into an agent's dashboard,
    his exports and a player's record without threading the parameter onto
    every link in the site. `?dates=` with nothing after it is the picker
    saying "cleared", which is why an empty value is not the same as no
    parameter at all.

    With no dates anywhere, the "previous cycle" mode supplies the whole
    archived period — which is what makes the boxes, the overview cards and
    the exports all land on that cycle at once. It outranks a remembered
    filter: entering that mode is the more deliberate act of the two, and a
    stale remembered day must not quietly carve up the cycle being browsed.
    """
    if 'dates' in request.args:
        picked = explicit_date_filter()
        _remember_dates(picked)
        if picked:
            return picked
    period = cycle_view_period()
    if period:
        return cycle_view_dates(period)
    return _remembered_dates()


def explicit_date_filter():
    """Dates the USER actually picked in the calendar, if any."""
    raw = request.args.get('dates', '')
    return [d.strip() for d in raw.split(',') if d.strip()] if raw.strip() else []


def picker_dates(resolved):
    """What the calendar picker should show as selected.

    In "previous cycle" mode the dates ARE the mode, not a filter the user
    applied. Showing them as chips with an "הצג הכל" beside them makes the
    page read as a filtered report instead of the site as it stood back then,
    which is the whole point of the mode. So the picker stays empty unless the
    user picked dates himself — the banner is what says where you are.

    A filter he armed earlier in the session DOES show as chips, even though
    this page's URL carries no ?dates=: it is still his filter, and a filter
    that silently shaped the page while the picker read "כל התקופות" would be
    the worst of both.
    """
    if cycle_view_period() and not explicit_date_filter():
        return []
    return resolved


def _resolve_date_uploads(selected_dates):
    """Resolve selected date strings to upload IDs, checking both active and archived data.

    Returns (active_upload_ids, archive_period_id, archive_upload_ids,
             valid_dates, archive_buckets).

    `archive_buckets` is a list of dicts `{'period_id': int, 'upload_ids': [int]}`
    preserving the per-period grouping. A flat `archive_upload_ids` cannot
    represent multi-period selections — archive `upload_id` only identifies a
    row within its `period_id`, so filtering by `period_id == X AND upload_id IN
    [mixed across periods]` silently drops some rows and matches wrong ones in
    the kept period (period X's upload_id=12 may be a different date than
    period Y's upload_id=12). Callers that need correctness across cycles
    should use `archive_buckets` via `_archive_filter()` / `_archive_period_in()`.

    `archive_period_id` / `archive_upload_ids` are kept for legacy callers that
    only operate on a single archive period.

    IMPORTANT: If the caller passed at least one date string but NONE of them
    resolved to an upload, active_upload_ids is returned as [-1] (a sentinel
    non-existent upload id). This way, callers that use
    `if upload_ids_filter: filter.append(upload_id.in_(ids))` will still
    apply the filter and get zero rows, instead of silently falling back to
    all-time data. Passing an empty input list still returns empty (no filter)."""
    from app.models import DailyUpload, ArchivedUpload
    from datetime import datetime as dt
    active_upload_ids = []
    archive_buckets_map = {}   # period_id → ordered list of upload_ids
    valid_dates = []
    for ds in selected_dates:
        try:
            sel = dt.strptime(ds, '%Y-%m-%d').date()
            # Check active first
            upload = DailyUpload.query.filter_by(upload_date=sel).first()
            if upload:
                active_upload_ids.append(upload.id)
                valid_dates.append(ds)
            else:
                # Check archive — when a date exists in MULTIPLE archive
                # periods (overlapping snapshots), pick the HIGHEST period_id.
                # Older periods can carry phantom rows (e.g. role='' for
                # players no longer in the club) AND lack rows for players
                # who joined later. The latest snapshot is the canonical
                # source; without `order_by(period_id desc)` the choice is
                # non-deterministic and may drop a player's real row in the
                # newer period because the bucket got built from the older.
                archived = (ArchivedUpload.query
                            .filter(ArchivedUpload.upload_date == sel)
                            .order_by(ArchivedUpload.period_id.desc())
                            .first())
                if archived:
                    archive_buckets_map.setdefault(archived.period_id, []).append(archived.original_id)
                    valid_dates.append(ds)
        except ValueError:
            pass
    archive_buckets = [
        {'period_id': pid, 'upload_ids': uids}
        for pid, uids in archive_buckets_map.items()
    ]
    archive_period_id = archive_buckets[0]['period_id'] if archive_buckets else None
    archive_upload_ids = [u for b in archive_buckets for u in b['upload_ids']]
    # Sentinel for "user asked for a filter that matched nothing"
    if selected_dates and not active_upload_ids and not archive_upload_ids:
        active_upload_ids = [-1]
    return (active_upload_ids, archive_period_id, archive_upload_ids,
            valid_dates, archive_buckets)


def _archive_filter(M, archive_buckets):
    """Build a single SQLAlchemy clause that matches archive rows in any of
    the (period_id, upload_ids) buckets. Returns None when there's nothing
    to match — caller should `if cl is not None: filters.append(cl)`.

    Use this instead of the legacy
    `[M.period_id == archive_period_id, M.upload_id.in_(archive_upload_ids)]`
    pattern, which silently produces wrong data when selected dates span
    multiple archive periods."""
    if not archive_buckets:
        return None
    from sqlalchemy import and_, or_
    clauses = [and_(M.period_id == b['period_id'],
                    M.upload_id.in_(b['upload_ids']))
               for b in archive_buckets]
    return clauses[0] if len(clauses) == 1 else or_(*clauses)


def _archive_period_in(M, archive_buckets):
    """Build `M.period_id IN (list of periods in buckets)`. Use for lookup
    queries that scope by period but don't restrict to specific upload_ids
    (e.g. the player→sa_id lookup). Returns None for empty buckets."""
    if not archive_buckets:
        return None
    pids = list({b['period_id'] for b in archive_buckets})
    return M.period_id == pids[0] if len(pids) == 1 else M.period_id.in_(pids)


# Columns common to DailyPlayerStats and ArchivedPlayerStats. Used to build a
# UNION ALL of the two tables so cross-source queries (a date range that spans
# both the current active cycle AND a previously archived cycle) aggregate
# from BOTH sources, instead of silently dropping whichever the dashboard's
# binary `use_archive` flag rejected.
_STATS_UNION_COLS = ('player_id', 'nickname', 'club', 'agent_id', 'sa_id',
                     'role', 'pnl', 'rake', 'hands')


def _stats_union_subquery(filter_builder, upload_ids_filter, archive_buckets):
    """Build a UNION-ALL subquery of stats rows across DailyPlayerStats AND
    ArchivedPlayerStats — exposes the standard player-stats columns so callers
    can group/aggregate over `sub.c.<col>` regardless of source.

    `filter_builder(M)` returns a list of SQLAlchemy filter clauses bound to
    model `M`. It MUST NOT include any time-based filter — the helper appends
    `M.upload_id IN (active_upload_ids)` for the active part and the
    `_archive_filter()` (period/upload buckets) for the archive part itself.

    Returns:
      - A subquery covering BOTH sources when both have content (cross-source).
      - A subquery covering the single non-empty source otherwise.
      - None when the user's date filter resolved to nothing.
    """
    from app.models import DailyPlayerStats, ArchivedPlayerStats
    from sqlalchemy import union_all

    # All-time / no-filter case: both args None → query the active table
    # with no time restriction. This matches the legacy `if use_archive…
    # elif upload_ids… else (all-time active)` ladder. Returning None here
    # would silently empty every dashboard the moment the user clears the
    # date picker.
    if not upload_ids_filter and not archive_buckets:
        cols_active = [getattr(DailyPlayerStats, c).label(c) for c in _STATS_UNION_COLS]
        flts = list(filter_builder(DailyPlayerStats))
        return db.session.query(*cols_active).filter(*flts).subquery()

    parts = []
    if upload_ids_filter:
        # Label each column so the union resolves columns by NAME (not by
        # table-qualified key), which the outer aggregation references via
        # `.c.player_id`. Without labels the two SELECTs have different
        # qualified names and `.c.player_id` lookup raises AttributeError.
        cols_active = [getattr(DailyPlayerStats, c).label(c) for c in _STATS_UNION_COLS]
        flts = list(filter_builder(DailyPlayerStats))
        flts.append(DailyPlayerStats.upload_id.in_(upload_ids_filter))
        parts.append(db.session.query(*cols_active).filter(*flts))
    if archive_buckets:
        cols_archive = [getattr(ArchivedPlayerStats, c).label(c) for c in _STATS_UNION_COLS]
        flts = list(filter_builder(ArchivedPlayerStats))
        flts.append(_archive_filter(ArchivedPlayerStats, archive_buckets))
        parts.append(db.session.query(*cols_archive).filter(*flts))

    if not parts:
        return None
    if len(parts) == 1:
        return parts[0].subquery()
    return union_all(*parts).subquery()


def _format_period_label(selected_dates):
    """Human-readable date label for Excel banners.
    Single date → DD/MM/YYYY. Range → DD/MM/YYYY — DD/MM/YYYY. Multiple non-contiguous → list."""
    if not selected_dates:
        return None
    from datetime import datetime as dt
    try:
        parsed = sorted({dt.strptime(d, '%Y-%m-%d').date() for d in selected_dates})
    except ValueError:
        return ', '.join(selected_dates)
    if len(parsed) == 1:
        return parsed[0].strftime('%d/%m/%Y')
    # If the dates are a contiguous run, render as a range
    from datetime import timedelta
    is_contiguous = all((parsed[i] - parsed[i - 1]) == timedelta(days=1) for i in range(1, len(parsed)))
    if is_contiguous:
        return f"{parsed[0].strftime('%d/%m/%Y')} — {parsed[-1].strftime('%d/%m/%Y')}"
    return ', '.join(d.strftime('%d/%m/%Y') for d in parsed)


def _current_agent_map(player_ids, M, archive_buckets=None):
    """player_id → the agent_id on their most-recent real (non-empty) row.

    Used only to give a player's NO-attribution rows (agent_id empty — PPPoker
    dropped the SA on that day) a home with the agent he currently plays
    through, instead of scattering them. Real per-row agent_id values are never
    overridden by this."""
    pids = [p for p in set(player_ids or []) if p]
    if not pids:
        return {}
    real_ag = and_(M.agent_id.isnot(None), M.agent_id != '', M.agent_id != '-')
    flt = [M.player_id.in_(pids), real_ag]
    if archive_buckets:
        flt.append(_archive_filter(M, archive_buckets))
    sub = M.query.with_entities(
        M.player_id, func.max(M.upload_id).label('mu')
    ).filter(*flt).group_by(M.player_id).subquery()
    rows = M.query.with_entities(M.player_id, M.agent_id).join(
        sub, and_(M.player_id == sub.c.player_id, M.upload_id == sub.c.mu)).all()
    return {p: a for p, a in rows}


def _split_rows_by_agent(raw_rows, current_agent_map=None, overrides_map=None):
    """Split players across the agents they actually played through.

    `raw_rows`: iterable of (player_id, agent_id, nickname, club, role, pnl,
    rake, hands) — already grouped by (player_id, agent_id) in SQL. Because the
    grouping key includes agent_id, a player who played through TWO agents in
    the box arrives as two rows; this keeps them apart (one member per agent
    with his share) instead of the old max(agent_id) that lumped his whole
    history onto a single agent.

    No-attribution rows (agent_id empty/'-') are folded into an agent the
    player DID play through in this box — his current agent when that agent is
    among them, else the one he raked most under; if he has none, '' (the
    caller renders that as direct-under-SA). Either way the row stays inside
    the box, so card totals and the delta=0 reconciliation are unchanged.

    An agent override (overrides_map[pid]['agent_id']) forces ALL of a player's
    rows onto that one agent — a manual attachment is deliberate, never split.

    Returns [(pid, nick, club, agent, role, pnl, rake, hands), ...].
    """
    overrides_map = overrides_map or {}
    current_agent_map = current_agent_map or {}
    raw_rows = list(raw_rows)

    # Non-empty agents each player actually played through here, with rake,
    # so a no-attribution row can be parked on his real primary agent.
    attributed = {}   # pid -> {agent: rake}
    for pid, ag_id, nick, club, role, pnl, rake, hands in raw_rows:
        if ag_id and ag_id not in ('', '-'):
            attributed.setdefault(pid, {})
            attributed[pid][ag_id] = attributed[pid].get(ag_id, 0) + float(rake or 0)

    def _home_for_noattr(pid):
        ov = overrides_map.get(pid)
        if ov and ov.get('agent_id'):
            return ov['agent_id']
        homes = attributed.get(pid)
        if homes:
            cur = current_agent_map.get(pid)
            if cur in homes:
                return cur
            return max(homes.items(), key=lambda kv: kv[1])[0]
        return ''   # purely unattributed → direct under SA

    acc = {}
    for pid, ag_id, nick, club, role, pnl, rake, hands in raw_rows:
        ov = overrides_map.get(pid)
        if ov and ov.get('agent_id'):
            eff = ov['agent_id']
        elif ag_id and ag_id not in ('', '-'):
            eff = ag_id
        else:
            eff = _home_for_noattr(pid)
        key = (pid, eff)
        cur = acc.get(key)
        if cur is None:
            acc[key] = [pid, nick, club, eff, role,
                        float(pnl or 0), float(rake or 0), int(hands or 0)]
        else:
            cur[1] = cur[1] or nick
            cur[2] = cur[2] or club
            cur[4] = cur[4] or role
            cur[5] += float(pnl or 0)
            cur[6] += float(rake or 0)
            cur[7] += int(hands or 0)
    return [(v[0], v[1], v[2], v[3], v[4], round(v[5], 2), round(v[6], 2), v[7])
            for v in acc.values()]


EXPENSE_CATEGORIES = ['מזון', 'דיור', 'תחבורה', 'בריאות', 'בידור', 'קניות', 'חינוך', 'חשבונות', 'אחר']


@main_bp.route('/')
def index():
    if current_user.is_authenticated:
        return redirect(url_for('main.dashboard'))
    return redirect(url_for('auth.login'))


@main_bp.route('/dashboard')
@login_required
def dashboard():
    return _dashboard_impl()


def _rb_agent_choices():
    """Every agent an admin may open the rake-breakdown screen for.

    The overview managers first (that is the order the admin panel uses),
    then any other user with role='agent' — those are exactly the accounts
    that have this screen of their own.
    """
    from app.models import User
    from app.routes.admin import OVERVIEW_MANAGERS

    seen, out = set(), []
    for username, pid in OVERVIEW_MANAGERS:
        if pid and pid not in seen:
            seen.add(pid)
            out.append({'player_id': pid, 'username': username})
    try:
        for u in User.query.filter_by(role='agent').order_by(User.username).all():
            if u.player_id and u.player_id not in seen:
                seen.add(u.player_id)
                out.append({'player_id': u.player_id, 'username': u.username})
    except Exception:
        pass
    return out


@main_bp.app_context_processor
def _inject_rb_agents():
    """The agent picker on the rake-breakdown screen, for admins only.

    Scoped to that one endpoint so the extra query never rides along on any
    other page.
    """
    if (request.endpoint == 'main.agent_rake_breakdown'
            and getattr(current_user, 'role', None) == 'admin'):
        return {'rb_agents': _rb_agent_choices()}
    return {}


@main_bp.route('/agent/rake-breakdown')
@login_required
def agent_rake_breakdown():
    """Per-entity rakeback breakdown for the logged-in agent.

    Deliberately renders from the SAME computation as the dashboard
    (_dashboard_impl) with a different template, so the two screens can
    never show different numbers for the same refund.

    Every admin reaches it too, from their own nav. An admin has no agency of
    his own, so with no ?view_as the screen opens on the agent picker rather
    than a table with nothing to sum; picking an agent renders exactly what
    that agent sees himself.
    """
    is_agent = (getattr(current_user, 'role', None) == 'agent'
                and getattr(current_user, 'player_id', None))
    is_admin = getattr(current_user, 'role', None) == 'admin'
    if not (is_agent or is_admin):
        return redirect(url_for('main.dashboard'))
    if is_admin and not request.args.get('view_as'):
        return render_template('main/agent_rake_breakdown.html')
    return _dashboard_impl(template_override='main/agent_rake_breakdown.html')


def _can_self_serve_mtt():
    """(allowed, sa_id) for the CURRENT user on the breakdown page.

    Every agent sets the tournament % for his own downstream entities from
    here; the cash % stays admin-only. agent_set_mtt_pct re-checks server
    side that the posted entity really sits under the caller.
    """
    role = getattr(current_user, 'role', None)
    pid = getattr(current_user, 'player_id', None)
    if role == 'admin':
        return True, (request.args.get('view_as') or request.form.get('view_as') or '')
    if role == 'agent' and pid:
        return True, pid
    return False, None


def _entities_under(sa_id):
    """Every entity id the given SA may configure: the players in his scope
    and the agents those players sit under. His OWN id is excluded — nobody
    edits the percentage that governs his own payout from here."""
    from app.models import DailyPlayerStats as _DPS
    from app.union_data import build_agent_scope_preds
    from sqlalchemy import or_
    preds, _ = build_agent_scope_preds(sa_id, _DPS)
    if not preds:
        return set()
    rows = _DPS.query.with_entities(_DPS.player_id, _DPS.agent_id).filter(
        or_(*preds)).distinct().all()
    allowed = {r[0] for r in rows if r[0]} | {r[1] for r in rows if r[1]}
    allowed.discard(sa_id)
    allowed.discard('')
    allowed.discard('-')
    return allowed


@main_bp.route('/agent/rake-breakdown/set-mtt', methods=['POST'])
@login_required
def agent_set_mtt_pct():
    """Set (or clear) the tournament % of one entity from the breakdown page.

    Everything here is re-checked server side: being on the page is not
    permission to edit, and the posted rc_id is never trusted. The caller may
    only touch an entity that sits under him, may never touch his own row,
    and may only move `mtt_rake_percent` — the cash % stays admin-only.
    """
    from app.models import RakeConfig, RakeConfigChange

    allowed, sa_id = _can_self_serve_mtt()
    if not allowed:
        flash('אין לך הרשאה לשנות אחוזי רייק.', 'danger')
        return redirect(url_for('main.agent_rake_breakdown'))

    rc = RakeConfig.query.get(request.form.get('rc_id') or 0)
    if rc is None:
        flash('ההגדרה לא נמצאה.', 'warning')
        return redirect(url_for('main.agent_rake_breakdown'))

    # An admin previewing with ?view_as edits inside THAT agent's scope;
    # an agent edits inside his own.
    if getattr(current_user, 'role', None) != 'admin':
        if rc.entity_type not in ('player', 'sub_agent', 'agent'):
            flash('לא ניתן לשנות הגדרה מסוג זה מכאן.', 'warning')
            return redirect(url_for('main.agent_rake_breakdown'))
        if rc.entity_id == sa_id or rc.entity_id not in _entities_under(sa_id):
            flash('ההגדרה הזו אינה תחת הסוכנות שלך.', 'danger')
            return redirect(url_for('main.agent_rake_breakdown'))

    old_val = rc.mtt_rake_percent
    if request.form.get('split'):
        raw = (request.form.get('mtt_percent') or '').strip()
        try:
            new_val = max(0.0, min(100.0, float(raw)))
        except (TypeError, ValueError):
            flash('אחוז לא תקין.', 'warning')
            return redirect(url_for('main.agent_rake_breakdown'))
    else:
        new_val = None

    if new_val != old_val:
        rc.mtt_rake_percent = new_val
        db.session.add(RakeConfigChange(
            rake_config_id=rc.id, entity_type=rc.entity_type,
            entity_id=rc.entity_id, entity_name=rc.entity_name,
            field='mtt_rake_percent', old_value=old_val, new_value=new_val,
            changed_by_username=getattr(current_user, 'username', '?'),
            changed_by_player_id=getattr(current_user, 'player_id', '') or ''))
        db.session.commit()
        flash(f'{rc.entity_name}: אחוז טורנירים ' +
              ('הוחזר לאחיד.' if new_val is None else f'עודכן ל-{new_val}%.'),
              'success')
    else:
        flash('לא בוצע שינוי.', 'info')

    kw = {}
    if getattr(current_user, 'role', None) == 'admin' and request.form.get('view_as'):
        kw['view_as'] = request.form.get('view_as')
    return redirect(url_for('main.agent_rake_breakdown', **kw))


def _dashboard_impl(template_override=None):
    if (hasattr(current_user, 'role') and current_user.role == 'admin'
            and not request.args.get('view_as')
            and not request.args.get('view_player')):
        # Admin home dashboard mirrors the /admin/ overview (managers,
        # tracked clubs, date picker, totals) via the shared context builder.
        from app.routes.admin import build_overview_context
        return render_template('main/admin_dashboard.html', **build_overview_context())

    # Admin may view any club's dashboard via ?view_as=<club_id>.
    # Ambiguity: some club IDs contain a '-' (e.g. 5481-5364), which used to
    # collide with the agent view_as format. Resolve by looking at the
    # matched User's role:
    #   - matched user with role='agent' → agent view
    #   - everything else (no match, or matched user with role='club',
    #     'admin', etc.) → club view
    # Some clubs have a User row with role='club' and player_id equal to the
    # club_id (the club's own login). Those must still hit the club view
    # when an admin opens them, not the empty agent view.
    _admin_view_as_club = None
    if (hasattr(current_user, 'role') and current_user.role == 'admin'
            and request.args.get('view_as')):
        _va = request.args.get('view_as')
        if _va:
            from app.models import User as _User
            _matched_user = _User.query.filter_by(player_id=_va).first()
            if _matched_user is None or _matched_user.role != 'agent':
                _admin_view_as_club = _va

    if (hasattr(current_user, 'role') and current_user.role == 'club' and current_user.player_id) \
            or _admin_view_as_club:
        from app.models import DailyPlayerStats, DailyUpload
        from app.union_data import get_members_hierarchy
        from sqlalchemy import func as sqlfunc
        from datetime import datetime as dt

        club_id = _admin_view_as_club if _admin_view_as_club else current_user.player_id
        # Find club name
        clubs_data, _ = get_members_hierarchy()
        club_name = None
        club_obj = None
        for c in clubs_data:
            if c['club_id'] == club_id:
                club_name = c['name']
                club_obj = c
                break

        # Available upload dates (active + archived)
        from app.models import ArchivedUpload
        active_dates = {u[0].strftime('%Y-%m-%d') for u in
                        DailyUpload.query.with_entities(DailyUpload.upload_date).distinct().all()}
        archive_dates = {u[0].strftime('%Y-%m-%d') for u in
                         ArchivedUpload.query.with_entities(ArchivedUpload.upload_date).distinct().all()}
        available_dates = sorted(active_dates | archive_dates, reverse=True)

        # Date filter — supports multiple dates: ?dates=2026-03-30,2026-03-31
        requested_dates = requested_date_filter()
        had_date_filter = bool(requested_dates)
        selected_dates = requested_dates
        upload_ids_filter = []
        use_archive = False
        archive_period_id = None
        archive_upload_ids = []
        archive_buckets = []
        if selected_dates:
            upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
            use_archive = bool(archive_upload_ids)

        if club_name:
            if use_archive and archive_buckets:
                # Query from archived data
                from app.models import ArchivedPlayerStats
                base_filters = [ArchivedPlayerStats.club == club_name,
                                and_(ArchivedPlayerStats.role != 'Name Entry', ArchivedPlayerStats.role.isnot(None), ArchivedPlayerStats.role != ''),
                                _archive_filter(ArchivedPlayerStats, archive_buckets)]
                StatsModel = ArchivedPlayerStats
            else:
                # Base query (active data)
                base_filters = [DailyPlayerStats.club == club_name,
                                and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')]
                if upload_ids_filter:
                    base_filters.append(DailyPlayerStats.upload_id.in_(upload_ids_filter))
                elif had_date_filter:
                    # Dates requested but none resolved to uploads → return empty, don't silently show all-time
                    base_filters.append(DailyPlayerStats.upload_id == -1)
                StatsModel = DailyPlayerStats

            # Players permanently claimed out of this club into an agent's
            # box (`HouseClubClaim`). They are counted on that agent's card
            # now, so they must leave the club view entirely — roster and
            # totals alike — or the same rake shows up on both sides.
            from app.union_data import claimed_pids_in_club, club_adoption_pred
            _claimed_here = claimed_pids_in_club(club_name, M=StatsModel)
            if _claimed_here:
                base_filters.append(StatsModel.player_id.notin_(list(_claimed_here)))

            # The mirror image: players ADOPTED by this club
            # (`PlayerAssignment.assigned_club`). Their rows in clubs no card
            # owns are counted on this club's card, so the roster has to list
            # them — otherwise the card's total names a player the page can't
            # show. base_filters[0] is the `club == club_name` predicate.
            from sqlalchemy import or_ as _or
            _adopt_here = club_adoption_pred(club_name, StatsModel)
            if _adopt_here is not None:
                base_filters[0] = _or(base_filters[0], _adopt_here)

            club_players_db = StatsModel.query.with_entities(
                StatsModel.player_id, sqlfunc.max(StatsModel.nickname),
                sqlfunc.max(StatsModel.sa_id), sqlfunc.max(StatsModel.agent_id),
                sqlfunc.sum(StatsModel.pnl), sqlfunc.sum(StatsModel.rake),
                sqlfunc.sum(StatsModel.hands),
                # Tournament rake, for a club on a separate tournament rate.
                sqlfunc.sum(StatsModel.mtt_rake),
            ).filter(*base_filters).group_by(StatsModel.player_id).all()

            # Nickname map
            all_nicks = dict(StatsModel.query.with_entities(
                StatsModel.player_id, sqlfunc.max(StatsModel.nickname)
            ).group_by(StatsModel.player_id).all())

            # Transfer adjustments
            from app.union_data import get_transfer_adjustments, get_player_overrides
            xfer_adj = get_transfer_adjustments([p[0] for p in club_players_db])

            # Manual overrides (/admin/lost-players) — replace natural sa_id/agent_id
            # so club view matches the agent's personal dashboard.
            overrides_map = get_player_overrides()
            # ...but NOT in a house club. An override never claims house-club
            # rows — they stay on this club's own card (the
            # `other_managed_names` carve-out in build_agent_scope_preds) — so
            # relabelling them with the override's SA invents a box here for
            # an agent whose card does not hold this money. arsenal 1 made a
            # "Pagsos" box appear inside ScooPokeR while every one of those
            # chips sat on ScooPokeR's own card. The one thing that DOES move
            # such rows is a HouseClubClaim, and a claimed player has already
            # been filtered off this roster above.
            from app.union_data import house_club_names
            if club_name in house_club_names(StatsModel):
                overrides_map = {}

            # Build SA structure
            club_sas = {}
            agents_no_sa = {}
            no_sa = []
            total_rake = 0
            total_mtt_rake = 0
            total_pnl = 0
            total_hands = 0
            for (pid, nick, sa_id_val, ag_id_val, pnl_val, rake_val, hands_val,
                 mtt_val) in club_players_db:
                _ov = overrides_map.get(pid)
                if _ov:
                    if _ov.get('sa_id'):
                        sa_id_val = _ov['sa_id']
                    if _ov.get('agent_id'):
                        ag_id_val = _ov['agent_id']
                # A club view shows game activity in this club only. Transfers
                # are player-level (not club activity), so don't apply them here
                # — otherwise a player who only received a transfer shows up in a
                # club he never played in. Skip rows with no activity at all.
                if not (pnl_val or rake_val or hands_val):
                    continue
                p = round(float(pnl_val or 0), 2)
                r = round(float(rake_val or 0), 2)
                h = int(hands_val or 0)
                total_rake += r
                total_mtt_rake += float(mtt_val or 0)
                total_pnl += p
                total_hands += h
                member = {'player_id': pid, 'nickname': nick, 'pnl_total': p, 'rake_total': r, 'hands': h}

                if sa_id_val and sa_id_val != '-':
                    if sa_id_val not in club_sas:
                        sa_nick = all_nicks.get(sa_id_val, sa_id_val)
                        club_sas[sa_id_val] = {'nick': sa_nick, 'id': sa_id_val,
                                                'agents': {}, 'direct_members': []}
                    sa = club_sas[sa_id_val]
                    if ag_id_val and ag_id_val != '-' and ag_id_val != sa_id_val:
                        if ag_id_val not in sa['agents']:
                            ag_nick = all_nicks.get(ag_id_val, ag_id_val)
                            sa['agents'][ag_id_val] = {'nick': ag_nick, 'members': []}
                        sa['agents'][ag_id_val]['members'].append(member)
                    else:
                        sa['direct_members'].append(member)
                else:
                    # No SA — check if there's an agent
                    if ag_id_val and ag_id_val != '-':
                        if ag_id_val not in agents_no_sa:
                            ag_nick = all_nicks.get(ag_id_val, ag_id_val)
                            agents_no_sa[ag_id_val] = {'nick': ag_nick, 'members': []}
                        agents_no_sa[ag_id_val]['members'].append(member)
                    else:
                        no_sa.append(member)

            managed_club = {
                'name': club_name, 'club_id': club_id,
                'total_rake': round(total_rake, 2), 'total_pnl': round(total_pnl, 2),
                'super_agents': club_sas, 'agents_no_sa': agents_no_sa,
                'no_sa_members': no_sa,
            }
            player_count = len(club_players_db)

            # Net rake calculation (club's percentage)
            from app.models import RakeConfig
            club_rc = RakeConfig.query.filter(RakeConfig.entity_type == 'club', db.or_(RakeConfig.entity_id == club_id, RakeConfig.entity_name == club_id)).first()
            rake_pct = club_rc.rake_percent if club_rc else 100
            # A separate tournament rate on the club splits this the same way
            # an agent's deal is split; NULL keeps one rate on everything.
            rake_mtt_pct = getattr(club_rc, 'mtt_rake_percent', None)
            _club_mtt = round(min(total_mtt_rake, max(total_rake, 0.0)), 2)
            net_rake = _agent_rake_amount(total_rake, _club_mtt, rake_pct,
                                          rake_mtt_pct)

            # Sort all player lists by PnL for the club dashboard:
            # positives first (largest win), negatives next (biggest loss first), zeros last.
            def _sort_by_pnl_club(lst, attr='pnl_total'):
                if not lst:
                    return
                def key(m):
                    v = m.get(attr, 0) or 0
                    if v > 0: return (0, -v)
                    if v < 0: return (1, v)
                    return (2, 0)
                lst.sort(key=key)
            for _sa in managed_club.get('super_agents', {}).values():
                _sort_by_pnl_club(_sa.get('direct_members'))
                for _ag in _sa.get('agents', {}).values():
                    _sort_by_pnl_club(_ag.get('members'))
            _sort_by_pnl_club(managed_club.get('no_sa_members'))

            return render_template('main/club_dashboard.html',
                                   managed_club=managed_club,
                                   total_rake=round(total_rake, 2),
                                   net_rake=net_rake,
                                   rake_pct=rake_pct,
                                   total_pnl=round(total_pnl, 2),
                                   total_hands=total_hands,
                                   player_count=player_count,
                                   available_dates=available_dates,
                                   selected_dates=picker_dates(selected_dates))

        # Club not found in data
        return render_template('main/club_dashboard.html',
                               managed_club=None, total_rake=0, net_rake=0,
                               rake_pct=100, total_pnl=0,
                               total_hands=0, player_count=0,
                               available_dates=available_dates,
                               selected_dates=[])

    # Admin viewing agent dashboard via ?view_as or agent's own dashboard
    view_as_id = request.args.get('view_as') if current_user.role == 'admin' else None

    # Per-agent extra-password gate. Applies to ALL entry points into a
    # protected agent's data:
    #   • admin using ?view_as=<sa_id>
    #   • the agent themselves logging in (current_user.player_id == sa_id)
    # Server-side enforcement so URL typing or direct login can't bypass
    # the modal on the overview page. Players (role='player') may share
    # the same id-shape but a ProtectedAgent row only exists for sa_ids
    # the admin chose to lock, so the lookup naturally short-circuits for
    # non-agent ids.
    target_sa_id = view_as_id or getattr(current_user, 'player_id', None)
    if target_sa_id:
        from app.models import ProtectedAgent
        from app.routes.auth import is_agent_unlocked
        if (ProtectedAgent.query.filter_by(sa_id=target_sa_id).first()
                and not is_agent_unlocked(target_sa_id)):
            return redirect(url_for('auth.agent_gate', sa_id=target_sa_id,
                                    next=request.full_path))

    if (current_user.role == 'agent' and current_user.player_id) or view_as_id:
        from app.union_data import get_super_agent_tables, get_members_hierarchy, get_child_sa_entries
        from app.models import SAHierarchy, SARakeConfig, RakeConfig, ExpenseCharge, DailyPlayerStats, DailyUpload, MoneyTransfer, User
        from sqlalchemy import func as sqlfunc
        from datetime import datetime as dt

        if view_as_id:
            agent_user = User.query.filter_by(player_id=view_as_id).first()
            sa_id = view_as_id
            view_as_username = agent_user.username if agent_user else view_as_id
        else:
            sa_id = current_user.player_id
            view_as_username = None

        # Available upload dates (active + archived)
        from app.models import ArchivedUpload
        active_dates = {u[0].strftime('%Y-%m-%d') for u in
                        DailyUpload.query.with_entities(DailyUpload.upload_date).distinct().all()}
        archive_dates = {u[0].strftime('%Y-%m-%d') for u in
                         ArchivedUpload.query.with_entities(ArchivedUpload.upload_date).distinct().all()}
        available_dates = sorted(active_dates | archive_dates, reverse=True)

        # Date filter
        requested_dates = requested_date_filter()
        had_date_filter = bool(requested_dates)
        selected_dates = requested_dates
        upload_ids_filter = []
        use_archive = False
        archive_period_id = None
        archive_upload_ids = []
        archive_buckets = []
        if selected_dates:
            upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
            use_archive = bool(archive_upload_ids)

        # Resolve the actual SA/Agent ID for this user
        from sqlalchemy import or_
        known_ids = {sa_id}

        # 1) Check if player_id is directly used as sa_id or agent_id
        is_sa = DailyPlayerStats.query.filter(DailyPlayerStats.sa_id == sa_id).first() is not None
        is_agent = DailyPlayerStats.query.filter(DailyPlayerStats.agent_id == sa_id).first() is not None

        if not is_sa and not is_agent:
            # 2) Player ID doesn't match directly - look up their role to find real ID
            own_row = DailyPlayerStats.query.filter(DailyPlayerStats.player_id == sa_id).first()
            if own_row:
                role_lower = (own_row.role or '').lower()
                if 'super' in role_lower or role_lower in ('sa',):
                    # They're an SA - use sa_id from their row
                    if own_row.sa_id and own_row.sa_id != '-':
                        known_ids.add(own_row.sa_id)
                elif 'agent' in role_lower:
                    # They're a sub-agent - use agent_id from their row
                    if own_row.agent_id and own_row.agent_id != '-':
                        known_ids.add(own_row.agent_id)

        known_ids.discard('')
        known_ids.discard('-')

        # Get SA structure from Excel (for hierarchy display of THIS agent)
        sa_tables = get_super_agent_tables()
        my_sas = []
        for kid in known_ids:
            my_sas.extend([sa for sa in sa_tables if sa['sa_id'] == kid])

        # Managed club names — used both to skip overlapping child SAs and
        # to exclude managed-club rows from the hier-tree aggregations
        # below (avoids double-counting overlap players).
        managed_club_names = set()
        from app.union_data import get_managed_clubs_all_cfgs
        rake_cfgs_early = [c for c in get_managed_clubs_all_cfgs() if c.sa_id == sa_id]
        if rake_cfgs_early:
            clubs_data_early, _ = get_members_hierarchy()
            _cid2name_early = {c['club_id']: c['name'] for c in clubs_data_early}
            for cfg in rake_cfgs_early:
                # Fallback: if managed_club_id isn't a registered Excel club_id,
                # treat it as a literal club name (e.g. 'SPC Un', 'Spc o').
                managed_club_names.add(_cid2name_early.get(cfg.managed_club_id) or cfg.managed_club_id)
        managed_club_names_list = list(managed_club_names)

        # Child SAs — DB-first (SAHierarchy), Excel-enriched. The helper
        # handles dedup + DB-only backfill so this dashboard can't silently
        # drop an SA assigned only via the admin control panel.
        child_sas = get_child_sa_entries(list(known_ids), managed_club_names)
        child_sa_ids = [cs['sa_id'] for cs in child_sas]

        all_sa_ids = list(known_ids) + child_sa_ids

        # Determine which stats model to use (active or archived)
        if use_archive and archive_period_id:
            from app.models import ArchivedPlayerStats
            SM = ArchivedPlayerStats
        else:
            SM = DailyPlayerStats

        # Manual overrides: players the admin has attached to one of our SAs/agents
        # via /admin/lost-players (or the overrides section of /admin/agents).
        # Also collect agent_ids that sit under our SAs — regular agents (not
        # child SAs) aren't in all_sa_ids, so assignments to them would be
        # missed without this extra set.
        from app.models import PlayerAssignment
        _my_agent_ids_rows = SM.query.with_entities(SM.agent_id).filter(
            SM.sa_id.in_(all_sa_ids),
            SM.agent_id.isnot(None),
            SM.agent_id != '',
            SM.agent_id != '-',
        ).distinct().all()
        my_known_agent_ids = {r[0] for r in _my_agent_ids_rows if r[0]}
        _assign_targets = list(set(all_sa_ids) | my_known_agent_ids)
        _override_rows = PlayerAssignment.query.filter(
            or_(
                PlayerAssignment.assigned_sa_id.in_(_assign_targets),
                PlayerAssignment.assigned_agent_id.in_(_assign_targets),
            )
        ).all()
        override_player_ids = {r.player_id for r in _override_rows}
        # Also build a global overrides map (pid → {sa_id, agent_id}) for all
        # players — used below to replace natural sa_id/agent_id on display.
        from app.union_data import get_player_overrides
        overrides_map = get_player_overrides()

        # Get ALL players that currently belong to this SA/Agent.
        # Step 1: "Currently belong" = their most recent upload row has
        # sa_id or agent_id in this SA's hierarchy. This makes each
        # player's full history follow them when they're re-attached
        # to a new SA (matches ClubGG behaviour).
        # exclude_self=sa_id: the viewed agent's own play is Member Detail,
        # not downline activity — shouldn't appear as "his own direct player".
        from app.union_data import get_players_with_current_scope
        current_scope_pids = get_players_with_current_scope(
            all_sa_ids, M=SM, exclude_self=sa_id,
            period_ids=[b['period_id'] for b in archive_buckets] if use_archive else None)
        my_player_id_list = list(current_scope_pids | override_player_ids)

        # Step 2: Sum rows of those players — excluding rows whose club is
        # owned by ANOTHER card on the admin overview. A row in another SA's
        # managed_club, or in an admin-tracked club (OVERVIEW_CLUBS), belongs
        # to that card's totals, not to this SA. Without this carve-out,
        # eliasaf111's POKER GARDEN play (Riko's managed club) would show
        # up on niroha's / Dolar 10's dashboard too.
        # Clubs shown in their own cards (OTHER SAs' managed + OVERVIEW_CLUBS).
        _other_owned_clubs = set(managed_club_names_list)  # start with own (already excluded)
        _clubs_data_co, _ = get_members_hierarchy()
        _c2n_co = {c['club_id']: c['name'] for c in _clubs_data_co}
        for _c in get_managed_clubs_all_cfgs():
            if _c.sa_id == sa_id:
                continue
            _other_owned_clubs.add(_c2n_co.get(_c.managed_club_id) or _c.managed_club_id)
        try:
            from app.routes.admin import OVERVIEW_CLUBS as _OV_CO
            for _, _cid in _OV_CO:
                _nm = _c2n_co.get(_cid)
                if not _nm and SM.query.filter(SM.club == _cid).first():
                    _nm = _cid
                if _nm:
                    _other_owned_clubs.add(_nm)
        except Exception:
            pass

        # Cross-source aware: a date range may cover BOTH the current active
        # cycle (DailyPlayerStats) AND a previously archived cycle
        # (ArchivedPlayerStats). The legacy `SM = one-or-the-other` flag would
        # silently drop the other source — `_stats_union_subquery` UNION-ALLs
        # them so the aggregate covers both. Filters that don't reference
        # `upload_id`/`period_id` are applied to each part before the union.
        # PER-DAY box scope: same predicate as get_agent_totals / agent-view,
        # so a player who split time between two agents lands in EACH agent's
        # dashboard for the days he was under them, and the listed members sum
        # to the card total. Self is excluded here (added back separately).
        _pd_period_ids = ([b['period_id'] for b in archive_buckets]
                          if use_archive else None)
        def _my_players_filter_builder(M):
            from app.union_data import (build_agent_scope_preds,
                                        house_club_claim_preds)
            _pp, _ctx = build_agent_scope_preds(sa_id, M, period_ids=_pd_period_ids)
            _pf = or_(*_pp) if _pp else (M.id < 0)
            flts = [
                _pf,
                M.player_id != sa_id,
                and_(M.role != 'Name Entry', M.role.isnot(None), M.role != ''),
            ]
            if _other_owned_clubs:
                # A house club is "owned elsewhere" — except for the players
                # this box has permanently claimed out of it
                # (`HouseClubClaim`). Without the exemption the claim would
                # reach the card total (get_agent_totals) but not the listed
                # members, and the list would stop summing to the card.
                _claims = house_club_claim_preds(
                    M, set(_ctx['all_ids']) | set(_ctx['known_agent_ids']))
                _not_owned = M.club.notin_(list(_other_owned_clubs))
                flts.append(or_(_not_owned, *_claims) if _claims else _not_owned)
            return flts

        _my_sub = _stats_union_subquery(
            _my_players_filter_builder,
            upload_ids_filter or None,
            archive_buckets or None,
        )
        if _my_sub is None:
            my_players_db = []
        else:
            # Group by (player_id, agent_id) — NOT max(agent_id) — so a player
            # who played through two agents in this box is split into one row
            # per agent with his share (per-row attribution). _split_rows_by_agent
            # folds his no-attribution rows onto his real primary agent and
            # honours manual overrides.
            _raw_pa = db.session.query(
                _my_sub.c.player_id,
                _my_sub.c.agent_id,
                sqlfunc.max(_my_sub.c.nickname),
                sqlfunc.max(_my_sub.c.club),
                sqlfunc.max(_my_sub.c.role),
                sqlfunc.sum(_my_sub.c.pnl),
                sqlfunc.sum(_my_sub.c.rake),
                sqlfunc.sum(_my_sub.c.hands),
            ).group_by(_my_sub.c.player_id, _my_sub.c.agent_id).all()
            _cur_ag = _current_agent_map(
                [r[0] for r in _raw_pa], SM,
                archive_buckets if use_archive else None)
            my_players_db = _split_rows_by_agent(_raw_pa, _cur_ag, overrides_map)

        # Build agent structure from DB data
        # First, get actual sa_id per player (for correct direct player filtering)
        _sa_lookup_filters = [or_(SM.sa_id.in_(all_sa_ids), SM.agent_id.in_(all_sa_ids))]
        if use_archive and archive_buckets:
            _sa_lookup_filters.append(_archive_filter(SM, archive_buckets))
        player_sa_lookup = dict(SM.query.with_entities(
            SM.player_id, sqlfunc.max(SM.sa_id)
        ).filter(*_sa_lookup_filters).group_by(SM.player_id).all())
        # A house-club claim places a player exactly like a manual override
        # does, but lives in its own table, so the lookup above never sees it:
        # a claimed player's own rows carry NO sa/agent at all, which means he
        # is absent here and the child-SA guard below reads that missing entry
        # as "not mine" and drops him. `build_agent_scope_preds` meanwhile DOES
        # count his rows, so the card total included him while no line anywhere
        # showed where the money came from (F@Taxi Driver's 1,443.90 inside
        # Mangisto's 17,952.55). Applied BEFORE the overrides below, so a
        # manual assignment still wins over a claim.
        from app.union_data import get_house_club_claims
        _claim_scope = set(all_sa_ids) | my_known_agent_ids
        claim_agent_map = {}      # pid -> the agent the claim files him under
        for _cl in (get_house_club_claims() or []):
            _c_sa = (_cl.assigned_sa_id or '').strip()
            _c_ag = (_cl.assigned_agent_id or '').strip()
            if _c_sa and (_c_sa in _claim_scope
                          or (_c_ag and _c_ag in _claim_scope)):
                player_sa_lookup[_cl.player_id] = _c_sa
                if _c_ag:
                    claim_agent_map[_cl.player_id] = _c_ag

        # Apply sa overrides to the lookup
        for _pid, _ov in overrides_map.items():
            if _ov.get('sa_id'):
                player_sa_lookup[_pid] = _ov['sa_id']

        has_child_sas = len(child_sa_ids) > 0
        all_my_player_ids = set()
        agents_map = {}  # agent_id -> {nick, members, totals}
        direct_players = []
        for pid, nick, club, ag_id, role, pnl, rake, hands in my_players_db:
            pnl = round(float(pnl or 0), 2)
            rake = round(float(rake or 0), 2)
            hands = int(hands or 0)
            all_my_player_ids.add(pid)
            # Apply agent_id override — if admin attached this player to a specific agent
            _ov = overrides_map.get(pid)
            # A claim names the agent it files the player under — honour it the
            # same way, so he shows as an agent of his own in "הסוכנים שלי"
            # rather than buried in the collapsed direct-players card. An
            # explicit override still wins, so it is applied after this.
            _cl_ag = claim_agent_map.get(pid)
            if _cl_ag:
                ag_id = _cl_ag
            if _ov and _ov.get('agent_id'):
                ag_id = _ov['agent_id']
            _is_overridden = bool(_ov and (_ov.get('sa_id') or _ov.get('agent_id')))
            member = {'player_id': pid, 'nickname': nick, 'role': role or 'Player',
                      'pnl': pnl, 'rake': rake, 'hands': hands,
                      'overridden': _is_overridden}
            actual_sa = player_sa_lookup.get(pid, '')
            # SA filtering only needed when user has child SAs (to prevent duplicates).
            # Overridden players bypass this check — admin explicitly attached them
            # via /admin/lost-players, so their natural sa_id is irrelevant.
            sa_ok = True if (_is_overridden or not has_child_sas) else (actual_sa in known_ids)
            # An OVERRIDDEN player whose (overridden) SA is a CHILD SA belongs to
            # that child SA's card — NOT to our direct My-Agents list. Without
            # this, the override's agent_id surfaces as a standalone direct
            # agent at the parent's level (e.g. an admin attaching JimmJim
            # 5424-5436 to Omaha would make his agent MJordan23 pop up as a
            # direct agent under Riko). The child_sas section renders him.
            if _is_overridden and actual_sa in child_sa_ids:
                sa_ok = False
            if ag_id and ag_id != '-' and ag_id != sa_id and ag_id not in child_sa_ids and sa_ok:
                if ag_id not in agents_map:
                    agents_map[ag_id] = {'id': ag_id, 'nick': ag_id, 'members': [],
                                         'total_pnl': 0, 'total_rake': 0, 'total_hands': 0}
                agents_map[ag_id]['members'].append(member)
                agents_map[ag_id]['total_pnl'] += pnl
                agents_map[ag_id]['total_rake'] += rake
                agents_map[ag_id]['total_hands'] += hands
            elif (not ag_id or ag_id == '-' or ag_id == sa_id) and sa_ok:
                direct_players.append(member)
            # else: belongs to child SA, handled by child_sas section

        # Fetch missing players for agents found in the initial query
        # Only for agents whose sa_id is directly ours (not child SAs - those are handled separately)
        if agents_map:
            # Filter: only agents that belong directly to our SA, not to child SAs
            direct_agent_ids = [ag_id for ag_id in agents_map.keys()
                                if player_sa_lookup.get(ag_id, '') in known_ids]
            if direct_agent_ids:
                _miss_filters = [
                    or_(SM.agent_id.in_(direct_agent_ids), SM.sa_id.in_(direct_agent_ids)),
                    SM.player_id.notin_(list(all_my_player_ids)),
                    and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')
                ]
                # Exclude rows whose sa is under a child SA — those are
                # rendered by the child_sas section below. Without this,
                # an agent who also has rows under a child SA (e.g.
                # Notorius1 under niroha02) gets counted BOTH here in
                # the direct-agents card AND under the child SA's card.
                if child_sa_ids:
                    _miss_filters.append(SM.sa_id.notin_(child_sa_ids))
                if managed_club_names_list:
                    _miss_filters.append(SM.club.notin_(managed_club_names_list))
                if use_archive and archive_period_id:
                    _miss_filters.append(_archive_filter(SM, archive_buckets))
                elif upload_ids_filter:
                    _miss_filters.append(SM.upload_id.in_(upload_ids_filter))
                missing_players = SM.query.with_entities(
                    SM.player_id, sqlfunc.max(SM.nickname),
                    sqlfunc.max(SM.club), sqlfunc.max(SM.agent_id),
                    sqlfunc.max(SM.sa_id),
                    sqlfunc.max(SM.role),
                    sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
                    sqlfunc.sum(SM.hands),
                ).filter(*_miss_filters).group_by(SM.player_id).all()
                for pid, nick, club, ag_id, sa_id_val, role, pnl, rake, hands in missing_players:
                    pnl = round(float(pnl or 0), 2)
                    rake = round(float(rake or 0), 2)
                    hands = int(hands or 0)
                    all_my_player_ids.add(pid)
                    member = {'player_id': pid, 'nickname': nick, 'role': role or 'Player',
                              'pnl': pnl, 'rake': rake, 'hands': hands}
                    target_ag = ag_id if ag_id in agents_map else (sa_id_val if sa_id_val in agents_map else None)
                    if target_ag:
                        agents_map[target_ag]['members'].append(member)
                        agents_map[target_ag]['total_pnl'] += pnl
                        agents_map[target_ag]['total_rake'] += rake
                        agents_map[target_ag]['total_hands'] += hands

        # Adjust PnL by transfers (settlements). Include the SA's own player_id
        # so his own play row reflects transfers where he is the payer/receiver.
        # ONLY on the unfiltered (cumulative) view: MoneyTransfer rows carry no
        # upload/date link, so adding all-time settlements onto a date-scoped
        # P&L inflated the window's number and made it disagree with both the
        # source site (game-only P&L) and this agent's own XLS export, which
        # already skips transfers when a date filter is active. Empty dict when
        # filtered → the loops below add 0, leaving pure in-window game P&L.
        from app.union_data import get_transfer_adjustments
        xfer_adj = get_transfer_adjustments(all_my_player_ids | {sa_id}) if not had_date_filter else {}
        # Apply each player's settlement ONCE. A player split across two agents
        # now appears in more than one member row, so a naive per-row add would
        # double his transfer; _xfer_seen pins it to the first row (direct rows
        # first, then agents).
        _xfer_seen = set()
        for m in direct_players:
            _p = m['player_id']
            if _p not in _xfer_seen:
                m['pnl'] = round(m['pnl'] + xfer_adj.get(_p, 0), 2)
                _xfer_seen.add(_p)
        for ag in agents_map.values():
            ag['total_pnl'] = 0
            for m in ag['members']:
                _p = m['player_id']
                if _p not in _xfer_seen:
                    m['pnl'] = round(m['pnl'] + xfer_adj.get(_p, 0), 2)
                    _xfer_seen.add(_p)
                ag['total_pnl'] += m['pnl']
            ag['total_pnl'] = round(ag['total_pnl'], 2)

        # Cross balances (הצלבות) for the main list: apply the side whose club
        # is among the player's NON-managed in-scope clubs (his managed-club
        # play shows in its own card, adjusted there). Zero-sum with that side.
        from app.union_data import (get_player_crosses as _gpc,
                                     cross_delta_for_clubs as _cdc)
        # Same rule as transfers above: crosses are all-time redistributions
        # with no date link, so skip them on a date-filtered view (empty →
        # the block is skipped and total_pnl stays the pure in-window sum).
        _ml_cross = _gpc(list(all_my_player_ids)) if not had_date_filter else {}
        if _ml_cross:
            _ml_clubs = {}
            if _my_sub is not None:
                for _pid, _cl in db.session.query(
                        _my_sub.c.player_id, _my_sub.c.club).distinct().all():
                    if _cl:
                        _ml_clubs.setdefault(_pid, set()).add(_cl)
            # Apply each player's cross ONCE (a split player spans several rows).
            _cross_seen = set()
            for m in direct_players:
                _p = m['player_id']
                if _p in _cross_seen:
                    continue
                _dd = _cdc(_ml_cross.get(_p), _ml_clubs.get(_p, set()))
                if _dd:
                    m['pnl'] = round(m['pnl'] + _dd, 2)
                _cross_seen.add(_p)
            for ag in agents_map.values():
                for m in ag['members']:
                    _p = m['player_id']
                    if _p in _cross_seen:
                        continue
                    _dd = _cdc(_ml_cross.get(_p), _ml_clubs.get(_p, set()))
                    if _dd:
                        m['pnl'] = round(m['pnl'] + _dd, 2)
                    _cross_seen.add(_p)
                ag['total_pnl'] = round(sum(mm['pnl'] for mm in ag['members']), 2)

        # Money transfers touching this agent's players — surfaced as a
        # visible list on the dashboard (the P&L card already nets them in).
        # Browsing a closed cycle reads that cycle's archived transfers instead
        # of the live ones — the live table was emptied by the reset, so
        # without this the panel would be blank exactly where the history
        # matters most.
        from app.models import MoneyTransfer, ArchivedMoneyTransfer
        _viewing = cycle_view_period()
        _XF = ArchivedMoneyTransfer if _viewing else MoneyTransfer

        # Scope = the WHOLE box, the same set /agent/transfers lets him move
        # money between: his own players, child-SA players, managed-club
        # players, plus the club and sub-agent wallets. Listing only the direct
        # players meant a manager whose box is mostly child SAs (Mangisto,
        # Riko) could make a transfer and then never see it on his dashboard,
        # while a mostly-direct box (Kenny) saw everything. Guarded — a slow or
        # failing scope lookup must not take the dashboard down.
        _panel_ids = set(all_my_player_ids) | {sa_id}
        try:
            from app.union_data import get_agent_scope_predicate
            _sp = get_agent_scope_predicate(sa_id, SM)
            if _sp is not None:
                _panel_ids |= {r[0] for r in SM.query.with_entities(SM.player_id).filter(
                    _sp, and_(SM.role != 'Name Entry', SM.role.isnot(None),
                              SM.role != '')).distinct().all() if r[0]}
        except Exception:
            pass
        _panel_ids |= {f'__club__{c}' for c in (managed_club_names_list or [])}
        _panel_ids |= set(child_sa_ids or [])

        agent_transfers = []
        _pids = list(_panel_ids)
        if _pids:
            _q = _XF.query.filter(
                db.or_(_XF.from_player_id.in_(_pids),
                       _XF.to_player_id.in_(_pids)))
            if _viewing:
                _q = _q.filter(_XF.period_id == _viewing.id)
            _xfers = _q.order_by(_XF.created_at.desc()).all()
            agent_transfers = [{
                'date': t.created_at.strftime('%d/%m/%Y') if t.created_at else '',
                'from_name': t.from_name, 'to_name': t.to_name,
                'amount': round(abs(t.amount), 2),
                'description': t.description or '',
            } for t in _xfers]

        # Add agent's own game stats if not already in members (for agents who also play)
        for ag_id, ag in agents_map.items():
            existing_pids = set(m['player_id'] for m in ag['members'])
            if ag_id not in existing_pids:
                _own_filters = [SM.player_id == ag_id, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
                if managed_club_names_list:
                    _own_filters.append(SM.club.notin_(managed_club_names_list))
                if use_archive and archive_period_id:
                    _own_filters += [_archive_filter(SM, archive_buckets)]
                elif upload_ids_filter:
                    _own_filters.append(SM.upload_id.in_(upload_ids_filter))
                own_stats = SM.query.with_entities(
                    sqlfunc.sum(SM.pnl),
                    sqlfunc.sum(SM.rake),
                    sqlfunc.sum(SM.hands),
                ).filter(*_own_filters).first()
                _ag_xfer = round(xfer_adj.get(ag_id, 0), 2)
                if own_stats and (float(own_stats[0] or 0) != 0 or float(own_stats[1] or 0) != 0 or _ag_xfer != 0):
                    ag_nick = ag.get('nick', ag_id)
                    own_pnl = round(float(own_stats[0] or 0) + _ag_xfer, 2)
                    own_rake = round(float(own_stats[1] or 0), 2)
                    own_hands = int(own_stats[2] or 0)
                    member = {'player_id': ag_id, 'nickname': ag_nick, 'role': 'Player',
                              'pnl': own_pnl, 'rake': own_rake, 'hands': own_hands}
                    ag['members'].insert(0, member)
                    ag['total_pnl'] = round(ag['total_pnl'] + own_pnl, 2)
                    ag['total_rake'] = round(ag['total_rake'] + own_rake, 2)
                    ag['total_hands'] += own_hands

        # Add the SA's own personal play to direct_players so the dashboard
        # list matches the card total (which includes their own rows now
        # that get_agent_totals no longer excludes player_id == uid).
        # Apply the same club-level carve-out as get_agent_totals: rows in
        # clubs owned by other cards (other SAs' managed_clubs OR admin
        # OVERVIEW_CLUBS) belong to those cards, not to this SA's own row.
        _self_existing_pids = set(m['player_id'] for m in direct_players)
        _self_existing_pids |= {m['player_id'] for ag in agents_map.values() for m in ag['members']}
        # Expose to template too — links from "שחקנים ישירים" need to
        # forward the same exclusion to player_detail so the SA's own
        # row drills into a view that mirrors the dashboard's scope.
        self_other_clubs_for_template = []
        if sa_id not in _self_existing_pids:
            # Own managed clubs are INCLUDED here so the SA's own rows in
            # them roll into the direct-players card (e.g. Mangisto San's
            # SPC Un play joins his SPC T play into a single unified row
            # totalling Rake 3,849.20 / PnL -17,182.37). To avoid double-
            # counting, the managed_clubs loop below skips the SA himself
            # when listing the club's players.
            from app.routes.admin import MANAGED_CLUB_PLAYER_ONLY
            _self_other_clubs = set()  # only OTHER SAs' managed + OVERVIEW_CLUBS are excluded below
            _clubs_ov, _ = get_members_hierarchy()
            _c2n_ov = {_c['club_id']: _c['name'] for _c in _clubs_ov}
            # PLAYER_ONLY SAs fold their personal play in registered
            # clubs into the self-row (no separate card). Pre-compute
            # those club names so we can skip excluding them below even
            # when another SA also manages the club (the SA's own row
            # there should still surface).
            _own_player_only_clubs = set()
            if sa_id in MANAGED_CLUB_PLAYER_ONLY:
                for _c in get_managed_clubs_all_cfgs():
                    if _c.sa_id == sa_id:
                        _own_player_only_clubs.add(_c2n_ov.get(_c.managed_club_id) or _c.managed_club_id)
            for _c in get_managed_clubs_all_cfgs():
                _nm = _c2n_ov.get(_c.managed_club_id) or _c.managed_club_id
                if _c.sa_id == sa_id:
                    # Own managed club: handled by its own card iteration
                    # below. PLAYER_ONLY SAs skip the card and fold into
                    # self-row, so don't exclude either way.
                    continue
                # Another SA's managed club. Normally excluded from the
                # self-row. Exception: PLAYER_ONLY SAs whose own
                # SARakeConfig overlaps with this club — keep it
                # claimable via self-row (their personal play in that
                # club surfaces here instead of in a separate card).
                if _nm in _own_player_only_clubs:
                    continue
                _self_other_clubs.add(_nm)
            try:
                from app.routes.admin import OVERVIEW_CLUBS as _OV
                for _, _cid in _OV:
                    _nm = _c2n_ov.get(_cid)
                    if not _nm and SM.query.filter(SM.club == _cid).first():
                        _nm = _cid
                    if _nm:
                        _self_other_clubs.add(_nm)
            except Exception:
                pass
            # A house club the SA's OWN play was permanently claimed out of
            # (`HouseClubClaim`) is no longer owned elsewhere for him: the
            # club side already dropped those rows and his card total counts
            # them, so the self-row must show them or the listed box stops
            # summing to the card.
            from app.union_data import house_clubs_claimed_for
            _self_other_clubs -= house_clubs_claimed_for(
                sa_id, targets=all_sa_ids, M=SM)
            _self_filters = [SM.player_id == sa_id, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
            if _self_other_clubs:
                _self_filters.append(SM.club.notin_(list(_self_other_clubs)))
            if use_archive and archive_period_id:
                _self_filters += [_archive_filter(SM, archive_buckets)]
            elif upload_ids_filter:
                _self_filters.append(SM.upload_id.in_(upload_ids_filter))
            _self_row = SM.query.with_entities(
                sqlfunc.max(SM.nickname),
                sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake), sqlfunc.sum(SM.hands),
            ).filter(*_self_filters).first()
            _self_play_pnl = float(_self_row[1] or 0) if _self_row else 0.0
            _self_play_rake = float(_self_row[2] or 0) if _self_row else 0.0
            _self_xfer = round(xfer_adj.get(sa_id, 0), 2)
            # Show the self-row when the SA has own play OR a personal transfer
            # (e.g. a manager who received/paid a settlement). Without the
            # transfer trigger, a manager with no play row of their own would be
            # missing here while their card total (get_agent_totals) already
            # folds the transfer in — the box list wouldn't reconcile with the
            # card, so a manager couldn't see WHERE the amount came from.
            if _self_play_pnl != 0 or _self_play_rake != 0 or _self_xfer != 0:
                _own_pnl = round(_self_play_pnl + _self_xfer, 2)
                _own_rake = round(_self_play_rake, 2)
                _own_hands = int(_self_row[3] or 0) if _self_row else 0
                _own_nick = (_self_row[0] if _self_row and _self_row[0] else None) \
                    or SM.query.with_entities(sqlfunc.max(SM.nickname)).filter(
                        SM.player_id == sa_id).scalar() or sa_id
                direct_players.insert(0, {
                    'player_id': sa_id, 'nickname': _own_nick,
                    'role': 'Super Agent', 'pnl': _own_pnl, 'rake': _own_rake,
                    'hands': _own_hands, 'overridden': False,
                })
                self_other_clubs_for_template = sorted(_self_other_clubs)

        # Fetch missing agents and players for child_sas from DB
        for cs in child_sas:
            sa_id_val = cs.get('sa_id')
            if sa_id_val:
                existing_agent_ids = set(cs.get('agents', {}).keys())
                # Find agents in DB that are missing from Excel
                _cs_filters = [SM.sa_id == sa_id_val, SM.agent_id != '', SM.agent_id != '-', SM.agent_id != sa_id_val]
                if use_archive and archive_period_id:
                    _cs_filters += [_archive_filter(SM, archive_buckets)]
                elif upload_ids_filter:
                    _cs_filters.append(SM.upload_id.in_(upload_ids_filter))
                db_agents = SM.query.with_entities(sqlfunc.distinct(SM.agent_id)).filter(*_cs_filters).all()
                all_nicks_map = dict(SM.query.with_entities(
                    SM.player_id, sqlfunc.max(SM.nickname)
                ).group_by(SM.player_id).all())
                for (ag_id_db,) in db_agents:
                    if ag_id_db not in existing_agent_ids:
                        ag_nick = all_nicks_map.get(ag_id_db, ag_id_db)
                        cs['agents'][ag_id_db] = {'id': ag_id_db, 'nick': ag_nick, 'members': [],
                                                   'total_pnl': 0, 'total_rake': 0, 'total_hands': 0}

        for cs in child_sas:
            for ag_id, ag in cs.get('agents', {}).items():
                existing_pids = set(m['player_id'] for m in ag.get('members', []))
                _mem_filters = [SM.agent_id == ag_id, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
                if existing_pids:
                    _mem_filters.append(SM.player_id.notin_(list(existing_pids)))
                if managed_club_names_list:
                    _mem_filters.append(SM.club.notin_(managed_club_names_list))
                if use_archive and archive_period_id:
                    _mem_filters += [_archive_filter(SM, archive_buckets)]
                elif upload_ids_filter:
                    _mem_filters.append(SM.upload_id.in_(upload_ids_filter))
                db_members = SM.query.with_entities(
                    SM.player_id, sqlfunc.max(SM.nickname),
                    sqlfunc.max(SM.role),
                    sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
                    sqlfunc.sum(SM.hands),
                ).filter(*_mem_filters).group_by(SM.player_id).all()
                for pid, nick, role, pnl, rake, hands in db_members:
                    ag['members'].append({
                        'player_id': pid, 'nickname': nick, 'role': role or 'Player',
                        'pnl': round(float(pnl or 0), 2),
                        'rake': round(float(rake or 0), 2),
                        'hands': int(hands or 0),
                    })
            # Also check direct players under SA
            sa_id_val = cs.get('sa_id')
            if sa_id_val:
                existing_direct_pids = set(m['player_id'] for m in cs.get('direct', []))
                existing_agent_pids = set()
                for ag in cs.get('agents', {}).values():
                    for m in ag.get('members', []):
                        existing_agent_pids.add(m['player_id'])
                all_existing = existing_direct_pids | existing_agent_pids | {sa_id_val}
                _dir_filters = [SM.sa_id == sa_id_val, SM.agent_id.in_(['', '-']),
                                SM.player_id.notin_(list(all_existing)), and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
                if managed_club_names_list:
                    _dir_filters.append(SM.club.notin_(managed_club_names_list))
                if use_archive and archive_period_id:
                    _dir_filters += [_archive_filter(SM, archive_buckets)]
                elif upload_ids_filter:
                    _dir_filters.append(SM.upload_id.in_(upload_ids_filter))
                db_direct = SM.query.with_entities(
                    SM.player_id, sqlfunc.max(SM.nickname),
                    sqlfunc.max(SM.role),
                    sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
                    sqlfunc.sum(SM.hands),
                ).filter(*_dir_filters).group_by(SM.player_id).all()
                for pid, nick, role, pnl, rake, hands in db_direct:
                    cs['direct'].append({
                        'player_id': pid, 'nickname': nick, 'role': role or 'Player',
                        'pnl': round(float(pnl or 0), 2),
                        'rake': round(float(rake or 0), 2),
                        'hands': int(hands or 0),
                    })

        # Add child SA's own game stats as a direct player (if they also play)
        for cs in child_sas:
            sa_id_val = cs.get('sa_id')
            if sa_id_val:
                existing_pids = set(m['player_id'] for m in cs.get('direct', []))
                for ag in cs.get('agents', {}).values():
                    for m in ag.get('members', []):
                        existing_pids.add(m['player_id'])
                if sa_id_val not in existing_pids:
                    _csa_filters = [SM.player_id == sa_id_val, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
                    if managed_club_names_list:
                        _csa_filters.append(SM.club.notin_(managed_club_names_list))
                    if use_archive and archive_period_id:
                        _csa_filters += [_archive_filter(SM, archive_buckets)]
                    elif upload_ids_filter:
                        _csa_filters.append(SM.upload_id.in_(upload_ids_filter))
                    sa_own = SM.query.with_entities(
                        sqlfunc.max(SM.nickname),
                        sqlfunc.sum(SM.pnl),
                        sqlfunc.sum(SM.rake),
                        sqlfunc.sum(SM.hands),
                    ).filter(*_csa_filters).first()
                    if sa_own and (float(sa_own[1] or 0) != 0 or float(sa_own[2] or 0) != 0):
                        cs['direct'].insert(0, {
                            'player_id': sa_id_val,
                            'nickname': sa_own[0] or sa_id_val,
                            'role': 'Player',
                            'pnl': round(float(sa_own[1] or 0), 2),
                            'rake': round(float(sa_own[2] or 0), 2),
                            'hands': int(sa_own[3] or 0),
                        })

        # Override ALL child_sas data with cumulative DB data (after missing players added).
        # Attribution uses CURRENT-assignment scope: only players whose latest
        # upload row points at this child SA are counted here, and then we
        # sum ALL of each player's rows (full history follows them).
        from app.union_data import get_cumulative_stats
        all_child_player_ids = set()
        for cs in child_sas:
            for m in cs.get('direct', []):
                all_child_player_ids.add(m['player_id'])
            for ag in cs.get('agents', {}).values():
                for m in ag.get('members', []):
                    all_child_player_ids.add(m['player_id'])
        for cs in child_sas:
            cs_sa = cs.get('sa_id')
            # Current-assignment scope: players whose LATEST sa_id/agent_id
            # is this child SA. The child SA's own play is included — it's
            # already surfaced as a direct member by the block above, and
            # keeping it in-scope here ensures the card total matches the
            # export (otherwise Mamtakk's own -401.98/895.61 is missing).
            # Sub-SAs below this child are included too: boxes are drawn for
            # direct children only, so without this a grandchild's players
            # (e.g. niroha02 under niroha27) appear in no box at all while
            # still counting in the parent's total.
            from app.union_data import get_sa_descendants
            cs_scope_ids = ([cs_sa] + get_sa_descendants(cs_sa)) if cs_sa else []
            cs_current_pids = get_players_with_current_scope(
                cs_scope_ids, M=SM,
                period_ids=[b['period_id'] for b in archive_buckets] if use_archive else None) if cs_sa else set()
            # Union with Excel-discovered / previously-known pids so nothing
            # silently vanishes, but drop anyone whose current SA is no
            # longer this one (they've been moved elsewhere).
            cs_player_ids = set()
            for m in cs.get('direct', []):
                cs_player_ids.add(m['player_id'])
            for ag in cs.get('agents', {}).values():
                for m in ag.get('members', []):
                    cs_player_ids.add(m['player_id'])
            cs_player_ids = (cs_player_ids | cs_current_pids) & (
                cs_current_pids if cs_current_pids else cs_player_ids)
            # Sum ALL rows per player (no per-row sa_id restriction).
            cumul_cs = {}
            # Same rows, split by the row's own agent_id, so a player who
            # genuinely played under two agents in the cycle shows his rake
            # UNDER EACH agent instead of his full total being repeated in
            # every agent group — that repetition double-counted the box total
            # (e.g. vandam under Dolar 10 AND Negranoss inflated niroha's box
            # by his full 1,869). Bucket key matches the display grouping:
            # a real agent_id, or '(direct)' for no-agent / own-SA rows.
            per_agent_cs = {}
            if cs_player_ids and cs_sa:
                _cumul_filters = [SM.player_id.in_(list(cs_player_ids)),
                                  and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
                if managed_club_names_list:
                    _cumul_filters.append(SM.club.notin_(managed_club_names_list))
                if use_archive and archive_period_id:
                    _cumul_filters += [_archive_filter(SM, archive_buckets)]
                elif upload_ids_filter:
                    _cumul_filters.append(SM.upload_id.in_(upload_ids_filter))
                sa_stats = SM.query.with_entities(
                    SM.player_id,
                    sqlfunc.sum(SM.pnl),
                    sqlfunc.sum(SM.rake),
                    sqlfunc.sum(SM.hands),
                ).filter(*_cumul_filters).group_by(SM.player_id).all()
                for pid, pnl, rake, hands in sa_stats:
                    cumul_cs[pid] = {'pnl': round(float(pnl or 0), 2),
                                     'rake': round(float(rake or 0), 2),
                                     'hands': int(hands or 0)}
                pa_stats = SM.query.with_entities(
                    SM.player_id, SM.agent_id, SM.sa_id,
                    sqlfunc.sum(SM.pnl),
                    sqlfunc.sum(SM.rake),
                    sqlfunc.sum(SM.hands),
                ).filter(*_cumul_filters).group_by(
                    SM.player_id, SM.agent_id, SM.sa_id).all()
                for pid, ag, sa, pnl, rake, hands in pa_stats:
                    # Bucket key must match the display grouping: a real agent
                    # → agent_id; else a player sitting directly under a
                    # descendant SA (its own sub-group in the box) → that
                    # sa_id; else the box owner's own direct list → '(direct)'.
                    # Without the sa_id fallback, rows with no agent under a
                    # sub-SA (e.g. kasper2007's direct players) landed in
                    # '(direct)' and showed 0 under their sub-SA group.
                    if ag and ag not in ('', '-') and ag != cs_sa:
                        bucket = ag
                    elif sa and sa not in ('', '-') and sa != cs_sa:
                        bucket = sa
                    else:
                        bucket = '(direct)'
                    d = per_agent_cs.setdefault(pid, {}).setdefault(
                        bucket, {'pnl': 0.0, 'rake': 0.0, 'hands': 0})
                    d['pnl'] += float(pnl or 0)
                    d['rake'] += float(rake or 0)
                    d['hands'] += int(hands or 0)

            # Ensure any player in current scope but not yet in cs['direct']
            # or cs['agents'] is added as a direct member so they appear in
            # the display and in the totals.
            _displayed_pids = set(m['player_id'] for m in cs.get('direct', []))
            for ag in cs.get('agents', {}).values():
                for m in ag.get('members', []):
                    _displayed_pids.add(m['player_id'])
            _missing_from_display = cs_player_ids - _displayed_pids
            if _missing_from_display:
                # Override agent_ids of the missing players — so an agent
                # moved here via an override keeps its own agent row (and we
                # have its nickname for the card label).
                _ov_agent_ids = [ (overrides_map.get(_p) or {}).get('agent_id')
                                  for _p in _missing_from_display ]
                _ov_agent_ids = [a for a in _ov_agent_ids if a and a not in ('', '-')]
                _nick_lookup = list(_missing_from_display) + cs_scope_ids + _ov_agent_ids
                _nicks_map = dict(SM.query.with_entities(
                    SM.player_id, sqlfunc.max(SM.nickname)
                ).filter(SM.player_id.in_(_nick_lookup)
                ).group_by(SM.player_id).all())
                # A player belonging to a sub-SA below this child gets its
                # own labelled group rather than being flattened into the
                # child's direct list — otherwise niroha02's players read as
                # niroha27's own, and the two can never be told apart if
                # their rake percentages ever diverge.
                _owner_of = {}
                for _desc in get_sa_descendants(cs_sa):
                    for _p in (get_players_with_current_scope(
                            [_desc], M=SM,
                            period_ids=[b['period_id'] for b in archive_buckets]
                            if use_archive else None) or set()):
                        _owner_of.setdefault(_p, _desc)
                for _mpid in _missing_from_display:
                    _row = {
                        'player_id': _mpid,
                        'nickname': _nicks_map.get(_mpid, _mpid),
                        'role': 'Player',
                        'pnl': 0, 'rake': 0, 'hands': 0,
                    }
                    # A player relocated here by an explicit override that
                    # names an agent keeps its agent row: group it under that
                    # agent's card (created if needed) instead of flattening
                    # it into the child SA's direct list. This is what lets a
                    # regular agent moved under this child SA show as an agent
                    # row with its player, matching the child SA's own view.
                    _ov_ag = (overrides_map.get(_mpid) or {}).get('agent_id') or ''
                    _owner = _owner_of.get(_mpid)
                    if _ov_ag and _ov_ag not in ('', '-') and _ov_ag != cs_sa:
                        _grp = cs.setdefault('agents', {}).setdefault(
                            _ov_ag, {'nick': _nicks_map.get(_ov_ag, _ov_ag),
                                     'members': []})
                        _grp['members'].append(_row)
                    elif _owner and _owner != cs_sa:
                        _grp = cs.setdefault('agents', {}).setdefault(
                            _owner, {'nick': _nicks_map.get(_owner, _owner),
                                     'members': []})
                        _grp['members'].append(_row)
                    else:
                        cs.setdefault('direct', []).append(_row)

            # Drop players whose current SA is no longer this child SA from
            # cs['direct'] and cs['agents'] (they've been moved elsewhere).
            # Then fill actual numbers from cumul_cs. When a date filter is
            # active, players without data in the filtered range are dropped
            # from the display.
            cs_rake = cs_pnl = cs_hands = 0.0
            _kept_cumul_pids = set()   # DB-backed players — counted ONCE below
            # Distinct display buckets each player occupies (direct + each
            # agent group). A player shown in a SINGLE bucket carries his full
            # cumulative total on that line; one split across several agents
            # carries each line's own agent share. Either way the visible lines
            # sum back to the box total (no double-count, nothing hidden).
            _disp_buckets = {}
            for _m in cs.get('direct', []):
                _disp_buckets.setdefault(_m['player_id'], set()).add('(direct)')
            for _agk, _ag in cs.get('agents', {}).items():
                for _m in _ag.get('members', []):
                    _disp_buckets.setdefault(_m['player_id'], set()).add(_agk)

            def _line_share(pid, bucket_key, c):
                if len(_disp_buckets.get(pid, ())) <= 1:
                    return c  # sole line for this player → his full total
                return per_agent_cs.get(pid, {}).get(
                    bucket_key, {'pnl': 0.0, 'rake': 0.0, 'hands': 0})

            _seen_direct = set()       # de-dupe repeated direct rows (e.g. the
                                       # SA's own self-row inserted twice)
            direct_kept = []
            for m in cs.get('direct', []):
                if cs_current_pids and m['player_id'] not in cs_player_ids:
                    continue  # moved to another SA
                if m['player_id'] in _seen_direct:
                    continue  # already shown as a direct line
                _seen_direct.add(m['player_id'])
                c = cumul_cs.get(m['player_id'])
                if c:
                    # Direct line: full total when this is the player's only
                    # line, else just his no-agent share (his agent rows show
                    # under their own groups) — so the box lines reconcile.
                    d = _line_share(m['player_id'], '(direct)', c)
                    m['pnl'] = round(d['pnl'], 2)
                    m['rake'] = round(d['rake'], 2)
                    m['hands'] = int(d.get('hands', 0))
                    direct_kept.append(m)
                    _kept_cumul_pids.add(m['player_id'])
                elif not had_date_filter:
                    direct_kept.append(m)
                    # Excel-only player (no DB rows): keep prior contribution.
                    cs_rake += m.get('rake', 0)
                    cs_pnl += m.get('pnl', 0)
                    cs_hands += m.get('hands', 0)
                # else: filtered view and player has no data in range → drop
            cs['direct'] = direct_kept
            for ag_id_key, ag in list(cs.get('agents', {}).items()):
                ag_r = ag_p = ag_h = 0.0
                members_kept = []
                _seen_ag = set()   # de-dupe repeated rows within this agent
                for m in ag.get('members', []):
                    if m['player_id'] in _seen_ag:
                        continue
                    _seen_ag.add(m['player_id'])
                    c = cumul_cs.get(m['player_id'])
                    if c:
                        # Agent line: full total when this is the player's only
                        # line, else just his share under THIS agent (never his
                        # full total repeated) — what had double-counted the box.
                        d = _line_share(m['player_id'], ag_id_key, c)
                        m['pnl'] = round(d['pnl'], 2)
                        m['rake'] = round(d['rake'], 2)
                        m['hands'] = int(d.get('hands', 0))
                        members_kept.append(m)
                        _kept_cumul_pids.add(m['player_id'])
                        ag_r += m['rake']; ag_p += m['pnl']; ag_h += m['hands']
                    elif not had_date_filter:
                        members_kept.append(m)
                        ag_r += m.get('rake', 0)
                        ag_p += m.get('pnl', 0)
                        ag_h += m.get('hands', 0)
                    # else: drop in filtered view
                ag['members'] = members_kept
                ag['total_rake'] = round(ag_r, 2)
                ag['total_pnl'] = round(ag_p, 2)
                ag['total_hands'] = int(ag_h)
                # Drop empty sub-agents when filtered
                if had_date_filter and not members_kept:
                    cs['agents'].pop(ag_id_key, None)
            # Box total counts each DB-backed player exactly ONCE (his full
            # cumulative rake), independent of how many agent groups he is
            # displayed in — so the box reconciles with the overview card.
            # Excel-only players (added above) are already folded into cs_rake.
            cs_rake += sum(cumul_cs[p]['rake'] for p in _kept_cumul_pids)
            cs_pnl += sum(cumul_cs[p]['pnl'] for p in _kept_cumul_pids)
            cs_hands += sum(cumul_cs[p].get('hands', 0) for p in _kept_cumul_pids)
            cs['total_rake'] = round(cs_rake, 2)
            cs['total_pnl'] = round(cs_pnl, 2)
            cs['total_hands'] = int(cs_hands)

        # Drop child SAs that have no players at all in the filtered range
        if had_date_filter:
            child_sas = [cs for cs in child_sas
                         if cs.get('direct') or cs.get('agents')]

        # Child-SA cards must use the SAME per-day unified scope as their
        # standalone card — both the card total and per-player member values.
        # Otherwise a player split across two SAs (moved agents mid-cycle)
        # counts his FULL cross-SA total here (cumul_cs above) instead of only
        # his days under this child SA. Current-cycle view only.
        if not use_archive:
            from app.union_data import (build_agent_scope_preds as _basp_cs,
                                        get_agent_totals as _gat_cs)
            from app.models import DailyPlayerStats as _DPS
            for cs in child_sas:
                _csid = cs.get('sa_id')
                if not _csid:
                    continue
                _ppcs, _ = _basp_cs(_csid, _DPS)
                _pfcs = or_(*_ppcs) if _ppcs else (_DPS.id < 0)
                _pdm = {r[0]: {'pnl': float(r[1] or 0), 'rake': float(r[2] or 0),
                               'hands': int(r[3] or 0)}
                        for r in _DPS.query.with_entities(
                            _DPS.player_id, sqlfunc.sum(_DPS.pnl),
                            sqlfunc.sum(_DPS.rake), sqlfunc.sum(_DPS.hands)
                        ).filter(_pfcs, and_(_DPS.role != 'Name Entry',
                            _DPS.role.isnot(None), _DPS.role != '')
                        ).group_by(_DPS.player_id).all()}
                for m in cs.get('direct', []):
                    c = _pdm.get(m['player_id'])
                    if c:
                        m['pnl'], m['rake'], m['hands'] = c['pnl'], c['rake'], c['hands']
                for ag in (cs.get('agents') or {}).values():
                    for m in ag.get('members', []):
                        c = _pdm.get(m['player_id'])
                        if c:
                            m['pnl'], m['rake'], m['hands'] = c['pnl'], c['rake'], c['hands']
                    ag['total_rake'] = round(sum(m.get('rake', 0) for m in ag.get('members', [])), 2)
                    ag['total_pnl'] = round(sum(m.get('pnl', 0) for m in ag.get('members', [])), 2)
                    ag['total_hands'] = int(sum(m.get('hands', 0) for m in ag.get('members', [])))
                _ct = _gat_cs(_csid)
                cs['total_rake'] = _ct['total_rake']
                cs['total_pnl'] = _ct['total_pnl']
                cs['total_hands'] = _ct['total_hands']

        # Find agent nicknames from Excel + DB
        all_nicks_db = dict(SM.query.with_entities(
            SM.player_id, sqlfunc.max(SM.nickname)
        ).group_by(SM.player_id).all())
        for ag_id in agents_map:
            if agents_map[ag_id]['nick'] == ag_id:
                agents_map[ag_id]['nick'] = all_nicks_db.get(ag_id, ag_id)
        for sa in my_sas + child_sas:
            for ag_id, ag in sa.get('agents', {}).items():
                if ag_id in agents_map:
                    agents_map[ag_id]['nick'] = ag['nick']

        # -- Rake split by game type (ring vs MTT) ------------------------
        # mtt_rake_map: tournament rake per player, read from the SAME rows
        # (model + filters) that produced each member's `rake`, so the two
        # decompose the same total. Rows imported before this feature have
        # mtt_rake = 0, which makes every formula below collapse back to
        # today's behaviour (all rake treated as ring).
        _mtt_filters = [and_(SM.role != 'Name Entry', SM.role.isnot(None),
                             SM.role != '')]
        if use_archive and archive_buckets:
            _mtt_filters.append(_archive_filter(SM, archive_buckets))
        elif upload_ids_filter:
            _mtt_filters.append(SM.upload_id.in_(upload_ids_filter))
        try:
            mtt_rake_map = {r[0]: float(r[1] or 0) for r in SM.query.with_entities(
                SM.player_id, sqlfunc.sum(SM.mtt_rake)
            ).filter(*_mtt_filters).group_by(SM.player_id).all()}
        except Exception:
            # Column not migrated yet -> no split anywhere, old behaviour.
            mtt_rake_map = {}

        def _mtt_of(player_id):
            return float(mtt_rake_map.get(player_id, 0) or 0)

        def _mtt_of_members(members):
            return sum(_mtt_of(m.get('player_id')) for m in (members or []))

        def _split_refund(total_rake, mtt_rake, pct, mtt_pct):
            """Rakeback with a separate % for tournament rake.

            mtt_pct is None  -> one percentage on the combined rake (today).
            Otherwise        -> ring at `pct`, MTT at `mtt_pct`. The MTT part
            is clamped into [0, total_rake] so a stale or partial split can
            never produce a refund outside the single-% bounds.
            """
            total_rake = float(total_rake or 0)
            if mtt_pct is None:
                return round(total_rake * pct / 100, 2)
            mtt = max(0.0, min(float(mtt_rake or 0), max(total_rake, 0.0)))
            ring = total_rake - mtt
            return round(ring * pct / 100 + mtt * mtt_pct / 100, 2)

        # Query rake configs for sub-agents
        agent_ids = list(agents_map.keys())
        _agent_rcs = RakeConfig.query.filter(
            RakeConfig.entity_type.in_(['sub_agent', 'agent']),
            RakeConfig.entity_id.in_(agent_ids)).all() if agent_ids else []
        agent_rake_configs = {rc.entity_id: rc.rake_percent for rc in _agent_rcs}
        agent_mtt_configs = {rc.entity_id: rc.mtt_rake_percent for rc in _agent_rcs
                             if rc.mtt_rake_percent is not None}
        for ag_id, ag in agents_map.items():
            pct = agent_rake_configs.get(ag_id, 0)
            mtt_pct = agent_mtt_configs.get(ag_id)
            ag_mtt = _mtt_of_members(ag.get('members'))
            ag['rake_pct'] = pct
            ag['mtt_rake_pct'] = mtt_pct
            ag['mtt_rake'] = round(ag_mtt, 2)
            ag['ring_rake'] = round(max(0.0, float(ag['total_rake'] or 0) - ag_mtt), 2)
            ag['agent_net_rake'] = _split_refund(ag['total_rake'], ag_mtt, pct, mtt_pct)
            ag['sa_keeps'] = round(ag['total_rake'] - ag['agent_net_rake'], 2)

        # Query rake configs for players. Include the SA's own id so his own
        # play (the self-row inserted into direct_players) can carry a player
        # RakeConfig too — e.g. set the box owner to 100% refund on his own
        # rake without affecting anyone else in the box.
        all_player_ids_list = list(all_my_player_ids | {sa_id})
        _player_rcs = RakeConfig.query.filter(
            RakeConfig.entity_type == 'player',
            RakeConfig.entity_id.in_(all_player_ids_list)).all() if all_player_ids_list else []
        player_rake_configs = {rc.entity_id: rc.rake_percent for rc in _player_rcs}
        player_mtt_configs = {rc.entity_id: rc.mtt_rake_percent for rc in _player_rcs
                              if rc.mtt_rake_percent is not None}
        players_with_rake = []
        for m in direct_players:
            pct = player_rake_configs.get(m['player_id'], 0)
            if pct:
                # kenny777 ONLY: the box owner's OWN self-row is kept by him,
                # not refunded out — so refund = 0, his "שלי" = his full rake,
                # and it does NOT reduce "נשאר לי".
                _self_kept = (m['player_id'] == sa_id and sa_id == '7526-3392')
                _mtt_pct = player_mtt_configs.get(m['player_id'])
                _pm = _mtt_of(m['player_id'])
                refund = 0.0 if _self_kept else _split_refund(
                    m['rake'], _pm, pct, _mtt_pct)
                players_with_rake.append({'nick': m['nickname'], 'rake_pct': pct,
                                          'player_id': m['player_id'],
                                          'mtt_rake_pct': _mtt_pct,
                                          'mtt_rake': round(_pm, 2),
                                          'total_rake': m['rake'], 'refund': refund,
                                          'self_kept': _self_kept})
        for ag in agents_map.values():
            for m in ag['members']:
                pct = player_rake_configs.get(m['player_id'], 0)
                if pct:
                    _mtt_pct = player_mtt_configs.get(m['player_id'])
                    _pm = _mtt_of(m['player_id'])
                    refund = _split_refund(m['rake'], _pm, pct, _mtt_pct)
                    # Nested under an agent: this player's rake is already inside
                    # the agent's total_rake, and his refund is already deducted
                    # from the agent's cut (see _player_refunds_in). The SA keeps
                    # nothing extra from this row — it's shown only so the refund
                    # is tracked for payout. Mark it so it doesn't inflate the
                    # SA's "שלי"/"נשאר לי" (its rake would otherwise double-count).
                    players_with_rake.append({'nick': m['nickname'], 'rake_pct': pct,
                                              'player_id': m['player_id'],
                                              'mtt_rake_pct': _mtt_pct,
                                              'mtt_rake': round(_pm, 2),
                                              'total_rake': m['rake'], 'refund': refund,
                                              'nested': True, 'under': ag.get('nick')})

        # Combined rake refund list (agents + players + child SAs)
        # For agents / child SAs: refund shown is NET of player refunds that
        # sit in their hierarchy. Those refunds are paid out of the agent's
        # own cut (not the parent SA's), so subtracting keeps the displayed
        # number aligned with what the agent actually pockets — and the sum
        # still equals the parent SA's total liability (no double-count).
        def _player_refunds_in(members):
            s = 0.0
            for m in (members or []):
                p = player_rake_configs.get(m.get('player_id'), 0)
                if not p:
                    continue
                r = m.get('rake')
                if r is None:
                    r = m.get('rake_total', 0)
                s += _split_refund(r, _mtt_of(m.get('player_id')), p,
                                   player_mtt_configs.get(m.get('player_id')))
            return round(s, 2)

        rake_refund_list = []
        for ag_id, ag in agents_map.items():
            if ag.get('rake_pct'):
                gross = ag['agent_net_rake']
                paid_to_players = _player_refunds_in(ag.get('members', []))
                net = round(gross - paid_to_players, 2)
                rake_refund_list.append({
                    'nick': ag['nick'], 'rake_pct': ag['rake_pct'],
                    'player_id': ag_id,
                    'mtt_rake_pct': ag.get('mtt_rake_pct'),
                    'mtt_rake': ag.get('mtt_rake', 0),
                    'ring_rake': ag.get('ring_rake', ag['total_rake']),
                    'total_rake': ag['total_rake'], 'refund': net,
                    'gross': gross, 'paid_to_players': paid_to_players,
                    'type': 'agent',
                })
        for p in players_with_rake:
            rake_refund_list.append({'nick': p['nick'], 'rake_pct': p['rake_pct'],
                                     'player_id': p.get('player_id'),
                                     'mtt_rake_pct': p.get('mtt_rake_pct'),
                                     'mtt_rake': p.get('mtt_rake', 0),
                                     'ring_rake': round(float(p['total_rake'] or 0)
                                                        - float(p.get('mtt_rake') or 0), 2),
                                     'total_rake': p['total_rake'], 'refund': p['refund'],
                                     'self_kept': p.get('self_kept', False),
                                     'nested': p.get('nested', False),
                                     'under': p.get('under'),
                                     'type': 'player'})
        # Child SAs with their own RakeConfig — same net-of-downstream-refunds
        # treatment: collect their direct + agent-member players, deduct any
        # with a player rake config.
        if child_sas:
            _cs_ids = [cs['sa_id'] for cs in child_sas if cs.get('sa_id')]
            _cs_rcs = RakeConfig.query.filter(
                RakeConfig.entity_type.in_(['sub_agent', 'agent']),
                RakeConfig.entity_id.in_(_cs_ids)).all() if _cs_ids else []
            _cs_rake_cfgs = {rc.entity_id: rc.rake_percent for rc in _cs_rcs}
            _cs_mtt_cfgs = {rc.entity_id: rc.mtt_rake_percent for rc in _cs_rcs
                            if rc.mtt_rake_percent is not None}
            for cs in child_sas:
                pct = _cs_rake_cfgs.get(cs.get('sa_id'), 0)
                if not pct:
                    continue
                cs_rake = float(cs.get('total_rake') or 0)
                cs_members = list(cs.get('direct', []) or [])
                for ag in (cs.get('agents') or {}).values():
                    cs_members.extend(ag.get('members', []) or [])
                cs_mtt_pct = _cs_mtt_cfgs.get(cs.get('sa_id'))
                cs_mtt = min(_mtt_of_members(cs_members), max(cs_rake, 0.0))
                gross = _split_refund(cs_rake, cs_mtt, pct, cs_mtt_pct)
                paid_to_players = _player_refunds_in(cs_members)
                net = round(gross - paid_to_players, 2)
                rake_refund_list.append({
                    'nick': cs.get('sa_nick') or cs.get('sa_id'),
                    'rake_pct': pct,
                    'player_id': cs.get('sa_id'),
                    'mtt_rake_pct': cs_mtt_pct,
                    'mtt_rake': round(cs_mtt, 2),
                    'ring_rake': round(max(0.0, cs_rake - cs_mtt), 2),
                    'total_rake': cs_rake,
                    'refund': net,
                    'gross': gross, 'paid_to_players': paid_to_players,
                    'type': 'agent',
                })
        # Any row that reaches a template MUST carry the split keys, so a
        # future append site can't break a page by omitting them.
        # rc_id lets the breakdown page offer an inline edit for rows that
        # actually have a RakeConfig row behind them. The POST re-checks
        # permission and scope — this is only what to draw.
        _rc_ids = {}
        try:
            for _rc in RakeConfig.query.filter(
                    RakeConfig.entity_type.in_(['player', 'sub_agent', 'agent'])).all():
                _rc_ids[(_rc.entity_type, _rc.entity_id)] = _rc.id
        except Exception:
            _rc_ids = {}
        for _r in rake_refund_list:
            _pid = _r.get('player_id')
            if _r.get('type') == 'player':
                _r['rc_id'] = _rc_ids.get(('player', _pid))
            else:
                _r['rc_id'] = (_rc_ids.get(('sub_agent', _pid))
                               or _rc_ids.get(('agent', _pid)))
            _rt = float(_r.get('total_rake') or 0)
            _rm = float(_r.get('mtt_rake') or 0)
            _rm = max(0.0, min(_rm, max(_rt, 0.0)))
            _r['mtt_rake'] = round(_rm, 2)
            _r['ring_rake'] = round(_rt - _rm, 2)
            _r.setdefault('mtt_rake_pct', None)

        total_rake_refund = round(sum(r['refund'] for r in rake_refund_list), 2)

        # Per-row "שלי" — what the SA actually keeps from this row.
        #  - Agent / child-SA rows carry 'gross' (rake × their %). The SA keeps
        #    the remainder of the WHOLE group: total_rake − gross. Using the NET
        #    'refund' here would fold the group's own player-rakebacks back into
        #    the SA's keep (they're paid from the agent's cut, not the SA's),
        #    over-stating it — that was the aladin/Dudi bug.
        #  - Nested player rows are already inside their agent's group, so the SA
        #    keeps nothing extra here (0); the row exists only to track the payout.
        #  - Direct player / self rows: total_rake − refund, as before.
        for r in rake_refund_list:
            if 'gross' in r:
                r['my_keep'] = round(r['total_rake'] - r['gross'], 2)
            elif r.get('nested'):
                r['my_keep'] = 0.0
            else:
                r['my_keep'] = round(r['total_rake'] - r['refund'], 2)

        # kenny777 ONLY: players with no rake config count as 100% kept toward
        # "נשאר לי". Summed straight from the player structures (direct + agent
        # members + child-SA members), so ONLY player rake — never club rake
        # (which lives in the separate club panel). Kenny's own self-row is
        # already configured (100%), so it's excluded here automatically.
        # Build a single SA structure with cumulative data
        total_rake = sum(m['rake'] for m in direct_players) + sum(a['total_rake'] for a in agents_map.values())
        total_pnl = sum(m['pnl'] for m in direct_players) + sum(a['total_pnl'] for a in agents_map.values())
        total_hands = sum(m['hands'] for m in direct_players) + sum(a['total_hands'] for a in agents_map.values())

        # Create a single SA object for template
        my_sa_combined = {
            'sa_id': sa_id, 'sa_nick': current_user.username,
            'club': my_sas[0]['club'] if my_sas else '',
            'agents': agents_map, 'direct': direct_players,
            'total_pnl': total_pnl, 'total_rake': total_rake, 'total_hands': total_hands,
        }
        my_sas = [my_sa_combined]

        # Managed clubs (multiple) - built from cumulative DB data
        rake_cfgs = SARakeConfig.query.filter_by(sa_id=sa_id).filter(SARakeConfig.managed_club_id.isnot(None)).all()
        rake_pct = rake_cfgs[0].rake_percent if rake_cfgs else 0
        managed_clubs = []
        club_net_rake = 0
        club_keeps_pct = 0
        # Net club rake breakdown for the responsible SA — one row per managed
        # club: gross rake, the SA's net (rake × pct/100, same logic as the
        # player/agent refund), and the club's net (the remainder).
        club_rake_refund_list = []
        # PLAYER_ONLY SAs: their SARakeConfig entries don't render as
        # separate cards on their own dashboard — own play folds into
        # the self-row above (see _self_other_clubs handling). Attribution
        # in get_agent_totals' player_only branch still uses these rows,
        # and Mangisto-side exclusion still subtracts the player_id, so
        # the math stays consistent.
        from app.routes.admin import MANAGED_CLUB_PLAYER_ONLY as _PO_SAS
        if sa_id in _PO_SAS:
            rake_cfgs = []
        if rake_cfgs:
            # Get club names from hierarchy (for club_id -> name mapping)
            clubs_data, _ = get_members_hierarchy()
            club_id_to_name = {c['club_id']: c['name'] for c in clubs_data}

            # Dedup SARakeConfig rows that resolve to the same club name
            # (e.g. one row with Excel club_id '985102' and a second row
            # with the literal 'Marmalades' both render as "Marmalades" —
            # keep the first and drop the rest).
            _seen_names = set()
            _deduped_cfgs = []
            for cfg in rake_cfgs:
                nm = club_id_to_name.get(cfg.managed_club_id) or cfg.managed_club_id
                if not nm or nm in _seen_names:
                    continue
                _seen_names.add(nm)
                _deduped_cfgs.append(cfg)
            rake_cfgs = _deduped_cfgs

            for cfg in rake_cfgs:
                # Resolve club name: either via registered club_id, or use
                # the managed_club_id value itself as a literal club name
                # (e.g. "Spc o" has no club_id in the hierarchy).
                club_name = club_id_to_name.get(cfg.managed_club_id) or cfg.managed_club_id
                if not club_name:
                    continue

                # Build ID → nickname map from DB
                all_nicknames = dict(SM.query.with_entities(
                    SM.player_id, sqlfunc.max(SM.nickname)
                ).group_by(SM.player_id).all())

                # Get ALL players in this club from DB — excluding the SA
                # himself by default. His own rows here are attributed to
                # the unified "direct players" card on his dashboard (see
                # _self_other_clubs block above). PLAYER_ONLY SAs flip
                # this: the card is scoped to JUST his own player_id (no
                # other players, no downline), and his row is excluded
                # from the unified self-row instead.
                # Also exclude any PLAYER_ONLY SA's player_id from OTHER
                # SAs' cards on the same club (so the same row doesn't
                # show up twice across two dashboards).
                from app.routes.admin import MANAGED_CLUB_PLAYER_ONLY
                club_filters = [SM.club == club_name, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
                if sa_id in MANAGED_CLUB_PLAYER_ONLY:
                    club_filters.append(SM.player_id == sa_id)
                else:
                    _exclude_pids = [sa_id] + [
                        _po for _po in MANAGED_CLUB_PLAYER_ONLY if _po != sa_id]
                    club_filters.append(SM.player_id.notin_(_exclude_pids))
                if use_archive and archive_period_id:
                    club_filters += [_archive_filter(SM, archive_buckets)]
                elif upload_ids_filter:
                    club_filters.append(SM.upload_id.in_(upload_ids_filter))
                club_players_db = SM.query.with_entities(
                    SM.player_id,
                    sqlfunc.max(SM.nickname),
                    sqlfunc.max(SM.sa_id),
                    sqlfunc.max(SM.agent_id),
                    sqlfunc.sum(SM.pnl),
                    sqlfunc.sum(SM.rake),
                    # Tournament rake too, so a club on a separate tournament
                    # rate can be split the same way an agent is. Rows uploaded
                    # before the split feature carry mtt_rake = 0.
                    sqlfunc.sum(SM.mtt_rake),
                ).filter(*club_filters
                ).group_by(SM.player_id).all()

                # Cross balances (הצלבות): shift a player's P&L between his
                # clubs. For THIS club, +amount when it's the −side (to_club),
                # −amount when it's the +side (from_club). Zero-sum per player
                # across his clubs; never touches the global wallet.
                from app.union_data import get_player_crosses, cross_delta_for_clubs
                # Skip on a date-filtered view — crosses are all-time and would
                # otherwise pollute the window's club P&L (see the agent-card
                # transfer note above).
                _cx_club = (get_player_crosses([row[0] for row in club_players_db])
                            if not had_date_filter else {})
                club_cross = {pid: cross_delta_for_clubs(cl, club_name)
                              for pid, cl in _cx_club.items()}

                # Wallet settlements (העברות) land on these rows too, so a
                # −400 debtor who pays his 400 reads 0 here instead of −400 —
                # the same way a hierarchy player's row is adjusted above.
                # Applied once per player: anyone already adjusted in the
                # direct/agent lists is skipped, because the adjustment is
                # player-global and a player with rows BOTH inside and
                # outside this club would otherwise be counted twice in the
                # dashboard total (3 such players exist today).
                club_xfer = (get_transfer_adjustments([row[0] for row in club_players_db])
                             if not had_date_filter else {})
                club_xfer = {pid: adj for pid, adj in club_xfer.items()
                             if pid not in all_my_player_ids}

                # Build SA structure from DB data
                club_sas = {}
                no_sa = []
                club_rake = 0
                club_mtt_rake = 0
                club_pnl = 0
                for (pid, nick, sa_id_val, ag_id_val, pnl_val, rake_val,
                     mtt_val) in club_players_db:
                    p = round(float(pnl_val or 0) + club_cross.get(pid, 0)
                              + club_xfer.get(pid, 0), 2)
                    r = round(float(rake_val or 0), 2)
                    club_rake += r
                    club_mtt_rake += float(mtt_val or 0)
                    club_pnl += p
                    member = {'player_id': pid, 'nickname': nick, 'pnl_total': p, 'rake_total': r}

                    if sa_id_val and sa_id_val != '-':
                        if sa_id_val not in club_sas:
                            sa_nick = all_nicknames.get(sa_id_val, sa_id_val)
                            club_sas[sa_id_val] = {'nick': sa_nick, 'id': sa_id_val,
                                                    'agents': {}, 'direct_members': []}
                        sa = club_sas[sa_id_val]
                        if ag_id_val and ag_id_val != '-' and ag_id_val != sa_id_val:
                            if ag_id_val not in sa['agents']:
                                ag_nick = all_nicknames.get(ag_id_val, ag_id_val)
                                sa['agents'][ag_id_val] = {'nick': ag_nick, 'members': []}
                            sa['agents'][ag_id_val]['members'].append(member)
                        else:
                            sa['direct_members'].append(member)
                    else:
                        no_sa.append(member)

                club_rake = round(club_rake, 2)
                club_mtt_rake = round(min(club_mtt_rake, max(club_rake, 0.0)), 2)
                club_pnl = round(club_pnl, 2)

                # Flat list of all members for simple display
                all_club_members = []
                for (pid, nick, sa_id_val, ag_id_val, pnl_val, rake_val,
                     mtt_val) in club_players_db:
                    sa_nick = all_nicknames.get(sa_id_val, sa_id_val) if sa_id_val and sa_id_val != '-' else '-'
                    ag_nick = all_nicknames.get(ag_id_val, ag_id_val) if ag_id_val and ag_id_val != '-' else '-'
                    all_club_members.append({
                        'player_id': pid, 'nickname': nick,
                        'sa_nick': sa_nick, 'agent_nick': ag_nick,
                        'pnl_total': round(float(pnl_val or 0) + club_cross.get(pid, 0)
                                           + club_xfer.get(pid, 0), 2),
                        'rake_total': round(float(rake_val or 0), 2),
                    })
                all_club_members.sort(key=lambda m: m['rake_total'], reverse=True)

                from app.routes.admin import MANAGED_CLUB_DISPLAY_NAMES
                display_name = MANAGED_CLUB_DISPLAY_NAMES.get(
                    (sa_id, cfg.managed_club_id), club_name)
                club_obj = {
                    'name': display_name, 'club_id': cfg.managed_club_id,
                    # real_name = the actual DailyPlayerStats.club value
                    # (display_name may be a friendly override like 'תוספת'
                    # for SPC Un — must NOT leak into ?club= filters).
                    'real_name': club_name,
                    'total_rake': club_rake, 'total_pnl': club_pnl,
                    'super_agents': club_sas, 'no_sa_members': no_sa,
                    'all_members': all_club_members,
                }
                total_rake += club_rake
                total_pnl += club_pnl
                club_rc = RakeConfig.query.filter(RakeConfig.entity_type == 'club', db.or_(RakeConfig.entity_id == cfg.managed_club_id, RakeConfig.entity_name == cfg.managed_club_id)).first()
                keeps_pct = club_rc.rake_percent if club_rc else 0
                # A club may carry its own tournament rate, exactly like an
                # agent: NULL keeps today's behaviour (one rate on everything).
                keeps_mtt_pct = getattr(club_rc, 'mtt_rake_percent', None)
                owner = _agent_rake_amount(club_rake, club_mtt_rake,
                                           keeps_pct, keeps_mtt_pct)
                net = round(club_rake - owner, 2)
                club_net_rake += net
                club_keeps_pct = keeps_pct
                club_rake_refund_list.append({
                    'name': display_name, 'rake_pct': keeps_pct,
                    'mtt_rake_pct': keeps_mtt_pct,
                    'total_rake': club_rake,                      # ברוטו
                    'mtt_rake': club_mtt_rake,                    # מתוכו טורנירים
                    'ring_rake': round(club_rake - club_mtt_rake, 2),
                    'refund': owner,                              # נטו לבעל המועדון
                    'club_net': net,                              # נשאר אצלי
                })
                managed_clubs.append(club_obj)

        # Sort managed clubs by rake (high to low)
        managed_clubs.sort(key=lambda c: c.get('total_rake', 0), reverse=True)

        # Sort agents by rake (high to low)
        agents_sorted = dict(sorted(my_sa_combined['agents'].items(),
                                     key=lambda x: x[1].get('total_rake', 0), reverse=True))
        my_sa_combined['agents'] = agents_sorted

        # Add child SAs totals to overall totals
        child_sas_rake = round(sum(cs.get('total_rake', 0) for cs in child_sas), 2)
        child_sas_pnl = round(sum(cs.get('total_pnl', 0) for cs in child_sas), 2)
        child_sas_hands = sum(cs.get('total_hands', 0) for cs in child_sas)
        total_rake += child_sas_rake
        total_pnl += child_sas_pnl
        total_hands += child_sas_hands

        personal_rake = round(my_sa_combined['total_rake'] + child_sas_rake, 2)
        clubs_total_rake = round(sum(c.get('total_rake', 0) for c in managed_clubs), 2)
        club_rake_refund_total = round(sum(r['refund'] for r in club_rake_refund_list), 2)
        sa_net_rake = round(personal_rake * rake_pct / 100, 2) if rake_pct else 0
        net_rake = round(sa_net_rake + club_net_rake, 2)

        # Summary totals — override with the unified scope-based calculation
        # that /api/report, /agent/reports and /admin/ overview all use.
        # Each row counted ONCE iff it is in the agent's scope
        # (sa_id/agent_id in hierarchy OR club in managed clubs).
        # Breakdown cards (personal/clubs) keep the display-only values above.
        from app.union_data import get_agent_totals as _unified_agent_totals
        _unified = _unified_agent_totals(
            sa_id,
            upload_ids=upload_ids_filter or None,
            archive_period_id=archive_period_id,
            archive_upload_ids=archive_upload_ids or None,
            archive_buckets=archive_buckets or None,
        )
        total_rake = _unified['total_rake']
        total_pnl = _unified['total_pnl']
        total_hands = _unified['total_hands']
        player_count = _unified['player_count']

        # Sync personal_rake (hier-only bucket) with the unified total so
        # dashboard "רייק אישי" matches the admin overview card. personal_rake
        # = total_rake − clubs_total_rake. This replaces the Excel-derived
        # value (which may double-count agent self-rows via Union Member
        # Statistics). clubs_total_rake stays from managed-club iteration.
        personal_rake = round(total_rake - clubs_total_rake, 2)
        sa_net_rake = round(personal_rake * rake_pct / 100, 2) if rake_pct else 0
        net_rake = round(sa_net_rake + club_net_rake, 2)

        # Sort players by PnL:
        #   1. Positives first  (biggest win at top)
        #   2. Negatives second (biggest loss first)
        #   3. Zeros last
        # Members use either 'pnl' (hierarchy path) or 'pnl_total' (managed-club path).
        def _pnl_key(m):
            v = m.get('pnl')
            if v is None:
                v = m.get('pnl_total', 0)
            v = v or 0
            if v > 0:
                return (0, -v)   # positives first, largest first
            if v < 0:
                return (1, v)    # negatives second, most-negative first
            return (2, 0)         # zeros last

        def _sort_by_pnl(lst):
            if lst:
                lst.sort(key=_pnl_key)

        _sort_by_pnl(my_sa_combined.get('direct'))
        for _ag in my_sa_combined.get('agents', {}).values():
            _sort_by_pnl(_ag.get('members'))
        for _cs in child_sas:
            _sort_by_pnl(_cs.get('direct'))
            for _ag in _cs.get('agents', {}).values():
                _sort_by_pnl(_ag.get('members'))
        for _mc in managed_clubs:
            for _sa in _mc.get('super_agents', {}).values():
                _sort_by_pnl(_sa.get('direct_members'))
                for _ag in _sa.get('agents', {}).values():
                    _sort_by_pnl(_ag.get('members'))
            _sort_by_pnl(_mc.get('no_sa_members'))

        # My own rake percentage (if configured as sub_agent or agent)
        my_rake_rc = RakeConfig.query.filter(
            RakeConfig.entity_type.in_(['sub_agent', 'agent']),
            RakeConfig.entity_id == sa_id).first()
        my_rake_pct = my_rake_rc.rake_percent if my_rake_rc else 0
        my_rake_earning = round(personal_rake * my_rake_pct / 100, 2) if my_rake_pct else 0

        # Expense charges for this agent
        expense_charges = ExpenseCharge.query.filter_by(agent_player_id=sa_id).all()
        total_expenses = round(sum(c.charge_amount for c in expense_charges), 2)
        net_rake_after_expenses = round(net_rake - total_expenses, 2)

        hide_personal_breakdown = sa_id in AGENTS_HIDE_PERSONAL_BREAKDOWN
        # Show the net "(X%)" badge when not hiding the breakdown at all, OR
        # for agents explicitly opted into seeing their own percentage.
        show_my_pct = (not hide_personal_breakdown) or (sa_id in AGENTS_SHOW_NET_PCT)

        # Manual rake refunds this agent has entered in the collection table —
        # shown as its own card + drill-down panel on the dashboard.
        from app.models import CollectionCycle, PlayerPayment
        _coll_cycles = CollectionCycle.query.filter_by(owner_id=sa_id).all()
        collection_rake_total = 0.0
        collection_rake_list = []
        if _coll_cycles:
            _cyc_by_id = {c.id: c for c in _coll_cycles}
            for p in PlayerPayment.query.filter(
                    PlayerPayment.cycle_id.in_(list(_cyc_by_id.keys()))).all():
                if p.manual_rake:
                    _cyc = _cyc_by_id.get(p.cycle_id)
                    collection_rake_list.append({
                        'player_id': p.player_id,
                        'nick': p.nickname or p.player_id,
                        'cycle': _cyc.label if _cyc else '',
                        'amount': round(p.manual_rake, 2),
                        'is_paid': p.is_paid,
                    })
            collection_rake_list.sort(key=lambda r: r['amount'], reverse=True)
            collection_rake_total = round(
                sum(r['amount'] for r in collection_rake_list), 2)

        # Mark rake-refund rows whose player was already paid their rake in the
        # collection screen (✓ in the dashboard panel). "Paid" = marked שולם in
        # an open cycle with a rake refund entered.
        _open_cycle_ids = [c.id for c in _coll_cycles if not c.is_closed]
        _paid_rake_pids = set()
        if _open_cycle_ids:
            _paid_rake_pids = {p.player_id for p in PlayerPayment.query.filter(
                PlayerPayment.cycle_id.in_(_open_cycle_ids),
                PlayerPayment.is_paid.is_(True),
                PlayerPayment.manual_rake.isnot(None),
                PlayerPayment.manual_rake != 0).all()}
        for _r in rake_refund_list:
            if _r.get('player_id') and _r.get('player_id') in _paid_rake_pids:
                _r['paid'] = True

        # The per-row "שלי" and the "סה"כ רייק שחקנים" / "נשאר לי אחרי ההחזר"
        # footer in the refund panel. Tried on Mangisto San for two days from
        # 2026-12-01 and KEPT at his request on 2026-12-02, so this is now a
        # plain list of the boxes that get it — no date gate any more.
        _RAKE_EXTRAS_SAS = ('7526-3392',        # kenny777
                            '4406-1298')        # Mangisto San
        _show_rake_extras = sa_id in _RAKE_EXTRAS_SAS

        # ── Under each "My Agents" row that really is on two rates, print the
        #    split as its own line — "קש 60% = 781.21 · טורנירים 40% = 27.60".
        #    The arithmetic is done HERE from the very numbers behind the purple
        #    chip (ring/mtt × the two percentages), so the line cannot contradict
        #    it and the template only prints. Rows with no separate tournament
        #    rate get nothing, which is what keeps the list quiet (the user
        #    picked this density over showing every row). Kept permanently on
        #    2026-12-02; kenny777 was never asked for and is NOT in this list.
        #    The line is inserted between an agent's header and its players
        #    table — see toggleAccordion in agent_dashboard.html, which must
        #    walk past it rather than take the next sibling.
        _AGENT_SPLIT_LINE_SAS = ('4406-1298',)  # Mangisto San
        agent_split_lines = {}
        if sa_id in _AGENT_SPLIT_LINE_SAS:
            for _ag_id, _ag in agents_map.items():
                _ring = float(_ag.get('ring_rake') or 0)
                _m = float(_ag.get('mtt_rake') or 0)
                if _m <= 0.005:
                    continue                      # nothing to split
                _pct = _ag.get('rake_pct') or 0
                _mpct = _ag.get('mtt_rake_pct')
                _via_player = False
                if _mpct is None:
                    # An agent who plays under his own id can carry the split on
                    # his PLAYER row instead (Nike 123). His agent row has no
                    # percentage of its own, so take it from the player config
                    # and say so on the line.
                    _ppct = player_rake_configs.get(_ag_id)
                    _pmpct = player_mtt_configs.get(_ag_id)
                    if _ppct and _pmpct is not None:
                        _pct, _mpct, _via_player = _ppct, _pmpct, True
                if _mpct is None:
                    continue                      # one rate on everything
                _cash_amt = round(_ring * _pct / 100.0, 2)
                _mtt_amt = round(_m * _mpct / 100.0, 2)
                agent_split_lines[_ag_id] = {
                    'ring': round(_ring, 2),
                    'mtt': round(_m, 2),
                    'pct_s': '%g' % float(_pct),
                    'mtt_pct_s': '%g' % float(_mpct),
                    'cash_amt': _cash_amt,
                    'mtt_amt': _mtt_amt,
                    'total': round(_cash_amt + _mtt_amt, 2),
                    'via_player': _via_player,
                }

        # kenny777 ONLY: players with no rake config count as 100% kept toward
        # "נשאר לי". Computed here where total_rake / child_sas / rake_refund_list
        # are all in their FINAL state. Top-down so the agent/sub-agent hierarchy
        # isn't double counted: (all player rake) − (rake already covered by the
        # refund list). all player rake = total_rake (direct + agents, each once)
        # + child-SA totals. For KENNY this is club-free (his self-row is SPC T,
        # not a managed club, and managed-club players are excluded from direct
        # players), so no club rake leaks in. Club rake stays in the club panel.
        # Deliberately still kenny777 ONLY, NOT _show_rake_extras: the sum
        # below is club-free only because of HIS structure. Mangisto San has 12
        # managed clubs and ~15k of club rake, so reusing this formula for him
        # could fold club rake into "נשאר לי". His trial panel therefore shows
        # what he keeps from the rows IN the panel, with the plain footnote.
        unconfigured_player_rake = 0.0
        if sa_id == '7526-3392':
            # All PLAYER rake = direct players + agents (each once) + child-SA
            # totals — summed from the actual structures, NOT total_rake (which
            # also carries ~club rake). Minus what the refund list already
            # covers = the truly-uncovered player rake, counted 100% kept.
            _players_rake = (sum(float(m.get('rake') or 0) for m in direct_players)
                             + sum(float(a.get('total_rake') or 0) for a in agents_map.values())
                             + sum(float(cs.get('total_rake') or 0) for cs in child_sas))
            _covered = sum(float(r.get('total_rake') or 0) for r in rake_refund_list)
            unconfigured_player_rake = round(max(0.0, _players_rake - _covered), 2)

        # Collection "balloon" for the agent dashboard: of everything debtors
        # owe this cycle, how much is already collected (in the agent's pocket)
        # vs still to complete. Pure cash overlay from paid_so_far — never
        # touches the poker/global numbers. Guarded so it can't break the page.
        coll_total_owed = coll_collected = coll_remaining = 0.0
        try:
            _ccyc = _collection_current_cycle(sa_id)
            _clive = _collection_live_rows(sa_id, None, None)
            _cpct, _cmtt = _agent_rake_pcts(sa_id)
            _crows = _collection_cycle_rows(
                _ccyc, _clive, {p.player_id: p for p in _ccyc.payments},
                _cpct, _cmtt)
            _debtors = [r for grp in _crows for r in grp if r['settlement'] < 0]
            coll_total_owed = round(sum(abs(r['settlement']) for r in _debtors), 2)
            coll_collected = round(sum(r['paid_so_far'] for r in _debtors), 2)
            coll_remaining = round(sum(r['remaining_abs'] for r in _debtors), 2)
        except Exception:
            pass

        # TRIAL (Kenny777 hero banner): % change of total_pnl vs the previous
        # closed cycle. Kenny only, whole current cycle only (no date filter),
        # not while browsing an archived cycle. Self-contained + guarded so a
        # failure here can never take the dashboard down.
        kenny_prev_pct = None
        kenny_prev_cmp = None
        if sa_id == '7526-3392' and not selected_dates and not cycle_view_period():
            try:
                from app.models import ArchivePeriod, ArchivedUpload
                _prev = ArchivePeriod.query.order_by(ArchivePeriod.first_date.desc()).first()
                if _prev:
                    _uids = [u.original_id for u in ArchivedUpload.query
                             .filter_by(period_id=_prev.id).all()]
                    if _uids:
                        from app.union_data import get_agent_totals
                        _pp = get_agent_totals(sa_id, archive_buckets=[
                            {'period_id': _prev.id, 'upload_ids': _uids}])
                        _prev_pnl = _pp.get('total_pnl') or 0
                        if _prev_pnl:
                            kenny_prev_pct = round(
                                (total_pnl - _prev_pnl) / abs(_prev_pnl) * 100, 1)
                            # Breakdown behind the % badge: prev vs current per metric.
                            kenny_prev_cmp = {
                                'label': _prev.label,
                                'prev_pnl': round(_prev_pnl, 2),
                                'cur_pnl': round(total_pnl, 2),
                                'prev_rake': round(_pp.get('total_rake') or 0, 2),
                                'cur_rake': round(total_rake, 2),
                                'prev_players': int(_pp.get('player_count') or 0),
                                'cur_players': int(player_count),
                                'prev_hands': int(_pp.get('total_hands') or 0),
                                'cur_hands': int(total_hands),
                            }
            except Exception:
                kenny_prev_pct = None
                kenny_prev_cmp = None

        return render_template(template_override or 'main/agent_dashboard.html',
                               can_edit_mtt=_can_self_serve_mtt()[0],
                               kenny_prev_pct=kenny_prev_pct,
                               kenny_prev_cmp=kenny_prev_cmp,
                               coll_total_owed=coll_total_owed,
                               coll_collected=coll_collected,
                               coll_remaining=coll_remaining,
                               collection_rake_total=collection_rake_total,
                               collection_rake_list=collection_rake_list,
                               my_sas=my_sas, child_sas=child_sas,
                               managed_clubs=managed_clubs,
                               total_rake=total_rake, total_pnl=total_pnl,
                               total_hands=int(total_hands), net_rake=net_rake,
                               personal_rake=personal_rake,
                               clubs_total_rake=clubs_total_rake,
                               net_rake_after_expenses=net_rake_after_expenses,
                               total_expenses=total_expenses,
                               expense_charges=expense_charges,
                               rake_refund_list=rake_refund_list,
                               total_rake_refund=total_rake_refund,
                               unconfigured_player_rake=unconfigured_player_rake,
                               show_rake_extras=_show_rake_extras,
                               agent_split_lines=agent_split_lines,
                               club_rake_refund_list=club_rake_refund_list,
                               club_rake_refund_total=club_rake_refund_total,
                               my_rake_pct=my_rake_pct,
                               my_rake_earning=my_rake_earning,
                               rake_pct=rake_pct, player_count=player_count,
                               club_net_rake=club_net_rake,
                               club_keeps_pct=club_keeps_pct,
                               available_dates=available_dates,
                               selected_dates=picker_dates(selected_dates),
                               view_as_username=view_as_username,
                               self_other_clubs=self_other_clubs_for_template,
                               agent_transfers=agent_transfers,
                               hide_personal_breakdown=hide_personal_breakdown,
                               wa_share_trial=_wa_share_trial_active(),
                               show_my_pct=show_my_pct)

    # Admin preview of any player's dashboard via ?view_player=<player_id>
    _admin_view_player = None
    if (hasattr(current_user, 'role') and current_user.role == 'admin'
            and request.args.get('view_player')):
        _admin_view_player = request.args.get('view_player')

    if (hasattr(current_user, 'role') and current_user.role == 'player' and current_user.player_id) \
            or _admin_view_player:
        from app.union_data import get_cumulative_stats
        from app.models import PlayerSession, MoneyTransfer

        player_id = _admin_view_player if _admin_view_player else current_user.player_id
        cs = get_cumulative_stats([player_id]).get(player_id)
        if cs:
            from app.union_data import get_transfer_adjustments
            xfer_adj = get_transfer_adjustments([player_id])
            cs['pnl'] = round(cs['pnl'] + xfer_adj.get(player_id, 0), 2)
        from app.models import (DailyUpload, DailyPlayerStats,
                                ArchivedPlayerSession, ArchivedUpload,
                                ArchivedPlayerStats)
        # `date` deliberately NOT imported here: it already comes from the
        # module-level import, and importing it inside this function made it a
        # function-local for the WHOLE body — every earlier use then raised
        # UnboundLocalError and 500'd the dashboard.
        from datetime import timedelta
        archive_cutoff = date.today() - timedelta(days=90)

        # Active sessions (since last reset — fresh count drives default stats)
        active_rows = (PlayerSession.query
                       .join(DailyUpload, PlayerSession.upload_id == DailyUpload.id)
                       .add_columns(DailyUpload.upload_date)
                       .filter(PlayerSession.player_id == player_id)
                       .order_by(DailyUpload.upload_date.asc())
                       .all())
        active_sessions = [{'table_name': s.table_name, 'game_type': s.game_type,
                            'blinds': s.blinds or '', 'pnl': round(s.pnl, 2),
                            'date': d.strftime('%Y-%m-%d') if d else '',
                            'source': 'active'}
                           for s, d in active_rows]
        active_dates = sorted({s['date'] for s in active_sessions if s['date']})

        # Archived sessions (last 90 days) — available for calendar filtering, not in default stats
        arc_rows = (ArchivedPlayerSession.query
                    .join(ArchivedUpload,
                          db.and_(ArchivedPlayerSession.upload_id == ArchivedUpload.original_id,
                                  ArchivedPlayerSession.period_id == ArchivedUpload.period_id))
                    .add_columns(ArchivedUpload.upload_date)
                    .filter(ArchivedPlayerSession.player_id == player_id,
                            ArchivedUpload.upload_date >= archive_cutoff)
                    .order_by(ArchivedUpload.upload_date.asc())
                    .all())
        archived_sessions = [{'table_name': s.table_name, 'game_type': s.game_type,
                              'blinds': s.blinds or '', 'pnl': round(s.pnl, 2),
                              'date': d.strftime('%Y-%m-%d') if d else '',
                              'source': 'archived'}
                             for s, d in arc_rows
                             # skip archived dates that also exist in active (avoid double-count after re-upload)
                             if not d or d.strftime('%Y-%m-%d') not in set(active_dates)]

        session_list = active_sessions + archived_sessions
        # Ascending by date so the earliest game of the cycle appears first, latest last
        session_list.sort(key=lambda x: x.get('date', ''))

        # Per-date stats (hands, rake, tournament rake) — needed for calendar
        # filtering of the top cards. mtt is carried per day so the client-side
        # recompute can apply a separate tournament % instead of taking the
        # cash rate on the whole figure.
        active_daily = (DailyPlayerStats.query
                        .join(DailyUpload, DailyPlayerStats.upload_id == DailyUpload.id)
                        .add_columns(DailyUpload.upload_date)
                        .filter(DailyPlayerStats.player_id == player_id)
                        .all())
        daily_stats_map = {}
        for ds, d in active_daily:
            key = d.strftime('%Y-%m-%d') if d else ''
            if not key:
                continue
            cur = daily_stats_map.setdefault(
                key, {'hands': 0, 'rake': 0, 'mtt': 0, 'source': 'active'})
            cur['hands'] += ds.hands or 0
            cur['rake'] += ds.rake or 0
            cur['mtt'] += getattr(ds, 'mtt_rake', 0) or 0

        arc_daily = (ArchivedPlayerStats.query
                     .join(ArchivedUpload,
                           db.and_(ArchivedPlayerStats.upload_id == ArchivedUpload.original_id,
                                   ArchivedPlayerStats.period_id == ArchivedUpload.period_id))
                     .add_columns(ArchivedUpload.upload_date)
                     .filter(ArchivedPlayerStats.player_id == player_id,
                             ArchivedUpload.upload_date >= archive_cutoff)
                     .all())
        for ds, d in arc_daily:
            key = d.strftime('%Y-%m-%d') if d else ''
            if not key or key in daily_stats_map:
                continue
            cur = daily_stats_map.setdefault(
                key, {'hands': 0, 'rake': 0, 'mtt': 0, 'source': 'archived'})
            cur['hands'] += ds.hands or 0
            cur['rake'] += ds.rake or 0
            cur['mtt'] += getattr(ds, 'mtt_rake', 0) or 0

        # Get transfers for this player
        player_transfers = MoneyTransfer.query.filter(
            db.or_(MoneyTransfer.from_player_id == player_id,
                   MoneyTransfer.to_player_id == player_id)
        ).order_by(MoneyTransfer.created_at.desc()).all()
        transfer_rows = []
        for t in player_transfers:
            if t.from_player_id == player_id:
                # Player sent money → balance/P&L goes down.
                transfer_rows.append({'label': f'תשלום ל-{t.to_name}',
                                      'amount': round(-t.amount, 2)})
            else:
                # Player received money → balance/P&L goes up.
                transfer_rows.append({'label': f'קבלת תשלום מ-{t.from_name}',
                                      'amount': round(t.amount, 2)})

        # Check if player has rake refund config
        from app.models import RakeConfig
        player_rc = RakeConfig.query.filter_by(entity_type='player', entity_id=player_id).first()
        rake_refund = None
        rake_refund_mtt_pct = None
        if player_rc and cs:
            # Same split rule as the agent dashboard, so a player and his
            # agent never see two different numbers for the same refund.
            _tot = float(cs.get('rake') or 0)
            _mtt_pct = getattr(player_rc, 'mtt_rake_percent', None)
            rake_refund_mtt_pct = _mtt_pct
            if _mtt_pct is None:
                rake_refund = round(_tot * player_rc.rake_percent / 100, 2)
            else:
                _m = max(0.0, min(float(cs.get('mtt_rake') or 0), max(_tot, 0.0)))
                rake_refund = round((_tot - _m) * player_rc.rake_percent / 100
                                    + _m * _mtt_pct / 100, 2)

        # Build game type stats (default view = active only; calendar filter rebuilds in JS)
        game_stats = {}
        for s in active_sessions:
            gt = s.get('game_type', 'Other') or 'Other'
            if gt not in game_stats:
                game_stats[gt] = {'count': 0, 'pnl': 0, 'wins': 0, 'losses': 0, 'blinds': {}}
            gs = game_stats[gt]
            gs['count'] += 1
            gs['pnl'] = round(gs['pnl'] + s['pnl'], 2)
            if s['pnl'] >= 0:
                gs['wins'] += 1
            else:
                gs['losses'] += 1
            b = s.get('blinds', '-') or '-'
            if b not in gs['blinds']:
                gs['blinds'][b] = {'count': 0, 'pnl': 0, 'wins': 0, 'losses': 0}
            gs['blinds'][b]['count'] += 1
            gs['blinds'][b]['pnl'] = round(gs['blinds'][b]['pnl'] + s['pnl'], 2)
            if s['pnl'] >= 0:
                gs['blinds'][b]['wins'] += 1
            else:
                gs['blinds'][b]['losses'] += 1

        total_sessions = sum(g['count'] for g in game_stats.values())
        total_wins = sum(g['wins'] for g in game_stats.values())
        total_losses = sum(g['losses'] for g in game_stats.values())

        # Manual rake refund the agent entered for this player in collection cycles
        collection_rake = _collection_rake_by_player([player_id]).get(player_id, 0)

        return render_template('main/player_dashboard.html',
                               player=cs or {'nickname': current_user.username, 'club': '-', 'pnl': 0, 'rake': 0, 'hands': 0},
                               viewing_player_id=player_id,
                               sessions=session_list, transfer_rows=transfer_rows,
                               rake_refund=rake_refund,
                               rake_refund_mtt_pct=rake_refund_mtt_pct,
                               collection_rake=collection_rake,
                               rake_refund_pct=(player_rc.rake_percent if player_rc else 0),
                               daily_stats_map=daily_stats_map,
                               active_dates=active_dates,
                               game_stats=game_stats,
                               total_sessions=total_sessions,
                               total_wins=total_wins,
                               total_losses=total_losses)

    transactions = (Transaction.query
                    .filter_by(user_id=current_user.id)
                    .order_by(Transaction.date.desc())
                    .limit(5)
                    .all())

    total_income = db.session.query(func.sum(Transaction.amount)).filter_by(
        user_id=current_user.id, type='income').scalar() or 0

    total_expense = db.session.query(func.sum(Transaction.amount)).filter_by(
        user_id=current_user.id, type='expense').scalar() or 0

    balance = total_income - total_expense

    return render_template('main/dashboard.html',
                           transactions=transactions,
                           total_income=total_income,
                           total_expense=total_expense,
                           balance=balance)


def _resolve_box_viewer():
    """Whose dashboard "box" is being viewed on a box-scoped page.

    Returns (effective_role, effective_id, view_as_username). An admin can
    look at anyone via ?view_as=<player_id>; an agent/club user always gets
    their own. Returns (None, None, None) when the caller has no box —
    the caller should redirect to the dashboard.
    """
    view_as_id = request.args.get('view_as') if current_user.role == 'admin' else None
    if view_as_id:
        # Resolve the impersonated user's actual role so club users render the
        # club branch (not the agent hierarchy branch).
        from app.models import User as _U
        _va_user = _U.query.filter_by(player_id=view_as_id).first()
        effective_role = (_va_user.role if _va_user and _va_user.role in ('agent', 'club')
                          else 'agent')
        return effective_role, view_as_id, (_va_user.username if _va_user else view_as_id)
    if current_user.role in ('agent', 'club') and current_user.player_id:
        return current_user.role, current_user.player_id, None
    return None, None, None


def _club_name_for_id(club_id):
    """Excel club_id → club name, as used on DailyPlayerStats.club."""
    from app.union_data import get_members_hierarchy
    clubs_data, _ = get_members_hierarchy()
    for c in clubs_data:
        if str(c['club_id']) == str(club_id):
            return c['name']
    return None


def _sa_nickname(sa_id):
    """Display name for an SA/agent id. Always read from the live table —
    the archive may not carry the SA's own row."""
    from app.models import DailyPlayerStats
    from sqlalchemy import func as sqlfunc
    row = DailyPlayerStats.query.with_entities(
        sqlfunc.max(DailyPlayerStats.nickname)
    ).filter(DailyPlayerStats.player_id == sa_id).first()
    return (row[0] if row and row[0] else sa_id)


def _box_narrowing(scope_sa_id, scope_club, allowed_sa_ids, allowed_clubs, M):
    """Resolve ?sa_id= / ?club= into an extra clause that narrows a page to
    ONE dashboard box (one child SA, or one managed club).

    Returns (clause, box_label) — both None when nothing was narrowed.

    The requested box must already sit inside the caller's allowed scope
    (`allowed_sa_ids` / `allowed_clubs`), so a crafted URL can only ever
    shrink what the viewer sees, never widen it. Callers either AND this
    clause onto their base scope or — when the narrowed set is provably a
    subset of it — use it on its own.
    """
    from app.models import SAHierarchy
    from sqlalchemy import or_

    if scope_sa_id and scope_sa_id in allowed_sa_ids:
        narrow_ids = {scope_sa_id}
        for h in SAHierarchy.query.filter_by(parent_sa_id=scope_sa_id).all():
            if h.child_sa_id in allowed_sa_ids:
                narrow_ids.add(h.child_sa_id)
        return (or_(M.sa_id.in_(narrow_ids), M.agent_id.in_(narrow_ids)),
                _sa_nickname(scope_sa_id))
    if scope_club and scope_club in allowed_clubs:
        return (M.club == scope_club), scope_club
    return None, None


def _box_scope_preds(sa_id, scope_sa_id=None, scope_club=None, M=None):
    """/top-players scope: the agent's hierarchy ∪ managed clubs, optionally
    narrowed to one box. Returns (preds, box_label) for `or_(*preds)`.

    This is the LOOSER, roster-shaped scope (get_agent_scope) — it answers
    "which players are mine", which is what a top-players list wants. For
    money that has to reconcile with the dashboard card, use
    `build_agent_scope_preds` instead (see agent_daily_pnl).
    """
    from app.models import DailyPlayerStats
    from app.union_data import get_agent_scope
    from sqlalchemy import and_
    if M is None:
        M = DailyPlayerStats

    scope_sa_ids, managed_club_names, po_clubs = get_agent_scope(sa_id)

    narrow, box_label = _box_narrowing(scope_sa_id, scope_club, scope_sa_ids,
                                       managed_club_names, M)
    if narrow is not None:
        return [narrow], box_label

    preds = [M.sa_id.in_(scope_sa_ids), M.agent_id.in_(scope_sa_ids)]
    if managed_club_names:
        preds.append(M.club.in_(managed_club_names))
    if po_clubs:
        preds.append(and_(M.club.in_(po_clubs), M.player_id == sa_id))
    return preds, box_label


@main_bp.route('/top-players')
@login_required
def agent_top_players():
    """Top players page for agent/club users — filtered to their own players.

    Admin can view-as any agent/club with ?view_as=<player_id>. Optional
    ?sa_id=<id> or ?club=<name> narrows the result to a single dashboard
    "box" (one child SA or one managed club); narrowing is intersected with
    the agent's allowed scope so the URL can never widen what the agent
    could otherwise see.
    """
    effective_role, effective_id, view_as_username = _resolve_box_viewer()
    if not effective_role:
        return redirect(url_for('main.dashboard'))

    scope_sa_id = (request.args.get('sa_id') or '').strip() or None
    scope_club = (request.args.get('club') or '').strip() or None

    from app.models import DailyPlayerStats, SAHierarchy, SARakeConfig
    from app.union_data import get_transfer_adjustments
    from sqlalchemy import func as sqlfunc, or_, and_

    all_players = []
    box_label = None  # shown in the page heading when narrowed to one box

    if effective_role == 'agent':
        sa_id = effective_id
        known_ids = {sa_id}

        # Resolve actual SA/Agent ID
        is_sa = DailyPlayerStats.query.filter(DailyPlayerStats.sa_id == sa_id).first() is not None
        is_agent = DailyPlayerStats.query.filter(DailyPlayerStats.agent_id == sa_id).first() is not None
        if not is_sa and not is_agent:
            own_row = DailyPlayerStats.query.filter(DailyPlayerStats.player_id == sa_id).first()
            if own_row:
                role_lower = (own_row.role or '').lower()
                if 'super' in role_lower or role_lower in ('sa',):
                    if own_row.sa_id and own_row.sa_id != '-':
                        known_ids.add(own_row.sa_id)
                elif 'agent' in role_lower:
                    if own_row.agent_id and own_row.agent_id != '-':
                        known_ids.add(own_row.agent_id)
        known_ids.discard('')
        known_ids.discard('-')

        # Child SAs
        child_sa_ids = []
        for kid in known_ids:
            child_sa_ids.extend([h.child_sa_id for h in SAHierarchy.query.filter_by(parent_sa_id=kid).all()])
        all_sa_ids = list(known_ids) + child_sa_ids

        # Get ALL players under this SA hierarchy (including agents/SAs who also play)
        # Step 1: Find all player_ids from any upload
        my_pids = [r[0] for r in DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id
        ).filter(
            or_(DailyPlayerStats.sa_id.in_(all_sa_ids),
                DailyPlayerStats.agent_id.in_(all_sa_ids)),
            and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')
        ).distinct().all()]

        # Also include SA IDs themselves (they may play too)
        for sid in all_sa_ids:
            if sid not in my_pids:
                has_stats = DailyPlayerStats.query.filter(
                    DailyPlayerStats.player_id == sid,
                    and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')
                ).first()
                if has_stats:
                    my_pids.append(sid)

        # Step 2: Single unified-scope aggregation — each row counted ONCE
        # iff it's in this agent's scope (sa_id/agent_id in hierarchy OR
        # club in managed clubs). Same logic used by /api/report and
        # agent_dashboard — prevents cross-channel leakage and double counts.
        # Per-box narrowing (?sa_id= / ?club=) happens inside the helper and
        # is intersected with the allowed scope, so a crafted URL can never
        # widen visibility beyond what this agent could otherwise see.
        scope_preds, box_label = _box_scope_preds(sa_id, scope_sa_id, scope_club)
        players_db = DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id,
            sqlfunc.max(DailyPlayerStats.nickname),
            sqlfunc.max(DailyPlayerStats.club),
            sqlfunc.max(DailyPlayerStats.agent_id),
            sqlfunc.sum(DailyPlayerStats.pnl),
            sqlfunc.sum(DailyPlayerStats.rake),
            sqlfunc.sum(DailyPlayerStats.hands),
        ).filter(
            or_(*scope_preds),
            and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
        ).group_by(DailyPlayerStats.player_id).all()

        # Nickname lookup for agent names
        all_nicks = dict(DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
        ).group_by(DailyPlayerStats.player_id).all())

        xfer_adj = get_transfer_adjustments([p[0] for p in players_db])

        for p in players_db:
            pid, nick, club, ag_id, pnl, rake, hands = p
            pnl = round(float(pnl or 0) + xfer_adj.get(pid, 0), 2)
            rake = round(float(rake or 0), 2)
            hands = int(hands or 0)
            if hands == 0 and pnl == 0:
                continue
            ag_nick = all_nicks.get(ag_id, ag_id) if ag_id and ag_id != '-' and ag_id not in all_sa_ids else ''
            all_players.append({
                'player_id': pid, 'member_id': pid,
                'nickname': nick, 'club': club or '',
                'agent_nick': ag_nick,
                'pnl': pnl, 'pnl_total': pnl,
                'rake': rake, 'rake_total': rake,
                'hands': hands, 'hands_total': hands,
            })

    elif effective_role == 'club':
        # Club user — get all players in managed club
        from app.models import SARakeConfig as SRC2
        club_id = effective_id
        from app.union_data import get_members_hierarchy
        clubs_data, _ = get_members_hierarchy()
        club_name = None
        for c in clubs_data:
            if str(c['club_id']) == str(club_id):
                club_name = c['name']
                break
        if club_name:
            all_nicks = dict(DailyPlayerStats.query.with_entities(
                DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
            ).group_by(DailyPlayerStats.player_id).all())

            club_players_db = DailyPlayerStats.query.with_entities(
                DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname),
                sqlfunc.max(DailyPlayerStats.club), sqlfunc.max(DailyPlayerStats.agent_id),
                sqlfunc.sum(DailyPlayerStats.pnl), sqlfunc.sum(DailyPlayerStats.rake),
                sqlfunc.sum(DailyPlayerStats.hands),
            ).filter(
                DailyPlayerStats.club == club_name,
                and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')
            ).group_by(DailyPlayerStats.player_id).all()

            xfer_adj = get_transfer_adjustments([p[0] for p in club_players_db])

            for p in club_players_db:
                pid, nick, club, ag_id, pnl, rake, hands = p
                pnl = round(float(pnl or 0) + xfer_adj.get(pid, 0), 2)
                rake = round(float(rake or 0), 2)
                hands = int(hands or 0)
                if hands == 0 and pnl == 0:
                    continue
                ag_nick = all_nicks.get(ag_id, ag_id) if ag_id and ag_id != '-' else ''
                all_players.append({
                    'player_id': pid, 'member_id': pid,
                    'nickname': nick, 'club': club or '',
                    'agent_nick': ag_nick,
                    'pnl': pnl, 'pnl_total': pnl,
                    'rake': rake, 'rake_total': rake,
                    'hands': hands, 'hands_total': hands,
                })

    top_winners = [p for p in sorted(all_players, key=lambda x: x['pnl'], reverse=True) if p['pnl'] > 0][:10]
    top_losers = [p for p in sorted(all_players, key=lambda x: x['pnl']) if p['pnl'] < 0][:10]
    top_rake = sorted(all_players, key=lambda x: x['rake'], reverse=True)[:10]
    top_active = sorted(all_players, key=lambda x: x['hands'], reverse=True)[:10]

    # Daily Ring-game top — biggest ring-game winners of a single uploaded
    # day (game_type != 'MTT'), scoped to this agent/club's players. Uses
    # PlayerSession (per-session ring/MTT breakdown) rather than cumulative
    # DailyPlayerStats. A specific day can be picked via ?ring_date=YYYY-MM-DD;
    # defaults to the most recent upload. ring_dates drives the day picker.
    from app.models import DailyUpload, PlayerSession
    from datetime import datetime as _dt
    top_ring = []
    ring_dates = [r[0] for r in DailyUpload.query.with_entities(
        DailyUpload.upload_date).distinct().order_by(
        DailyUpload.upload_date.desc()).all()]
    ring_date = ring_dates[0] if ring_dates else None
    _req_rd = (request.args.get('ring_date') or '').strip()
    if _req_rd:
        try:
            _p = _dt.strptime(_req_rd, '%Y-%m-%d').date()
            if _p in ring_dates:
                ring_date = _p
        except ValueError:
            pass
    # 'winners' (biggest ring profit) or 'losers' (biggest ring loss) tab.
    ring_side = 'losers' if (request.args.get('ring_side') == 'losers') else 'winners'
    scoped_pids = {p['player_id'] for p in all_players}
    if ring_date is not None and scoped_pids:
        latest_ids = [u[0] for u in DailyUpload.query.with_entities(
            DailyUpload.id).filter(DailyUpload.upload_date == ring_date).all()]
        info = {p['player_id']: p for p in all_players}
        _pnl_sum = sqlfunc.sum(PlayerSession.pnl)
        ring_rows = (PlayerSession.query.with_entities(
                PlayerSession.player_id, _pnl_sum)
            .filter(PlayerSession.upload_id.in_(latest_ids),
                    PlayerSession.game_type != 'MTT',
                    PlayerSession.player_id.in_(scoped_pids))
            .group_by(PlayerSession.player_id)
            .having(_pnl_sum < 0 if ring_side == 'losers' else _pnl_sum > 0)
            .order_by(_pnl_sum.asc() if ring_side == 'losers' else _pnl_sum.desc())
            .limit(10).all())
        for pid, rpnl in ring_rows:
            base = info.get(pid, {})
            top_ring.append({
                'player_id': pid, 'member_id': pid,
                'nickname': base.get('nickname', pid),
                'club': base.get('club', ''),
                'agent_nick': base.get('agent_nick', ''),
                'ring_pnl': round(float(rpnl or 0), 2),
            })

    biggest_winner = top_winners[0]['pnl'] if top_winners else 0
    biggest_loser = top_losers[0]['pnl'] if top_losers else 0

    return render_template('main/agent_top_players.html',
                           top_winners=top_winners, top_losers=top_losers,
                           top_rake=top_rake, top_active=top_active,
                           top_ring=top_ring, ring_date=ring_date,
                           ring_dates=ring_dates, ring_side=ring_side,
                           total_players=len(all_players),
                           biggest_winner=biggest_winner,
                           biggest_loser=biggest_loser,
                           box_label=box_label,
                           view_as_username=view_as_username)


HEB_WEEKDAYS = ['שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת', 'ראשון']


def _equity_curve(rows, width=1000, height=200, pad=10):
    """Geometry for the cumulative-box SVG curve.

    Time runs RIGHT → LEFT to match the page direction (and the bar chart):
    the oldest day sits at x=width, the newest at x=0.

    Returns None for fewer than 2 points — a one-point line is not a curve.
    """
    if len(rows) < 2:
        return None
    vals = [r['cumulative'] for r in rows]
    lo, hi = min(vals + [0]), max(vals + [0])
    span = (hi - lo) or 1.0
    n = len(rows)

    def x_of(i):
        return round(width - (i / (n - 1)) * width, 2)

    def y_of(v):
        return round(height - pad - ((v - lo) / span) * (height - 2 * pad), 2)

    pts = [(x_of(i), y_of(v)) for i, v in enumerate(vals)]
    line = 'M ' + ' L '.join('%s,%s' % p for p in pts)
    base = y_of(0)
    area = line + ' L %s,%s L %s,%s Z' % (pts[-1][0], base, pts[0][0], base)
    peak_i = max(range(n), key=lambda i: vals[i])
    trough_i = min(range(n), key=lambda i: vals[i])
    return {
        'line': line, 'area': area,
        'width': width, 'height': height,
        'zero_y': base, 'has_zero': lo < 0 < hi,
        'last': {'x': pts[-1][0], 'y': pts[-1][1], 'value': vals[-1]},
        'peak': {'x': pts[peak_i][0], 'y': pts[peak_i][1], 'value': vals[peak_i],
                 'date': rows[peak_i]['date']},
        'trough': {'x': pts[trough_i][0], 'y': pts[trough_i][1], 'value': vals[trough_i],
                   'date': rows[trough_i]['date']},
        'hi': hi, 'lo': lo,
        'up': vals[-1] >= 0,
    }


# Sunday-first, the way a Hebrew week reads. Python's weekday() is Mon=0.
_WEEK_ORDER = [6, 0, 1, 2, 3, 4, 5]


def _weekday_breakdown(rows):
    """Per weekday: how many days, total box, average box. Bar width is
    relative to the biggest absolute average in the set."""
    buckets = {i: {'n': 0, 'box': 0.0} for i in range(7)}
    for r in rows:
        b = buckets[r['date'].weekday()]
        b['n'] += 1
        b['box'] = round(b['box'] + r['box'], 2)
    out = []
    for wd in _WEEK_ORDER:
        b = buckets[wd]
        avg = round(b['box'] / b['n'], 2) if b['n'] else 0.0
        out.append({'name': HEB_WEEKDAYS[wd], 'days': b['n'],
                    'box': round(b['box'], 2), 'avg': avg})
    peak = max((abs(o['avg']) for o in out), default=0) or 1
    for o in out:
        o['bar_pct'] = round(abs(o['avg']) / peak * 100, 1)
    return out


def _streaks(rows):
    """Longest run of consecutive up days and of down days, in date order."""
    best_up = best_down = cur_up = cur_down = 0
    for r in rows:
        if r['box'] > 0:
            cur_up, cur_down = cur_up + 1, 0
        elif r['box'] < 0:
            cur_down, cur_up = cur_down + 1, 0
        else:
            cur_up = cur_down = 0
        best_up, best_down = max(best_up, cur_up), max(best_down, cur_down)
    total = len(rows)
    ups = sum(1 for r in rows if r['box'] > 0)
    return {'up': best_up, 'down': best_down,
            'win_pct': round(ups / total * 100, 1) if total else 0}


def _daily_game_type_split(preds_for, start, end, live_days):
    """P&L per game type (MTT / NLH / PLO…) for the same box and period.

    P&L ONLY — player_sessions carries no rake column, so this can never add
    up to the box (box = P&L + rake). It answers "where is the swing coming
    from", not "what am I owed".

    Sessions also carry no club, only player_id, so when the page is narrowed
    to one managed club this covers those players' whole play rather than only
    that club's tables. The template says so.
    """
    from app.models import (DailyPlayerStats, DailyUpload, PlayerSession,
                            ArchivedPlayerStats, ArchivedUpload,
                            ArchivedPlayerSession)
    from sqlalchemy import func as sqlfunc, and_

    def _scoped_pids(M, U, join_cond):
        filters, _ = preds_for(M)
        if not filters:
            return set(), []
        date_f = []
        if start:
            date_f.append(U.upload_date >= start)
        if end:
            date_f.append(U.upload_date <= end)
        q = (db.session.query(sqlfunc.distinct(M.player_id))
             .select_from(M).join(U, join_cond)
             .filter(*(filters + date_f +
                       [and_(M.role != 'Name Entry', M.role.isnot(None),
                             M.role != '')])))
        return {r[0] for r in q.all()}, date_f

    live_pids, _ = _scoped_pids(DailyPlayerStats, DailyUpload,
                                DailyPlayerStats.upload_id == DailyUpload.id)
    arc_pids, _ = _scoped_pids(
        ArchivedPlayerStats, ArchivedUpload,
        and_(ArchivedPlayerStats.upload_id == ArchivedUpload.original_id,
             ArchivedPlayerStats.period_id == ArchivedUpload.period_id))

    totals = {}

    def _add(rows):
        for gt, pnl in rows:
            key = (gt or 'Other').strip() or 'Other'
            totals[key] = round(totals.get(key, 0.0) + float(pnl or 0), 2)

    if live_pids:
        f = [PlayerSession.player_id.in_(list(live_pids))]
        if start:
            f.append(DailyUpload.upload_date >= start)
        if end:
            f.append(DailyUpload.upload_date <= end)
        _add(db.session.query(PlayerSession.game_type, sqlfunc.sum(PlayerSession.pnl))
             .select_from(PlayerSession)
             .join(DailyUpload, PlayerSession.upload_id == DailyUpload.id)
             .filter(*f).group_by(PlayerSession.game_type).all())

    if arc_pids:
        # Same re-upload rule as the day rows: an archived date that also
        # exists live is already counted above.
        f = [ArchivedPlayerSession.player_id.in_(list(arc_pids))]
        if live_days:
            f.append(ArchivedUpload.upload_date.notin_(list(live_days)))
        if start:
            f.append(ArchivedUpload.upload_date >= start)
        if end:
            f.append(ArchivedUpload.upload_date <= end)
        _add(db.session.query(ArchivedPlayerSession.game_type,
                              sqlfunc.sum(ArchivedPlayerSession.pnl))
             .select_from(ArchivedPlayerSession)
             .join(ArchivedUpload,
                   and_(ArchivedPlayerSession.upload_id == ArchivedUpload.original_id,
                        ArchivedPlayerSession.period_id == ArchivedUpload.period_id))
             .filter(*f).group_by(ArchivedPlayerSession.game_type).all())

    span = sum(abs(v) for v in totals.values()) or 1
    return sorted(({'game_type': k, 'pnl': v,
                    'share': round(abs(v) / span * 100, 1)}
                   for k, v in totals.items()),
                  key=lambda r: r['pnl'])


@main_bp.route('/daily-pnl')
@login_required
def agent_daily_pnl():
    """Day-by-day P&L of one dashboard "box".

    Same entry points as /top-players — admin views any agent/club with
    ?view_as=<player_id>, and ?sa_id= / ?club= narrow to a single box — but
    aggregated by upload date instead of by player.

    The scope is `build_agent_scope_preds`, i.e. the SAME predicate
    get_agent_totals uses, so the column adds up to the number on the
    dashboard card rather than to the looser top-players roster.

    "קופסה" for a day = P&L + rake, the same formula the collections log
    uses for the cycle box. Rows come from the live table plus the archive;
    an archived date that was later re-uploaded is dropped in favour of the
    live one so a re-upload never double-counts.
    """
    effective_role, effective_id, view_as_username = _resolve_box_viewer()
    if not effective_role:
        return redirect(url_for('main.dashboard'))

    scope_sa_id = (request.args.get('sa_id') or '').strip() or None
    scope_club = (request.args.get('club') or '').strip() or None

    from app.models import (DailyPlayerStats, DailyUpload,
                            ArchivedPlayerStats, ArchivedUpload)
    from app.union_data import build_agent_scope_preds
    from sqlalchemy import func as sqlfunc, or_, and_

    box_label = None

    def _preds_for(M):
        """Scope filter bound to source table M (live or archive).

        Returns (filters, label) — the list is ANDed into the query; None
        means "nothing in scope", which must read as zero rows.

        Each branch reproduces the formula behind the card the user clicked
        from, so the daily column always sums to the number on that card:
          whole box     → build_agent_scope_preds (== get_agent_totals)
          child-SA box  → players currently under that SA (full history),
                          minus the parent's managed clubs — the same
                          current-assignment scope the dashboard applies
          managed club  → row-level `club == name`
          personal box  → the whole box minus the clubs that have a box of
                          their own (matches the dashboard's "רייק אישי")
        """
        if effective_role != 'agent':
            club_name = _club_name_for_id(effective_id)
            if not club_name:
                return None, None
            return [M.club == club_name], club_name

        preds, ctx = build_agent_scope_preds(effective_id, M)
        if not preds:
            return None, None
        managed = ctx['managed_club_names']
        not_managed = [M.club.notin_(managed)] if managed else []
        # The personal box drops only the clubs that get their OWN box on the
        # dashboard. A player-only club never does — those rows are the
        # agent's own play and belong in the personal box, not a club box.
        own_boxes = ctx['exclusive'] + ctx['shared']
        not_own_boxes = [M.club.notin_(own_boxes)] if own_boxes else []

        # A crafted ?sa_id= / ?club= is honoured only when it names a box
        # this viewer already owns — it can shrink the view, never widen it.
        if scope_sa_id and scope_sa_id in ctx['all_ids']:
            label = _sa_nickname(scope_sa_id)
            if scope_sa_id == effective_id:
                return [or_(*preds)] + not_own_boxes, label   # personal box
            from app.union_data import (get_sa_descendants,
                                        get_players_with_current_scope)
            sub_ids = [scope_sa_id] + get_sa_descendants(scope_sa_id)
            pids = get_players_with_current_scope(sub_ids, M=M)
            if not pids:
                return None, label
            return [M.player_id.in_(list(pids))] + not_managed, label
        if scope_club and scope_club in managed:
            return [M.club == scope_club], scope_club
        return [or_(*preds)], None

    def _by_date(M, U, join_cond):
        """(date → totals) for one source, or {} when the scope is empty."""
        filters, label = _preds_for(M)
        if not filters:
            return {}, label
        rows = (db.session.query(
                    U.upload_date,
                    sqlfunc.sum(M.pnl), sqlfunc.sum(M.rake), sqlfunc.sum(M.hands),
                    sqlfunc.count(sqlfunc.distinct(M.player_id)))
                .select_from(M).join(U, join_cond)
                .filter(*(filters + [and_(M.role != 'Name Entry',
                                          M.role.isnot(None), M.role != '')]))
                .group_by(U.upload_date).all())
        out = {}
        for d, pnl, rake, hands, players in rows:
            if d is None:
                continue
            # One date can span several uploaded files (one per club) — the
            # group_by already merged them, but keep the accumulate form so a
            # future multi-source merge stays correct.
            cur = out.setdefault(d, {'pnl': 0.0, 'rake': 0.0, 'hands': 0,
                                     'players': 0})
            cur['pnl'] += float(pnl or 0)
            cur['rake'] += float(rake or 0)
            cur['hands'] += int(hands or 0)
            cur['players'] += int(players or 0)
        return out, label

    live, box_label = _by_date(DailyPlayerStats, DailyUpload,
                               DailyPlayerStats.upload_id == DailyUpload.id)
    archived, _lbl = _by_date(
        ArchivedPlayerStats, ArchivedUpload,
        and_(ArchivedPlayerStats.upload_id == ArchivedUpload.original_id,
             ArchivedPlayerStats.period_id == ArchivedUpload.period_id))
    if box_label is None:
        box_label = _lbl

    merged = {d: dict(v, source='archived') for d, v in archived.items()
              if d not in live}                      # re-upload wins
    merged.update({d: dict(v, source='live') for d, v in live.items()})

    # ── Period picker ──────────────────────────────────────────────────────
    # Cycles come from the archive periods (each is a closed two-week round and
    # already carries its own label) plus the still-open active window.
    from app.models import ArchivePeriod
    from datetime import timedelta as _td
    cycles = [{'key': 'cycle:%d' % p.id, 'label': p.label,
               'start': p.first_date, 'end': p.last_date}
              for p in ArchivePeriod.query.order_by(ArchivePeriod.first_date.desc()).all()]
    active_days = sorted(live)
    if active_days:
        cycles.insert(0, {
            'key': 'cycle:current',
            'label': '%s — %s (נוכחי)' % (active_days[0].strftime('%d/%m/%Y'),
                                          active_days[-1].strftime('%d/%m/%Y')),
            'start': active_days[0], 'end': active_days[-1]})

    all_days = sorted(merged)
    newest = all_days[-1] if all_days else None
    sel_range = (request.args.get('range') or 'all').strip()
    start = end = None
    if newest:
        if sel_range in ('7', '30'):
            end, start = newest, newest - _td(days=int(sel_range) - 1)
        elif sel_range == 'month':
            end, start = newest, newest.replace(day=1)
        elif sel_range.startswith('cycle:'):
            match = next((c for c in cycles if c['key'] == sel_range), None)
            if match:
                start, end = match['start'], match['end']
            else:
                sel_range = 'all'          # unknown cycle → fall back to all
        elif sel_range != 'all':
            sel_range = 'all'

    in_range = [d for d in all_days
                if (start is None or d >= start) and (end is None or d <= end)]

    # Cumulative runs over the whole selected period, before the up/down
    # filter — so the running total on a row stays true to that date.
    rows = []
    running = 0.0
    for d in in_range:
        v = merged[d]
        box = round(v['pnl'] + v['rake'], 2)
        running = round(running + box, 2)
        rows.append({
            'date': d,
            'weekday': HEB_WEEKDAYS[d.weekday()],
            'pnl': round(v['pnl'], 2),
            'rake': round(v['rake'], 2),
            'hands': v['hands'],
            'players': v['players'],
            'box': box,
            'cumulative': running,
            'source': v['source'],
        })

    # Winning / losing days. A discontiguous set has no meaningful running
    # total, so the template hides the cumulative column when this is on.
    side = (request.args.get('side') or 'all').strip()
    if side not in ('all', 'up', 'down'):
        side = 'all'
    if side == 'up':
        days = [r for r in rows if r['box'] > 0]
    elif side == 'down':
        days = [r for r in rows if r['box'] < 0]
    else:
        days = list(rows)

    # Chart: oldest → newest over what is displayed, bar height relative to the
    # biggest absolute box in the window. Capped so a 98-day view stays legible;
    # the heading says so when it truncates.
    CHART_MAX = 60
    chart = days[-CHART_MAX:]
    chart_truncated = len(days) > len(chart)
    peak = max((abs(c['box']) for c in chart), default=0) or 1
    chart = [dict(c, bar_pct=round(abs(c['box']) / peak * 100, 1)) for c in chart]

    totals = {
        'box': round(sum(d['box'] for d in days), 2),
        'pnl': round(sum(d['pnl'] for d in days), 2),
        'rake': round(sum(d['rake'] for d in days), 2),
        'hands': sum(d['hands'] for d in days),
        'days': len(days),
        'up_days': sum(1 for r in rows if r['box'] > 0),
        'down_days': sum(1 for r in rows if r['box'] < 0),
        'total_days': len(all_days),
    }
    totals['avg'] = round(totals['box'] / len(days), 2) if days else 0
    best = max(days, key=lambda d: d['box']) if days else None
    worst = min(days, key=lambda d: d['box']) if days else None

    game_rows = _daily_game_type_split(_preds_for, start, end, live)
    curve = _equity_curve(rows)
    weekdays = _weekday_breakdown(rows)
    streaks = _streaks(rows)

    days.reverse()                                    # newest first in table

    return render_template('main/agent_daily_pnl.html',
                           days=days, chart=chart, totals=totals,
                           chart_truncated=chart_truncated,
                           best=best, worst=worst,
                           cycles=cycles, sel_range=sel_range, side=side,
                           game_rows=game_rows, curve=curve,
                           weekdays=weekdays, streaks=streaks,
                           box_label=box_label,
                           view_as_username=view_as_username)


def _collection_live_rows(sa_id, start_date, end_date):
    """Per-player {nickname, club, base, rake} for the agent's zero-leakage
    scope, summed over active uploads with start_date <= upload_date and
    (when end_date is given) upload_date < end_date. The cycle window
    accumulates daily as new files are uploaded."""
    from app.models import DailyPlayerStats, DailyUpload
    from app.union_data import get_agent_scope
    from sqlalchemy import func as sqlfunc, or_, and_

    scope_sa_ids, managed_club_names, po_clubs = get_agent_scope(sa_id)
    scope_preds = [DailyPlayerStats.sa_id.in_(scope_sa_ids),
                   DailyPlayerStats.agent_id.in_(scope_sa_ids)]
    if managed_club_names:
        scope_preds.append(DailyPlayerStats.club.in_(managed_club_names))
    if po_clubs:
        scope_preds.append(and_(DailyPlayerStats.club.in_(po_clubs),
                                DailyPlayerStats.player_id == sa_id))
    # House-club rows permanently claimed into this box (`HouseClubClaim`):
    # that rake is the box's, so it has to be collectable here too.
    from app.union_data import house_club_claim_preds
    scope_preds.extend(house_club_claim_preds(DailyPlayerStats, scope_sa_ids))
    date_filters = []
    if start_date:
        date_filters.append(DailyUpload.upload_date >= start_date)
    if end_date:
        date_filters.append(DailyUpload.upload_date < end_date)
    rows = (DailyPlayerStats.query
            .join(DailyUpload, DailyPlayerStats.upload_id == DailyUpload.id)
            .with_entities(
                DailyPlayerStats.player_id,
                sqlfunc.max(DailyPlayerStats.nickname),
                sqlfunc.max(DailyPlayerStats.club),
                sqlfunc.sum(DailyPlayerStats.pnl),
                sqlfunc.sum(DailyPlayerStats.rake),
                sqlfunc.sum(DailyPlayerStats.mtt_rake))
            .filter(or_(*scope_preds),
                    and_(DailyPlayerStats.role != 'Name Entry',
                         DailyPlayerStats.role.isnot(None),
                         DailyPlayerStats.role != ''),
                    *date_filters)
            .group_by(DailyPlayerStats.player_id).all())
    # Money moved between players is part of where a player actually stands, so
    # it has to be in `base` — otherwise this screen says a player still owes
    # money he already passed to another player in the same box, and "who
    # hasn't settled" is wrong for everyone involved in a transfer.
    # Transfers carry no date, so they only apply to the open-ended window;
    # a bounded window would count a transfer against days it never belonged to
    # (the same rule get_agent_totals and the daily page follow).
    xfers = {}
    if not start_date and not end_date and rows:
        from app.union_data import get_transfer_adjustments
        xfers = get_transfer_adjustments([r[0] for r in rows])

    out = {}
    for pid, nick, club, pnl, rake, mtt in rows:
        raw = round(float(pnl or 0), 2)
        xf = round(float(xfers.get(pid, 0) or 0), 2)
        base = round(raw + xf, 2)
        rk = round(float(rake or 0), 2)
        mt = round(max(0.0, min(float(mtt or 0), max(rk, 0.0))), 2)
        if base or rk or xf:
            out[pid] = {'nickname': nick or pid, 'club': club or '',
                        'base': base, 'rake': rk,
                        # tournament share of `rake`, so the rakeback cap can
                        # use the tournament % where one is configured
                        'mtt_rake': mt,
                        # kept apart so the screen can SHOW why the figure
                        # differs from the raw poker result
                        'raw': raw, 'xfer': xf}
    return out


def _agent_rake_pct(sa_id):
    """The agent's rake-deal percentage — caps manual rakeback. Taken from the
    admin's rake configuration (RakeConfig, entity_type agent/sub_agent). An
    agent with a config row uses that percentage; an agent with no config row
    gets 100% (the full generated rake is available to hand back)."""
    return _agent_rake_pcts(sa_id)[0]


def _agent_rake_pcts(sa_id):
    """(cash %, tournament % or None) for the agent's rake deal."""
    from app.models import RakeConfig
    rc = RakeConfig.query.filter(
        RakeConfig.entity_type.in_(['sub_agent', 'agent']),
        RakeConfig.entity_id == sa_id).first()
    if not rc:
        return 100.0, None
    return float(rc.rake_percent or 0), rc.mtt_rake_percent


def _rake_cap(total_rake, mtt_rake, pct, mtt_pct):
    """The most rakeback that may be handed back for this rake.

    With no tournament % it is the old `rake × pct`. With one, the cash and
    tournament parts are capped at their own percentages, so a lower
    tournament rate actually lowers what the collection screen allows.
    """
    total_rake = float(total_rake or 0)
    if mtt_pct is None:
        return round(total_rake * pct / 100.0, 2)
    mtt = max(0.0, min(float(mtt_rake or 0), max(total_rake, 0.0)))
    return round((total_rake - mtt) * pct / 100.0 + mtt * mtt_pct / 100.0, 2)


def _collection_current_cycle(sa_id, create=True):
    """The agent's current (non-frozen, non-closed) collection cycle. Created
    automatically when missing — the agent never opens one by hand."""
    from app.models import CollectionCycle
    from datetime import datetime
    c = CollectionCycle.query.filter_by(
        owner_id=sa_id, frozen=False, is_closed=False
    ).order_by(CollectionCycle.created_at.desc()).first()
    if not c and create:
        c = CollectionCycle(owner_id=sa_id,
                            label='מחזור ' + datetime.now().strftime('%d/%m/%Y'))
        db.session.add(c)
        db.session.commit()
    return c


def _collection_cycle_rows(cycle, live, pays, rake_pct, mtt_pct=None):
    """Build (receive, minus, settled) row lists for one cycle. `live` holds
    {pid: {nickname, club, base, rake}} for the current cycle (live from the
    active files); a frozen cycle passes {} and reads its stored snapshot
    from the PlayerPayment rows. `pays` = {pid: PlayerPayment}."""
    seen = set()
    src = []
    for pid, d in live.items():
        seen.add(pid)
        src.append((pid, d['nickname'], d['club'], d['base'], d['rake'],
                    d.get('xfer', 0), pays.get(pid), d.get('mtt_rake', 0)))
    for pid, pay in pays.items():
        if pid not in seen:
            # Frozen cycle: the stored snapshot already had transfers folded in
            # when it was taken, so there is nothing extra to show.
            src.append((pid, pay.nickname or pid, pay.club or '',
                        pay.base_amount or 0, pay.total_rake or 0, 0, pay,
                        getattr(pay, 'total_mtt_rake', 0) or 0))
    receive, minus, settled = [], [], []
    for pid, nick, club, base, rake, xfer, pay, mtt_rake in src:
        manual_rake = round((pay.manual_rake or 0) if pay else 0, 2)
        is_paid = pay.is_paid if pay else False
        settlement = round(base + manual_rake, 2)
        # Partial-payment overlay: what's paid so far, what's left. Cash only —
        # does not touch poker PnL/rake or the reconciliation.
        paid_so_far = round((pay.paid_so_far or 0) if pay else 0, 2)
        # A payment reduces the MAGNITUDE of the position, and is allowed to
        # overshoot past zero. The old form clamped at 0:
        #     max(|settlement| - paid, 0)
        # so once the player's live figure moved below what was already
        # collected, the row read "0 — settled" and the over-collection simply
        # vanished from the screen. Prod proved it: lishes was collected at
        # 1,413.11, drifted to 704.07, and the 709.04 difference showed as 0
        # here while the agent had to work it out by hand and refund it.
        # Unclamped, that row reads -709.04 = give 709.04 back.
        remaining = round(settlement - paid_so_far if settlement >= 0
                          else settlement + paid_so_far, 2) or 0.0
        remaining_abs = round(abs(remaining), 2)
        fully = is_paid or (paid_so_far > 0 and remaining_abs < 0.01)
        row = {
            'cycle_id': cycle.id, 'player_id': pid, 'nickname': nick, 'club': club,
            'base': round(base, 2), 'rake': round(rake, 2),
            # shown on the row so the figure never differs from the poker
            # result without saying why
            'xfer': round(xfer, 2),
            'manual_rake': manual_rake, 'settlement': settlement,
            'paid_so_far': paid_so_far, 'remaining': remaining,
            'remaining_abs': remaining_abs, 'fully_paid': fully,
            'is_paid': is_paid, 'paid_at': pay.paid_at if pay else None,
            'cap': _rake_cap(rake, mtt_rake, rake_pct, mtt_pct),
            'mtt_rake': round(float(mtt_rake or 0), 2),
            # The refund expressed as a % of the player's generated rake, so the
            # agent enters a percentage and the amount is derived from it.
            'rake_pct_val': round(manual_rake / rake * 100, 2) if rake else 0,
        }
        # Bucket by what is still OPEN (net), not by the raw play result — a
        # debtor who paid part of it belongs in the list by what he still owes.
        # With no payment net == settlement, so nobody moves without a payment.
        (settled if fully else minus if remaining < 0 else receive).append(row)
    receive.sort(key=lambda x: x['remaining'], reverse=True)
    minus.sort(key=lambda x: x['remaining'])
    settled.sort(key=lambda x: x['nickname'])
    return receive, minus, settled


@main_bp.route('/agent/collection', methods=['GET', 'POST'])
@login_required
def agent_collection():
    """Settlement tracker for an agent. The current cycle is always shown and
    accumulates live from the active files. When the admin resets the files
    the current cycle is frozen into a snapshot ('previous cycle') and a fresh
    one takes over. Closing a cycle removes it from view."""
    if not hasattr(current_user, 'role') or current_user.role != 'agent' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.models import CollectionCycle, PlayerPayment
    from datetime import datetime

    sa_id = current_user.player_id
    rake_pct, mtt_pct = _agent_rake_pcts(sa_id)

    if request.method == 'POST':
        action = request.form.get('action')
        rt = request.form.get('redirect_to') or ''
        if not (rt.startswith('/') and not rt.startswith('//')):
            rt = url_for('main.agent_collection')

        if action == 'close_cycle':
            cycle = CollectionCycle.query.get(request.form.get('cycle_id'))
            if cycle and cycle.owner_id == sa_id:
                cycle.is_closed = True
                cycle.closed_at = datetime.utcnow()
                db.session.commit()
                flash(f'מחזור "{cycle.label}" נסגר.', 'success')

        elif action in ('toggle_paid', 'set_rake', 'set_paid'):
            cycle = CollectionCycle.query.get(request.form.get('cycle_id'))
            pid = (request.form.get('player_id') or '').strip()
            if cycle and cycle.owner_id == sa_id and not cycle.is_closed and pid:
                pay = PlayerPayment.query.filter_by(
                    cycle_id=cycle.id, player_id=pid).first()
                if not pay:
                    pay = PlayerPayment(cycle_id=cycle.id, player_id=pid)
                    db.session.add(pay)
                if action == 'toggle_paid':
                    pay.is_paid = not pay.is_paid
                    pay.paid_at = datetime.utcnow() if pay.is_paid else None
                    db.session.commit()
                elif action == 'set_paid':
                    # Partial/split payment: record how much the player has paid
                    # so far (running figure). Cash only — no PnL/reconciliation
                    # impact. Settled is derived (paid covers the debt).
                    try:
                        amt = float(request.form.get('paid_input') or 0)
                    except ValueError:
                        flash('סכום לא תקין.', 'danger')
                        return redirect(rt)
                    if amt < 0:
                        flash('סכום לא יכול להיות שלילי.', 'danger')
                        return redirect(rt)
                    pay.paid_so_far = round(amt, 2)
                    pay.paid_at = datetime.utcnow() if amt > 0 else None
                    pay.is_paid = False  # paid_so_far is the single source of truth
                    # Snapshot the player's live settlement sign so the admin
                    # rollup can count only real collection (debtor = money IN),
                    # not payouts to winners. Cheap: one live-rows read per save.
                    if not cycle.frozen:
                        _lb = _collection_live_rows(sa_id, None, None).get(pid)
                        if _lb:
                            pay.base_amount = round(_lb.get('base', 0), 2)
                            pay.total_rake = round(_lb.get('rake', 0), 2)
                            pay.total_mtt_rake = round(_lb.get('mtt_rake', 0), 2)
                    db.session.commit()
                    flash(f'עודכן: שולם {amt:,.2f}.', 'success')
                else:  # set_rake
                    if cycle.frozen:
                        total_rake = pay.total_rake or 0
                        total_mtt = getattr(pay, 'total_mtt_rake', 0) or 0
                    else:
                        _lrow = _collection_live_rows(sa_id, None, None).get(pid, {})
                        total_rake = _lrow.get('rake', 0)
                        total_mtt = _lrow.get('mtt_rake', 0)
                    cap = _rake_cap(total_rake, total_mtt, rake_pct, mtt_pct)
                    # The effective ceiling as a percentage of the whole rake.
                    # With a tournament % configured this sits below the cash %,
                    # which is the point — the old screen let the agent hand back
                    # the cash rate on tournament rake too.
                    max_pct = (round(cap / total_rake * 100, 2)
                               if total_rake else rake_pct)
                    # The agent now enters a PERCENTAGE of the player's generated
                    # rake; the refund amount is derived from it (e.g. 50% of 100
                    # = 50). Fall back to the legacy absolute-amount field if a
                    # percentage wasn't sent.
                    _pct_raw = request.form.get('rake_pct_input', None)
                    if _pct_raw is not None:
                        try:
                            pct = float(_pct_raw or 0)
                        except ValueError:
                            flash('אחוז לא תקין.', 'danger')
                            return redirect(rt)
                        if pct < 0:
                            flash('אחוז לא יכול להיות שלילי.', 'danger')
                            return redirect(rt)
                        if pct > max_pct + 0.001:
                            flash(f'חריגה! מקסימום האחוז הוא {max_pct:.2f}%.', 'danger')
                            return redirect(rt)
                        val = round(pct / 100.0 * total_rake, 2)
                    else:
                        try:
                            val = float(request.form.get('manual_rake', 0) or 0)
                        except ValueError:
                            flash('סכום רייק לא תקין.', 'danger')
                            return redirect(rt)
                    if val < 0:
                        flash('רייק לא יכול להיות שלילי.', 'danger')
                    elif val > cap + 0.001:
                        _how = (f'{rake_pct:.0f}% מתוך {total_rake:.2f}'
                                if mtt_pct is None else
                                f'{rake_pct:.0f}% על הקש ו-{mtt_pct:.0f}% על '
                                f'{total_mtt:.2f} טורנירים')
                        flash(f'חריגה! מקסימום הרייק הוא {cap:.2f} ({_how}).', 'danger')
                    else:
                        pay.manual_rake = round(val, 2)
                        db.session.commit()
                        flash(f'הוחזר {val:.2f}.', 'success')

        return redirect(rt)

    # ── GET — current cycle (live) + frozen un-closed cycles (snapshot) ──
    from app.models import DailyUpload
    from sqlalchemy import func as _sf
    _dr = db.session.query(_sf.min(DailyUpload.upload_date),
                           _sf.max(DailyUpload.upload_date)).first()
    date_from, date_to = (_dr[0], _dr[1]) if _dr else (None, None)

    cycles_view = []
    current = _collection_current_cycle(sa_id)
    live = _collection_live_rows(sa_id, None, None)
    receive, minus, settled = _collection_cycle_rows(
        current, live, {p.player_id: p for p in current.payments},
        rake_pct, mtt_pct)
    cycles_view.append({
        'cycle': current, 'is_current': True,
        'date_from': date_from, 'date_to': date_to,
        'receive': receive, 'minus': minus, 'settled': settled,
        'total_receive': round(sum(r['remaining'] for r in receive), 2),
        'total_minus': round(sum(r['remaining'] for r in minus), 2),
        'total_collected': round(sum(r['paid_so_far'] for r in receive + minus + settled if r['settlement'] < 0), 2),
        'total_remaining_collect': round(sum(r['remaining_abs'] for r in minus), 2),
        'done': len(settled), 'pending': len(receive) + len(minus),
    })
    for c in CollectionCycle.query.filter_by(
            owner_id=sa_id, frozen=True, is_closed=False
    ).order_by(CollectionCycle.created_at.desc()).all():
        receive, minus, settled = _collection_cycle_rows(
            c, {}, {p.player_id: p for p in c.payments}, rake_pct, mtt_pct)
        cycles_view.append({
            'cycle': c, 'is_current': False,
            'date_from': None, 'date_to': None,
            'receive': receive, 'minus': minus, 'settled': settled,
            'total_receive': round(sum(r['remaining'] for r in receive), 2),
            'total_minus': round(sum(r['remaining'] for r in minus), 2),
            'total_collected': round(sum(r['paid_so_far'] for r in receive + minus + settled if r['settlement'] < 0), 2),
            'total_remaining_collect': round(sum(r['remaining_abs'] for r in minus), 2),
            'done': len(settled), 'pending': len(receive) + len(minus),
        })

    return render_template('main/agent_collection.html',
                           cycles=cycles_view, rake_pct=rake_pct,
                           show_report_btn=(sa_id == '7526-3392'))


@main_bp.route('/agent/collection/report/<int:cycle_id>')
@login_required
def agent_collection_report(cycle_id):
    """kenny777 ONLY: a clean, printable / Save-as-PDF cycle-closing report."""
    if not hasattr(current_user, 'role') or current_user.role != 'agent' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))
    sa_id = current_user.player_id
    if sa_id != '7526-3392':
        return redirect(url_for('main.agent_collection'))
    from app.models import CollectionCycle, DailyUpload
    from sqlalchemy import func as _sf
    cycle = CollectionCycle.query.get(cycle_id)
    if not cycle or cycle.owner_id != sa_id:
        return redirect(url_for('main.agent_collection'))
    rake_pct, mtt_pct = _agent_rake_pcts(sa_id)
    pays = {p.player_id: p for p in cycle.payments}
    live = {} if (cycle.frozen or cycle.is_closed) else _collection_live_rows(sa_id, None, None)
    receive, minus, settled = _collection_cycle_rows(cycle, live, pays,
                                                     rake_pct, mtt_pct)
    _dr = db.session.query(_sf.min(DailyUpload.upload_date),
                           _sf.max(DailyUpload.upload_date)).first()
    _all = receive + minus + settled
    # "החזר רייק" = the rake each player actually gets back, by their configured
    # refund % (RakeConfig player), not the cycle's manual field. Then
    # "יוצא כולל ההחזר" = רווח/הפסד + ההחזר.
    from app.models import RakeConfig
    _pids = [r.get('player_id') for r in _all if r.get('player_id')]
    # A player's refund % may be stored under ANY entity type (some are set as
    # agent / sub_agent, not 'player'). Look across all, preferring 'player'.
    _pcfg = {}
    if _pids:
        for _et in ('player', 'sub_agent', 'agent'):
            for rc in RakeConfig.query.filter(
                    RakeConfig.entity_type == _et,
                    RakeConfig.entity_id.in_(_pids)).all():
                _pcfg.setdefault(rc.entity_id,
                                 (rc.rake_percent, rc.mtt_rake_percent))
    for r in _all:
        _pct, _mtt_pct = _pcfg.get(r.get('player_id'), (0, None))
        # A player with a separate tournament % has to show the SAME refund
        # here as on the dashboard and the rake-breakdown screen: the cash
        # rate on his ring rake, the tournament rate on his MTT rake. Taking
        # the cash rate on the whole figure over-pays the tournament part
        # whenever the tournament rate is the lower of the two.
        r['rake_refund'] = _agent_rake_amount(
            r.get('rake'), r.get('mtt_rake'), _pct, _mtt_pct)
        r['out_with_refund'] = round(float(r.get('base') or 0) + r['rake_refund'], 2)
    return render_template(
        'main/collection_report.html',
        cycle=cycle, receive=receive, minus=minus, settled=settled,
        total_receive=round(sum(r['out_with_refund'] for r in receive), 2),
        total_minus=round(sum(r['out_with_refund'] for r in minus), 2),
        total_settled=round(sum(r['out_with_refund'] for r in settled), 2),
        total_rake_refund=round(sum(r['rake_refund'] for r in _all), 2),
        total_generated_rake=round(sum(r['rake'] for r in _all), 2),
        player_count=len(_all),
        date_from=_dr[0] if _dr else None, date_to=_dr[1] if _dr else None,
        agent_name=current_user.username)


@main_bp.route('/agent/reports')
@login_required
def agent_reports():
    if not hasattr(current_user, 'role') or current_user.role != 'agent' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.models import (SAHierarchy, SARakeConfig, DailyPlayerStats,
                            ArchivedPlayerStats, PlayerAssignment)
    from sqlalchemy import func as sqlfunc, or_

    sa_id = current_user.player_id

    # Mirror get_agent_totals() known-IDs resolution so hierarchy breadth
    # matches the dashboard / admin-overview exactly. Use a union of
    # DailyPlayerStats and ArchivedPlayerStats so that archived-only sa_id
    # relationships still resolve (required when the user picks an archived
    # period in the reports page — /api/report switches to archive tables
    # and the client filter must recognise those players).
    known_ids = {sa_id}
    is_sa = (DailyPlayerStats.query.filter(DailyPlayerStats.sa_id == sa_id).first()
             or ArchivedPlayerStats.query.filter(ArchivedPlayerStats.sa_id == sa_id).first()) is not None
    is_ag = (DailyPlayerStats.query.filter(DailyPlayerStats.agent_id == sa_id).first()
             or ArchivedPlayerStats.query.filter(ArchivedPlayerStats.agent_id == sa_id).first()) is not None
    if not is_sa and not is_ag:
        own_row = (DailyPlayerStats.query.filter(DailyPlayerStats.player_id == sa_id).first()
                   or ArchivedPlayerStats.query.filter(ArchivedPlayerStats.player_id == sa_id).first())
        if own_row:
            role_lower = (own_row.role or '').lower()
            if 'super' in role_lower or role_lower in ('sa',):
                if own_row.sa_id and own_row.sa_id != '-':
                    known_ids.add(own_row.sa_id)
            elif 'agent' in role_lower:
                if own_row.agent_id and own_row.agent_id != '-':
                    known_ids.add(own_row.agent_id)
    known_ids.discard('')
    known_ids.discard('-')

    child_sa_ids = []
    for kid in list(known_ids):
        child_sa_ids.extend([h.child_sa_id for h in SAHierarchy.query.filter_by(parent_sa_id=kid).all()])
    all_sa_ids = list(set(list(known_ids) + child_sa_ids))

    # Build player sets PER TABLE so the client can filter correctly whether
    # /api/report used DailyPlayerStats (current period) or
    # ArchivedPlayerStats (archived period). A player whose hierarchy link
    # only exists in Daily shouldn't match archive results and vice versa —
    # otherwise reports over-counts vs the dashboard for that period.
    managed_club_names = []
    from app.union_data import get_members_hierarchy
    rake_cfgs = SARakeConfig.query.filter_by(sa_id=sa_id).filter(
        SARakeConfig.managed_club_id.isnot(None)).all()
    if rake_cfgs:
        clubs_data, _ = get_members_hierarchy()
        club_id_to_name = {c['club_id']: c['name'] for c in clubs_data}
        for cfg in rake_cfgs:
            club_name = club_id_to_name.get(cfg.managed_club_id)
            if club_name and club_name not in managed_club_names:
                managed_club_names.append(club_name)

    def _compute_ids_for(M):
        """Run the dashboard-equivalent player-set logic against a single
        stats model (Daily or Archived). Returns (all_ids, hierarchy_ids)."""
        all_ids = set()
        hier_ids = set()

        # 1) sa_id OR agent_id in hierarchy
        rows = M.query.with_entities(M.player_id).filter(
            or_(M.sa_id.in_(all_sa_ids), M.agent_id.in_(all_sa_ids)),
            and_(M.role != 'Name Entry', M.role.isnot(None), M.role != '')
        ).distinct().all()
        for (pid,) in rows:
            all_ids.add(pid); hier_ids.add(pid)

        # 2) PlayerAssignment overrides — these are table-agnostic, so we
        # include them for both models (only if they actually appear in M).
        if override_pids:
            rows = M.query.with_entities(M.player_id).filter(
                M.player_id.in_(override_pids)
            ).distinct().all()
            for (pid,) in rows:
                all_ids.add(pid); hier_ids.add(pid)

        # 3) Missing-agents' players — agents appearing in hierarchy (as sa
        # or agent), then all their members in the same table.
        agent_rows = M.query.with_entities(M.agent_id).filter(
            or_(M.sa_id.in_(all_sa_ids), M.agent_id.in_(all_sa_ids)),
            M.agent_id.isnot(None), M.agent_id != '', M.agent_id != '-',
        ).distinct().all()
        agents_here = [r[0] for r in agent_rows if r[0]]
        if agents_here:
            rows = M.query.with_entities(M.player_id).filter(
                M.agent_id.in_(agents_here), and_(M.role != 'Name Entry', M.role.isnot(None), M.role != '')
            ).distinct().all()
            for (pid,) in rows:
                all_ids.add(pid); hier_ids.add(pid)

        # 4) The agent's own game stats (+ sub-SAs' own play)
        rows = M.query.with_entities(M.player_id).filter(
            M.player_id.in_(all_sa_ids), and_(M.role != 'Name Entry', M.role.isnot(None), M.role != '')
        ).distinct().all()
        for (pid,) in rows:
            all_ids.add(pid); hier_ids.add(pid)

        # 5) Managed clubs — all members in managed club names.
        # Club players do NOT go into hier_ids (dashboard bucketises them).
        if managed_club_names:
            rows = M.query.with_entities(M.player_id).filter(
                M.club.in_(managed_club_names), and_(M.role != 'Name Entry', M.role.isnot(None), M.role != '')
            ).distinct().all()
            for (pid,) in rows:
                all_ids.add(pid)
        return all_ids, hier_ids

    override_rows = PlayerAssignment.query.filter(
        or_(
            PlayerAssignment.assigned_sa_id.in_(all_sa_ids),
            PlayerAssignment.assigned_agent_id.in_(all_sa_ids),
        )
    ).all()
    override_pids = [r.player_id for r in override_rows]

    daily_all_ids,   daily_hier_ids   = _compute_ids_for(DailyPlayerStats)
    archive_all_ids, archive_hier_ids = _compute_ids_for(ArchivedPlayerStats)

    # my_players: union of both for the dropdown. Get nicknames from either table.
    union_ids = daily_all_ids | archive_all_ids
    my_players = []
    my_player_ids = list(union_ids)
    if union_ids:
        nick_map = {}
        for M in (DailyPlayerStats, ArchivedPlayerStats):
            for pid, nick in M.query.with_entities(
                M.player_id, sqlfunc.max(M.nickname)
            ).filter(M.player_id.in_(list(union_ids))).group_by(M.player_id).all():
                nick_map.setdefault(pid, nick)
        my_players = [{'player_id': pid, 'nickname': nick_map.get(pid, pid)}
                      for pid in union_ids]
    # Flatten for downstream compatibility (template vars).
    hierarchy_player_ids = daily_hier_ids | archive_hier_ids

    my_players.sort(key=lambda x: (x['nickname'] or '').lower())

    return render_template('main/agent_reports.html',
                           players=my_players,
                           player_ids=list(my_player_ids),
                           hierarchy_player_ids=list(hierarchy_player_ids),
                           daily_player_ids=list(daily_all_ids),
                           daily_hierarchy_ids=list(daily_hier_ids),
                           archive_player_ids=list(archive_all_ids),
                           archive_hierarchy_ids=list(archive_hier_ids),
                           managed_club_names=managed_club_names)


# ═══════════════════════ EXCEL EXPORTS ═══════════════════════

def _collection_rake_by_player(player_ids=None):
    """{player_id: total manual rake refund} entered in collection cycles.
    Pass player_ids to limit the scan; None scans all players."""
    from app.models import PlayerPayment
    from sqlalchemy import func as sqlfunc
    q = PlayerPayment.query.with_entities(
        PlayerPayment.player_id, sqlfunc.sum(PlayerPayment.manual_rake))
    if player_ids is not None:
        if not player_ids:
            return {}
        q = q.filter(PlayerPayment.player_id.in_(list(player_ids)))
    return {pid: round(float(amt or 0), 2)
            for pid, amt in q.group_by(PlayerPayment.player_id).all() if amt}


def _make_excel(sheets_data, filename, period_label=None, transfer_pids=None):
    """Create Excel file from dict of {sheet_name: [{col: val, ...}]}.

    When period_label is given (e.g. "01/04/2026 — 05/04/2026"), a banner row
    is added at the top of every sheet so the reader can see which dates the
    export covers.

    When transfer_pids is given, a "העברות כספים" sheet is appended listing
    every money transfer that touches any of those players — so transfers are
    traceable in every report, regardless of any date filter. ("מ-" is the side
    whose balance went down, "אל-" the side it went up.)
    """
    if transfer_pids:
        from app.models import MoneyTransfer
        _pids = list({p for p in transfer_pids if p})
        if _pids:
            _xf = (MoneyTransfer.query
                   .filter(db.or_(MoneyTransfer.from_player_id.in_(_pids),
                                  MoneyTransfer.to_player_id.in_(_pids)))
                   .order_by(MoneyTransfer.created_at.desc()).all())
            if _xf:
                sheets_data = dict(sheets_data)  # don't mutate the caller's dict
                sheets_data['העברות כספים'] = [{
                    'תאריך': (t.created_at.strftime('%d/%m/%Y') if t.created_at else ''),
                    'מ-': t.from_name, 'אל-': t.to_name,
                    'סכום': round(abs(t.amount), 2),
                    'תיאור': t.description or '',
                } for t in _xf]
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name, rows in sheets_data.items():
        import re
        safe_name = re.sub(r'[\[\]\*\?:/\\]', '', sheet_name)[:31] or 'Sheet'
        ws = wb.create_sheet(title=safe_name)
        # Optional period banner on row 1
        banner_offset = 0
        if period_label:
            banner = ws.cell(row=1, column=1, value=f'דוח אקסל לתאריכים: {period_label}')
            banner.font = Font(bold=True, color='4361EE', size=12)
            banner.alignment = Alignment(horizontal='right')
            banner_offset = 1
        if not rows:
            continue
        # Headers
        headers = list(rows[0].keys())
        header_row = 1 + banner_offset
        # Merge banner across the header columns for readability
        if banner_offset and len(headers) > 1:
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        header_font = Font(bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='4361EE', end_color='4361EE', fill_type='solid')
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=header_row, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')
        # Data with color formatting
        green_font = Font(color='2EC4B6', bold=True)
        red_font = Font(color='EF233C', bold=True)
        bold_font = Font(bold=True)
        for row_idx, row_data in enumerate(rows, header_row + 1):
            for col_idx, key in enumerate(headers, 1):
                val = row_data.get(key, '')
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                # Color P&L values
                if key in ('P&L', 'נטו לבעל המועדון', 'קבלת רייק', 'סה"כ לתשלום') and isinstance(val, (int, float)):
                    if val > 0:
                        cell.font = green_font
                    elif val < 0:
                        cell.font = red_font
                # Bold totals row
                if row_data.get(headers[0]) == 'סה"כ':
                    cell.font = Font(bold=True, color=cell.font.color if cell.font.color else '000000')
                # Green "נטו סוכן" row
                first_val = str(row_data.get(headers[0], ''))
                if first_val.startswith('נטו סוכן'):
                    cell.font = Font(bold=True, color='217346')
        # Auto-width (skip merged banner cells)
        for col in ws.columns:
            lengths = []
            for cell in col:
                if getattr(cell, 'column_letter', None) is None:
                    continue
                lengths.append(len(str(cell.value or '')))
            if lengths:
                # col[0] for a MergedCell may not have column_letter; find first real cell
                first_real = next((c for c in col if getattr(c, 'column_letter', None) is not None), None)
                if first_real is not None:
                    ws.column_dimensions[first_real.column_letter].width = min(max(lengths) + 3, 40)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@main_bp.route('/export/player/<player_id>')
@login_required
def export_player(player_id):
    """Export player personal report - all games, P&L, record.

    Honors ?dates=YYYY-MM-DD,... the same way dashboards do: when set, stats
    and sessions are filtered to those upload dates (active or archived).
    Transfers are only included in the all-time export (no date filter)."""
    from app.models import (PlayerSession, DailyPlayerStats,
                            ArchivedPlayerStats, ArchivedPlayerSession)
    from app.union_data import get_transfer_adjustments
    from sqlalchemy import func as sqlfunc

    # Parse ?dates= filter (shared with dashboards)
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    # Optional ?club=<name> — when a player row is clicked from a managed-club
    # section (e.g. SPC Un = 'תוספת') we want the XLS to show only that club's
    # rake/pnl, not the combined total across every club the same player_id
    # appears in. Sessions are joined to the upload_ids where (player_id, club)
    # exists; on days the player was in >1 club the sessions can't be cleanly
    # split so they'll appear under each club's XLS for those days (the
    # summary sheet stays accurate per club).
    club_filter = request.args.get('club', '').strip()

    if use_archive and archive_buckets:
        StatsModel = ArchivedPlayerStats
        SessionModel = ArchivedPlayerSession
        stat_filters = [ArchivedPlayerStats.player_id == player_id,
                        _archive_filter(ArchivedPlayerStats, archive_buckets)]
        sess_filters = [ArchivedPlayerSession.player_id == player_id,
                        _archive_filter(ArchivedPlayerSession, archive_buckets)]
        if club_filter:
            stat_filters.append(ArchivedPlayerStats.club == club_filter)
            club_upload_ids = [r[0] for r in ArchivedPlayerStats.query.with_entities(
                ArchivedPlayerStats.upload_id
            ).filter(ArchivedPlayerStats.player_id == player_id,
                     ArchivedPlayerStats.club == club_filter,
                     _archive_period_in(ArchivedPlayerStats, archive_buckets)).distinct().all()]
            sess_filters.append(ArchivedPlayerSession.upload_id.in_(club_upload_ids or [-1]))
    else:
        StatsModel = DailyPlayerStats
        SessionModel = PlayerSession
        stat_filters = [DailyPlayerStats.player_id == player_id]
        sess_filters = [PlayerSession.player_id == player_id]
        if upload_ids_filter:
            stat_filters.append(DailyPlayerStats.upload_id.in_(upload_ids_filter))
            sess_filters.append(PlayerSession.upload_id.in_(upload_ids_filter))
        elif had_date_filter:
            # Dates requested but didn't resolve → return empty instead of silent all-time fallback
            stat_filters.append(DailyPlayerStats.upload_id == -1)
            sess_filters.append(PlayerSession.upload_id == -1)
        if club_filter:
            stat_filters.append(DailyPlayerStats.club == club_filter)
            club_upload_ids = [r[0] for r in DailyPlayerStats.query.with_entities(
                DailyPlayerStats.upload_id
            ).filter(DailyPlayerStats.player_id == player_id,
                     DailyPlayerStats.club == club_filter).distinct().all()]
            sess_filters.append(PlayerSession.upload_id.in_(club_upload_ids or [-1]))

    agg = StatsModel.query.with_entities(
        sqlfunc.sum(StatsModel.pnl), sqlfunc.sum(StatsModel.rake),
        sqlfunc.sum(StatsModel.hands),
        sqlfunc.max(StatsModel.nickname), sqlfunc.max(StatsModel.club),
    ).filter(*stat_filters).first()

    if not agg or agg[3] is None:
        flash('שחקן לא נמצא.', 'danger')
        return redirect(url_for('main.dashboard'))

    cs = {
        'pnl': round(float(agg[0] or 0), 2),
        'rake': round(float(agg[1] or 0), 2),
        'hands': int(agg[2] or 0),
        'nickname': agg[3],
        'club': agg[4],
    }

    # Transfers aren't date-bound; apply them only when exporting the full cumulative view
    # Transfers are player-level (not club-level) — skip them when a club
    # filter is active so a per-club XLS doesn't double-count transfers.
    if not selected_dates and not club_filter:
        xfer_adj = get_transfer_adjustments([player_id])
        cs['pnl'] = round(cs['pnl'] + xfer_adj.get(player_id, 0), 2)

    sessions = SessionModel.query.filter(*sess_filters).all()
    session_rows = [{'משחק': s.table_name, 'סוג': s.game_type,
                     'בליינדס': s.blinds or '', 'P&L': round(s.pnl, 2)} for s in sessions]

    # Transfer rows — only in the all-time export, and only when not filtering to a specific club
    if not selected_dates and not club_filter:
        from app.models import MoneyTransfer
        transfers_out = MoneyTransfer.query.filter_by(from_player_id=player_id).all()
        transfers_in = MoneyTransfer.query.filter_by(to_player_id=player_id).all()
        for t in transfers_out:
            session_rows.append({
                'משחק': f'העברה ל-{t.to_name}',
                'סוג': 'העברה',
                'בליינדס': t.description or '',
                'P&L': round(-t.amount, 2),
            })
        for t in transfers_in:
            session_rows.append({
                'משחק': f'קיבלת מ-{t.from_name}',
                'סוג': 'העברה',
                'בליינדס': t.description or '',
                'P&L': round(t.amount, 2),
            })

    # Manual rake refund from collection cycles — its own row so the total
    # reflects what the player actually received (all-time view only).
    rake_refund = 0
    if not selected_dates and not club_filter:
        rake_refund = _collection_rake_by_player([player_id]).get(player_id, 0)
        if rake_refund:
            session_rows.append({
                'משחק': 'קבלת רייק', 'סוג': 'רייק', 'בליינדס': '',
                'P&L': round(rake_refund, 2),
            })

    # Add total row at the end
    total_pnl = sum(r['P&L'] for r in session_rows)
    session_rows.append({
        'משחק': 'סה"כ', 'סוג': '', 'בליינדס': '',
        'P&L': round(total_pnl, 2),
    })

    # Summary: when no club filter is active, break down per club so a
    # player in multiple clubs (e.g. Mangisto San in SPC T + SPC Un) sees
    # each club on its own row plus a total. With a club filter there's
    # only one relevant club — keep the classic single-row layout.
    if club_filter:
        summary = [{'שחקן': cs['nickname'], 'קלאב': cs['club'],
                    'Rake': cs['rake'], 'P&L': cs['pnl']}]
    else:
        per_club = StatsModel.query.with_entities(
            StatsModel.club,
            sqlfunc.sum(StatsModel.rake),
            sqlfunc.sum(StatsModel.pnl),
            sqlfunc.sum(StatsModel.hands),
        ).filter(*stat_filters,
                 StatsModel.club != '',
                 and_(StatsModel.role != 'Name Entry', StatsModel.role.isnot(None), StatsModel.role != ''),
        ).group_by(StatsModel.club).all()
        if len(per_club) > 1:
            summary = []
            for club, r_c, p_c, _h in per_club:
                summary.append({
                    'שחקן': cs['nickname'], 'קלאב': club,
                    'Rake': round(float(r_c or 0), 2),
                    'P&L': round(float(p_c or 0), 2),
                })
            summary.sort(key=lambda row: row['Rake'], reverse=True)
            summary.append({
                'שחקן': 'סה"כ', 'קלאב': '',
                'Rake': round(sum(r['Rake'] for r in summary), 2),
                'P&L': round(sum(r['P&L'] for r in summary), 2),
            })
        else:
            summary = [{'שחקן': cs['nickname'], 'קלאב': cs['club'],
                        'Rake': cs['rake'], 'P&L': cs['pnl']}]

    # Rake-refund columns on the summary sheet — the refund lands on the
    # total row (or the single row) since it is a player-level amount.
    for row in summary:
        rr = rake_refund if (row.get('שחקן') == 'סה"כ' or len(summary) == 1) else 0
        row['קבלת רייק'] = round(rr, 2)
        row['סה"כ לתשלום'] = round(row['P&L'] + rr, 2)

    suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    return _make_excel({
        'סיכום': summary,
        'רקורד משחקים': session_rows,
    }, f'{cs["nickname"]}{suffix}_report.xlsx', period_label=period_label,
       transfer_pids=[player_id])


@main_bp.route('/export/agent/account')
@login_required
def export_agent_account():
    """Export agent account summary - personal rake, club rake, expenses, net.

    Honors ?dates= — limits the personal & club rake to the selected upload
    dates (active or archived). Expenses are all-time because they aren't
    date-bound to uploads. Transfers are applied only in the all-time view."""
    view_as_id = request.args.get('view_as') if current_user.role == 'admin' else None
    if view_as_id:
        sa_id = view_as_id
    elif current_user.role == 'agent' and current_user.player_id:
        sa_id = current_user.player_id
    else:
        return redirect(url_for('main.dashboard'))

    from app.models import (SAHierarchy, SARakeConfig, RakeConfig, ExpenseCharge,
                            DailyPlayerStats, ArchivedPlayerStats)
    from app.union_data import get_members_hierarchy, get_transfer_adjustments
    from sqlalchemy import func as sqlfunc, or_, and_

    # Date filter
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    if use_archive and archive_period_id:
        SM = ArchivedPlayerStats
        scope = [_archive_filter(SM, archive_buckets)]
    else:
        SM = DailyPlayerStats
        scope = []
        if upload_ids_filter:
            scope.append(SM.upload_id.in_(upload_ids_filter))

    # Personal rake — hier channel only (exclude managed-club rows so they
    # aren't double-counted below in the clubs section). PLAYER_ONLY
    # clubs aren't excluded — they fold into the personal channel by
    # design (no separate clubs-section card).
    from app.union_data import get_agent_scope
    _scope_sa_ids, _mc_names, _po_clubs = get_agent_scope(sa_id)
    _hier_or_self = or_(SM.sa_id.in_(_scope_sa_ids),
                        SM.agent_id.in_(_scope_sa_ids))
    if _po_clubs:
        _hier_or_self = or_(_hier_or_self,
                            and_(SM.club.in_(_po_clubs),
                                 SM.player_id == sa_id))
    personal_filters = [
        _hier_or_self,
        and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''),
    ]
    if _mc_names:
        personal_filters.append(SM.club.notin_(_mc_names))
    personal = SM.query.with_entities(
        sqlfunc.sum(SM.rake), sqlfunc.sum(SM.pnl)
    ).filter(*personal_filters, *scope).first()
    personal_rake = round(float(personal[0] or 0), 2)
    personal_pnl = round(float(personal[1] or 0), 2)
    # Transfers only apply to the unfiltered (all-time) view. Besides the
    # personal top line, attribute each player's adjustment to its child-SA
    # and agent buckets so those summary rows reconcile with this total.
    xfer_by_sa = {}      # sa_id -> summed transfer adjustment
    xfer_by_agent = {}   # agent_id -> summed transfer adjustment
    if not had_date_filter:
        scope_rows = DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id, DailyPlayerStats.sa_id, DailyPlayerStats.agent_id
        ).filter(or_(DailyPlayerStats.sa_id.in_(_scope_sa_ids),
                     DailyPlayerStats.agent_id.in_(_scope_sa_ids))).distinct().all()
        all_pids = list({r[0] for r in scope_rows})
        # Include the manager's own identity ids (an SA/agent with no play row of
        # their own) so a personal transfer to/from the manager reaches the
        # account P&L and reconciles with the dashboard card.
        _mgr_only = [i for i in _scope_sa_ids if i and i not in set(all_pids)]
        _xfer_ids = list(set(all_pids) | set(_mgr_only))
        if _xfer_ids:
            xfer_adj = get_transfer_adjustments(_xfer_ids)
            personal_pnl = round(personal_pnl + sum(xfer_adj.values()), 2)
            for pid, sa, ag in scope_rows:
                adj = xfer_adj.get(pid, 0)
                if not adj:
                    continue
                if sa:
                    xfer_by_sa[sa] = round(xfer_by_sa.get(sa, 0) + adj, 2)
                if ag and ag not in ('', '-'):
                    xfer_by_agent[ag] = round(xfer_by_agent.get(ag, 0) + adj, 2)

    # Club rakes
    rake_cfgs = SARakeConfig.query.filter_by(sa_id=sa_id).filter(SARakeConfig.managed_club_id.isnot(None)).all()
    clubs_data, _ = get_members_hierarchy()
    club_id_to_name = {c['club_id']: c['name'] for c in clubs_data}
    club_rows = []
    total_club_rake = 0
    for cfg in rake_cfgs:
        name = club_id_to_name.get(cfg.managed_club_id, '')
        if name:
            cr = SM.query.with_entities(
                sqlfunc.sum(SM.rake), sqlfunc.sum(SM.pnl),
                sqlfunc.sum(SM.mtt_rake)
            ).filter(SM.club == name, *scope).first()
            rake = round(float(cr[0] or 0), 2)
            pnl = round(float(cr[1] or 0), 2)
            mtt = round(min(float(cr[2] or 0), max(rake, 0.0)), 2)
            club_rc = RakeConfig.query.filter(RakeConfig.entity_type == 'club', db.or_(RakeConfig.entity_id == cfg.managed_club_id, RakeConfig.entity_name == cfg.managed_club_id)).first()
            agent_pct = club_rc.rake_percent if club_rc else 0
            agent_mtt_pct = getattr(club_rc, 'mtt_rake_percent', None)
            # Honours a club's own tournament rate; NULL = one rate on all.
            agent_net = _agent_rake_amount(rake, mtt, agent_pct, agent_mtt_pct)
            club_net = round(rake - agent_net, 2)               # the club's share
            _crow = {'מועדון': name, 'Rake': rake, 'P&L': pnl,
                     'אחוז בעל המועדון %': agent_pct,
                     'נטו לבעל המועדון': agent_net, 'נשאר אצלי': club_net}
            if agent_mtt_pct is not None:
                _crow['אחוז טורנירים %'] = agent_mtt_pct
                _crow['רייק טורנירים'] = mtt
            club_rows.append(_crow)
            total_club_rake += agent_net

    # Expenses — not date-bound to uploads, always included
    charges = ExpenseCharge.query.filter_by(agent_player_id=sa_id).all()
    expense_rows = [{'הוצאה': c.expense.description if c.expense else '', 'סכום': c.charge_amount,
                     'תאריך': c.created_at.strftime('%d/%m/%Y')} for c in charges]
    total_expenses = round(sum(c.charge_amount for c in charges), 2)

    # Total rake refunds this agent has granted in collection cycles
    from app.models import CollectionCycle, PlayerPayment
    _cyc_ids = [c.id for c in CollectionCycle.query.filter_by(owner_id=sa_id).all()]
    collection_rake_total = 0.0
    if _cyc_ids:
        collection_rake_total = round(float(PlayerPayment.query.with_entities(
            sqlfunc.sum(PlayerPayment.manual_rake)).filter(
            PlayerPayment.cycle_id.in_(_cyc_ids)).scalar() or 0), 2)

    summary = [{'סוכן': current_user.username, 'רייק אישי': personal_rake,
                'רייק מועדונים (נטו)': total_club_rake, 'הוצאות משותפות': total_expenses,
                'P&L': personal_pnl, 'החזר רייק (גבייה)': collection_rake_total}]

    # Per-SA summary — one row per child Super Agent under this agent.
    # Uses the same scope as personal rake (excludes managed-club rows so
    # they aren't double-counted with the 'מועדונים' sheet).
    nick_map = dict(DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).group_by(DailyPlayerStats.player_id).all())
    sa_summary_rows = []
    child_sa_ids = [h.child_sa_id for h in SAHierarchy.query.filter_by(parent_sa_id=sa_id).all()]
    for csa_id in child_sa_ids:
        csa_filters = [SM.sa_id == csa_id, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
        if _mc_names:
            csa_filters.append(SM.club.notin_(_mc_names))
        csa = SM.query.with_entities(
            sqlfunc.sum(SM.rake), sqlfunc.sum(SM.pnl),
            sqlfunc.count(sqlfunc.distinct(SM.player_id)),
        ).filter(*csa_filters, *scope).first()
        rake = round(float(csa[0] or 0), 2)
        pnl = round(float(csa[1] or 0) + xfer_by_sa.get(csa_id, 0), 2)
        if rake or pnl or (csa[2] or 0):
            _apct = _rake_pct_for(csa_id)
            sa_summary_rows.append({
                'Super Agent': nick_map.get(csa_id, csa_id),
                'ID': csa_id,
                'שחקנים': int(csa[2] or 0),
                'Agent Rake': round(rake * _apct / 100, 2) if _apct is not None else '',
                'Rake': rake, 'P&L': pnl,
            })
    sa_summary_rows.sort(key=lambda r: r['Rake'], reverse=True)
    if sa_summary_rows:
        sa_summary_rows.append({
            'Super Agent': 'סה"כ', 'ID': '',
            'שחקנים': sum(r['שחקנים'] for r in sa_summary_rows),
            'Agent Rake': round(sum(r['Agent Rake'] for r in sa_summary_rows
                                    if isinstance(r.get('Agent Rake'), (int, float))), 2),
            'Rake': round(sum(r['Rake'] for r in sa_summary_rows), 2),
            'P&L': round(sum(r['P&L'] for r in sa_summary_rows), 2),
        })

    # Per-Agent summary — regular agents (sa_id in scope, agent_id present).
    agent_filters = [
        SM.sa_id.in_(_scope_sa_ids), and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''),
        SM.agent_id != '', SM.agent_id != '-', SM.agent_id.isnot(None),
    ]
    if _mc_names:
        agent_filters.append(SM.club.notin_(_mc_names))
    agent_stats = SM.query.with_entities(
        SM.agent_id,
        sqlfunc.sum(SM.rake), sqlfunc.sum(SM.pnl),
        sqlfunc.count(sqlfunc.distinct(SM.player_id)),
    ).filter(*agent_filters, *scope).group_by(SM.agent_id).all()
    agent_summary_rows = []
    for ag in agent_stats:
        rake = round(float(ag[1] or 0), 2)
        pnl = round(float(ag[2] or 0) + xfer_by_agent.get(ag[0], 0), 2)
        _apct = _rake_pct_for(ag[0])
        agent_summary_rows.append({
            'סוכן': nick_map.get(ag[0], ag[0]),
            'ID': ag[0],
            'שחקנים': int(ag[3] or 0),
            'Agent Rake': round(rake * _apct / 100, 2) if _apct is not None else '',
            'Rake': rake, 'P&L': pnl,
        })
    agent_summary_rows.sort(key=lambda r: r['Rake'], reverse=True)
    if agent_summary_rows:
        agent_summary_rows.append({
            'סוכן': 'סה"כ', 'ID': '',
            'שחקנים': sum(r['שחקנים'] for r in agent_summary_rows),
            'Agent Rake': round(sum(r['Agent Rake'] for r in agent_summary_rows
                                    if isinstance(r.get('Agent Rake'), (int, float))), 2),
            'Rake': round(sum(r['Rake'] for r in agent_summary_rows), 2),
            'P&L': round(sum(r['P&L'] for r in agent_summary_rows), 2),
        })

    # Totals for clubs & expenses sheets
    if club_rows:
        club_rows.append({
            'מועדון': 'סה"כ',
            'Rake': round(sum(r['Rake'] for r in club_rows), 2),
            'P&L': round(sum(r['P&L'] for r in club_rows), 2),
            'אחוז בעל המועדון %': '',
            'נטו לבעל המועדון': round(sum(r['נטו לבעל המועדון'] for r in club_rows), 2),
            'נשאר אצלי': round(sum(r.get('נשאר אצלי', 0) for r in club_rows), 2),
        })
    if expense_rows:
        expense_rows.append({
            'הוצאה': 'סה"כ',
            'סכום': round(sum(r['סכום'] for r in expense_rows), 2),
            'תאריך': '',
        })

    sheets = {'סיכום חשבון': summary}
    if sa_summary_rows:
        sheets['סיכום Super Agents'] = sa_summary_rows
    if agent_summary_rows:
        sheets['סיכום סוכנים'] = agent_summary_rows
    if club_rows:
        sheets['מועדונים'] = club_rows
    if expense_rows:
        sheets['הוצאות'] = expense_rows

    suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    sheets = _apply_hide_breakdown(sheets, _hide_breakdown_pct(sa_id))
    _acct_pids = [r[0] for r in DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id).filter(or_(
        DailyPlayerStats.sa_id.in_(_scope_sa_ids),
        DailyPlayerStats.agent_id.in_(_scope_sa_ids))).distinct().all()] + list(_scope_sa_ids)
    return _make_excel(sheets, f'{current_user.username}{suffix}_account.xlsx',
                       period_label=period_label, transfer_pids=_acct_pids)


@main_bp.route('/export/agent/single/<agent_id>')
@login_required
def export_single_agent(agent_id):
    """Export a single agent's players report."""
    if current_user.role not in ('agent', 'admin', 'club') :
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, ArchivedPlayerStats
    from app.union_data import get_transfer_adjustments
    from sqlalchemy import func as sqlfunc, or_

    # Parse ?dates= filter (shared with dashboards)
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    if use_archive and archive_period_id:
        StatsModel = ArchivedPlayerStats
        base_filters = [_archive_filter(ArchivedPlayerStats, archive_buckets),
                        and_(ArchivedPlayerStats.role != 'Name Entry', ArchivedPlayerStats.role.isnot(None), ArchivedPlayerStats.role != '')]
    else:
        StatsModel = DailyPlayerStats
        base_filters = [and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')]
        if upload_ids_filter:
            base_filters.append(DailyPlayerStats.upload_id.in_(upload_ids_filter))
        elif had_date_filter:
            # Dates were requested but didn't resolve to any upload → return empty, don't silently fall back
            base_filters.append(DailyPlayerStats.upload_id == -1)

    # Get all players under this agent/SA (by agent_id or sa_id), grouped by
    # (player_id, agent_id) so a player who played through two agents is SPLIT
    # per agent (matching the on-screen agent card) instead of lumped onto
    # max(agent_id). _split_rows_by_agent folds no-attribution rows onto the
    # player's primary agent here.
    _raw_players = StatsModel.query.with_entities(
        StatsModel.player_id, StatsModel.agent_id,
        sqlfunc.max(StatsModel.nickname), sqlfunc.max(StatsModel.club),
        sqlfunc.sum(StatsModel.pnl), sqlfunc.sum(StatsModel.rake),
        sqlfunc.sum(StatsModel.hands),
    ).filter(
        or_(StatsModel.agent_id == agent_id, StatsModel.sa_id == agent_id),
        *base_filters
    ).group_by(StatsModel.player_id, StatsModel.agent_id).all()
    _cur_ag = _current_agent_map([r[0] for r in _raw_players], StatsModel,
                                 archive_buckets if use_archive else None)
    # helper shape: (pid, agent_id, nick, club, role, pnl, rake, hands)
    players = _split_rows_by_agent(
        [(r[0], r[1], r[2], r[3], '', r[4], r[5], r[6]) for r in _raw_players],
        _cur_ag)
    # players rows: (pid, nick, club, agent, role, pnl, rake, hands)

    # Transfer adjustments only apply to the unfiltered cumulative view.
    # Keyed on had_date_filter (matches the on-screen agent card) so the export
    # and the dashboard row agree on when settlements are included.
    xfer_adj = get_transfer_adjustments([p[0] for p in players]) if not had_date_filter else {}

    # Agent/SA nickname (look in both active and archive)
    agent_nick = StatsModel.query.with_entities(
        sqlfunc.max(StatsModel.nickname)
    ).filter(StatsModel.player_id == agent_id).scalar() or agent_id

    # Nickname lookup
    all_nicks = dict(StatsModel.query.with_entities(
        StatsModel.player_id, sqlfunc.max(StatsModel.nickname)
    ).group_by(StatsModel.player_id).all())

    import re
    full_mode = request.args.get('mode') == 'full'

    all_rows = []
    agent_groups = {}
    agent_name_to_id = {}   # sub-agent nick → its id, for the Agent-Rake % lookup
    direct_rows = []
    _xfer_seen = set()   # apply each player's settlement once across his split rows
    for p in players:
        pid = p[0]
        raw_pnl = round(float(p[5] or 0), 2)
        adj = xfer_adj.get(pid, 0) if pid not in _xfer_seen else 0
        _xfer_seen.add(pid)
        ag = p[3]
        ag_name = all_nicks.get(ag, ag) if ag and ag != '-' and ag != agent_id else ''
        row = {
            'שחקן': p[1], 'ID': pid, 'קלאב': p[2],
            'סוכן': ag_name,
            'רווח/הפסד': round(raw_pnl + adj, 2),
            'Rake': round(float(p[6] or 0), 2),
        }
        all_rows.append(row)
        if ag_name:
            if ag_name not in agent_groups:
                agent_groups[ag_name] = []
            agent_groups[ag_name].append(row)
            agent_name_to_id.setdefault(ag_name, ag)
        else:
            direct_rows.append(row)

    sheets = {}
    # Agent-Rake %: each sheet keyed to its own agent. Sub-agent sheets use the
    # sub-agent's %, the report agent's own players use the report agent's %.
    pct_by_sheet = {}
    mtt_pct_by_sheet = {}

    if full_mode:
        # Single sheet with all players sorted by rake
        all_rows.sort(key=lambda x: x['Rake'], reverse=True)
        all_rows.append({
            'שחקן': 'סה"כ', 'ID': '', 'קלאב': '', 'סוכן': '',
            'רווח/הפסד': round(sum(r['רווח/הפסד'] for r in all_rows), 2),
            'Rake': round(sum(r['Rake'] for r in all_rows), 2),
        })
        sheets[agent_nick[:31]] = all_rows
        pct_by_sheet[agent_nick[:31]] = _rake_pct_for(agent_id)
        mtt_pct_by_sheet[agent_nick[:31]] = _rake_pcts_for(agent_id)[1]
    else:
        # Sheet per sub-agent
        for ag_name, ag_rows in sorted(agent_groups.items(), key=lambda x: sum(r['Rake'] for r in x[1]), reverse=True):
            ag_rows_clean = [{'שחקן': r['שחקן'], 'ID': r['ID'], 'קלאב': r['קלאב'],
                              'רווח/הפסד': r['רווח/הפסד'], 'Rake': r['Rake']} for r in ag_rows]
            ag_rows_clean.sort(key=lambda x: x['Rake'], reverse=True)
            ag_rows_clean.append({
                'שחקן': 'סה"כ', 'ID': '', 'קלאב': '',
                'רווח/הפסד': round(sum(r['רווח/הפסד'] for r in ag_rows_clean), 2),
                'Rake': round(sum(r['Rake'] for r in ag_rows_clean), 2),
            })
            safe_name = re.sub(r'[\[\]\*\?:/\\]', '', ag_name)[:31] or 'Agent'
            sheets[safe_name] = ag_rows_clean
            pct_by_sheet[safe_name] = _rake_pct_for(agent_name_to_id.get(ag_name))
            mtt_pct_by_sheet[safe_name] = _rake_pcts_for(agent_name_to_id.get(ag_name))[1]

        if direct_rows:
            dr_clean = [{'שחקן': r['שחקן'], 'ID': r['ID'], 'קלאב': r['קלאב'],
                         'רווח/הפסד': r['רווח/הפסד'], 'Rake': r['Rake']} for r in direct_rows]
            dr_clean.sort(key=lambda x: x['Rake'], reverse=True)
            dr_clean.append({
                'שחקן': 'סה"כ', 'ID': '', 'קלאב': '',
                'רווח/הפסד': round(sum(r['רווח/הפסד'] for r in dr_clean), 2),
                'Rake': round(sum(r['Rake'] for r in dr_clean), 2),
            })
            sheets['שחקנים ישירים'] = dr_clean
            pct_by_sheet['שחקנים ישירים'] = _rake_pct_for(agent_id)
            mtt_pct_by_sheet['שחקנים ישירים'] = _rake_pcts_for(agent_id)[1]

    if not sheets:
        sheets[agent_nick[:31]] = []

    sheets = _insert_agent_rake(
        sheets, pct_by_sheet, mtt_pct_by_sheet,
        _mtt_by_player(use_archive, archive_buckets, upload_ids_filter))
    suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    return _make_excel(sheets, f'{agent_nick}{suffix}_players.xlsx', period_label=period_label,
                       transfer_pids=[p[0] for p in players])


@main_bp.route('/export/agent/players')
@login_required
def export_agent_players():
    """Export all agent's players, agents, SAs, clubs with rake % and totals.

    Honors ?dates= — all stats (players, sub-agents, child SAs, clubs) are
    limited to the selected upload dates. Transfers are only applied in the
    all-time view."""
    view_as_id = request.args.get('view_as') if current_user.role == 'admin' else None
    if view_as_id:
        sa_id = view_as_id
    elif current_user.role == 'agent' and current_user.player_id:
        sa_id = current_user.player_id
    else:
        return redirect(url_for('main.dashboard'))

    from app.models import (SAHierarchy, SARakeConfig, DailyPlayerStats,
                            ArchivedPlayerStats, RakeConfig)
    from app.union_data import get_members_hierarchy, get_transfer_adjustments
    from sqlalchemy import func as sqlfunc
    all_sa_ids = [sa_id]
    child_sa_ids = [h.child_sa_id for h in SAHierarchy.query.filter_by(parent_sa_id=sa_id).all()]
    all_sa_ids.extend(child_sa_ids)

    # Date filter
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    if use_archive and archive_period_id:
        SM = ArchivedPlayerStats
        scope = [_archive_filter(SM, archive_buckets)]
    else:
        SM = DailyPlayerStats
        scope = []
        if upload_ids_filter:
            scope.append(SM.upload_id.in_(upload_ids_filter))

    # Unified scope predicate — row is in scope iff sa_id/agent_id in
    # hierarchy OR club in managed clubs. Every row counted once.
    from app.union_data import get_agent_scope
    from sqlalchemy import or_ as _or, and_ as _and
    _scope_sa_ids, _mc_names, _po_clubs = get_agent_scope(sa_id)
    _scope_preds = [SM.sa_id.in_(_scope_sa_ids), SM.agent_id.in_(_scope_sa_ids)]
    if _mc_names:
        _scope_preds.append(SM.club.in_(_mc_names))
    if _po_clubs:
        _scope_preds.append(_and(SM.club.in_(_po_clubs),
                                 SM.player_id == sa_id))
    # House-club rows permanently claimed into this box (`HouseClubClaim`).
    # They carry no sa_id/agent_id of their own, so without this the export
    # would come out short against the card total.
    from app.union_data import house_club_claim_preds as _hccp
    _scope_preds.extend(_hccp(SM, _scope_sa_ids))

    # Nickname map (always from active data — needed for resolving names even
    # when archive filter returns no rows for the SA itself)
    all_nicks = dict(DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).group_by(DailyPlayerStats.player_id).all())

    sheets = {}

    # ── Sheet 1: My Players (direct) ──
    # Group by (player_id, sa_id, agent_id) — NOT max() — so a player who
    # played through two agents (or split between a child SA and the parent)
    # is itemised per agent/SA with his share instead of lumped onto one.
    players = SM.query.with_entities(
        SM.player_id, sqlfunc.max(SM.nickname),
        sqlfunc.max(SM.club), SM.sa_id,
        SM.agent_id,
        sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
        sqlfunc.sum(SM.hands),
    ).filter(
        _or(*_scope_preds), and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''), *scope,
    ).group_by(SM.player_id, SM.sa_id, SM.agent_id).all()

    # Transfers only apply to the unfiltered (all-time) view
    xfer_adj = get_transfer_adjustments([p[0] for p in players]) if not had_date_filter else {}
    rake_ref = _collection_rake_by_player([p[0] for p in players]) if not had_date_filter else {}

    # Per-entity transfer sums so the agent/SA/club rollup sheets net transfers
    # the same way the per-player sheets do — otherwise the same player shows a
    # raw number in the rollup but a net number in their own sheet. Keyed off the
    # already-computed xfer_adj (player_id -> adjustment).
    _agent_xfer, _sa_xfer, _club_xfer = {}, {}, {}
    _xfer_ent_seen = set()   # a split player must not add his transfer twice
    for _p in players:
        if _p[0] in _xfer_ent_seen:
            continue
        _adj = xfer_adj.get(_p[0], 0)
        if not _adj:
            continue
        _xfer_ent_seen.add(_p[0])
        _aid = _p[4] if _p[4] and _p[4] != '-' else None
        if _aid:
            _agent_xfer[_aid] = round(_agent_xfer.get(_aid, 0) + _adj, 2)
        if _p[3]:
            _sa_xfer[_p[3]] = round(_sa_xfer.get(_p[3], 0) + _adj, 2)
        if _p[2]:
            _club_xfer[_p[2]] = round(_club_xfer.get(_p[2], 0) + _adj, 2)

    # Group players: by agent, by child SA, or direct
    agent_groups = {}  # agent_name -> [players]
    child_sa_groups = {}  # child_sa_name -> [players]
    direct_players = []
    _row_xfer_seen = set()   # settlement + rake-refund applied once per player
    for p in players:
        player_sa = p[3]  # sa_id of this player
        ag_id = p[4] if p[4] and p[4] != '-' else None
        ag_name = all_nicks.get(ag_id, ag_id) if ag_id else None
        raw_pnl = round(float(p[5] or 0), 2)
        _once = p[0] not in _row_xfer_seen
        _row_xfer_seen.add(p[0])
        _pnl = round(raw_pnl + (xfer_adj.get(p[0], 0) if _once else 0), 2)
        _rr = rake_ref.get(p[0], 0) if _once else 0
        row = {
            'שחקן': p[1], 'ID': p[0], 'קלאב': p[2],
            'P&L': _pnl,
            'Rake': round(float(p[6] or 0), 2),
            'קבלת רייק': round(_rr, 2),
            'סה"כ לתשלום': round(_pnl + _rr, 2),
        }
        # Check if player belongs to a child SA (not the parent SA)
        if player_sa in child_sa_ids:
            csa_name = all_nicks.get(player_sa, player_sa)
            if csa_name not in child_sa_groups:
                child_sa_groups[csa_name] = []
            child_sa_groups[csa_name].append(row)
        elif ag_name and ag_name != all_nicks.get(sa_id, sa_id):
            if ag_name not in agent_groups:
                agent_groups[ag_name] = []
            agent_groups[ag_name].append(row)
        else:
            direct_players.append(row)

    # Helper: find rake % for an agent/SA by player_id
    def _get_rake_pct(entity_id):
        rc = RakeConfig.query.filter_by(entity_id=entity_id).first()
        return rc.rake_percent if rc else 0

    # Reverse lookup: agent name -> agent player_id
    nicks_to_id = {v: k for k, v in all_nicks.items()}

    # Agent-Rake % per player-list sheet (each sub-agent by its own %).
    pct_by_sheet = {}
    mtt_pct_by_sheet = {}

    # Create sheet per agent
    for ag_name, ag_players in sorted(agent_groups.items(), key=lambda x: sum(r['Rake'] for r in x[1]), reverse=True):
        ag_players.sort(key=lambda x: x['Rake'], reverse=True)
        total_rake = round(sum(r['Rake'] for r in ag_players), 2)
        ag_players.append({
            'שחקן': 'סה"כ', 'ID': '', 'קלאב': '',
            'P&L': round(sum(r['P&L'] for r in ag_players), 2),
            'Rake': total_rake,
            'קבלת רייק': round(sum(r['קבלת רייק'] for r in ag_players), 2),
            'סה"כ לתשלום': round(sum(r['סה"כ לתשלום'] for r in ag_players), 2),
        })
        ag_pid = nicks_to_id.get(ag_name, '')
        pct = _get_rake_pct(ag_pid) if ag_pid else 0
        if pct:
            ag_players.append({
                'שחקן': f'נטו סוכן ({pct}%)', 'ID': '', 'קלאב': '',
                'P&L': '', 'Rake': round(total_rake * pct / 100, 2),
                'קבלת רייק': '', 'סה"כ לתשלום': '',
            })
        sheets[ag_name[:31]] = ag_players
        pct_by_sheet[ag_name[:31]] = _rake_pct_for(ag_pid)
        mtt_pct_by_sheet[ag_name[:31]] = _rake_pcts_for(ag_pid)[1]

    # Create sheet per child SA
    import re
    for csa_name, csa_players in sorted(child_sa_groups.items(), key=lambda x: sum(r['Rake'] for r in x[1]), reverse=True):
        csa_players.sort(key=lambda x: x['Rake'], reverse=True)
        total_rake = round(sum(r['Rake'] for r in csa_players), 2)
        csa_players.append({
            'שחקן': 'סה"כ', 'ID': '', 'קלאב': '',
            'P&L': round(sum(r['P&L'] for r in csa_players), 2),
            'Rake': total_rake,
            'קבלת רייק': round(sum(r['קבלת רייק'] for r in csa_players), 2),
            'סה"כ לתשלום': round(sum(r['סה"כ לתשלום'] for r in csa_players), 2),
        })
        csa_pid = nicks_to_id.get(csa_name, '')
        pct = _get_rake_pct(csa_pid) if csa_pid else 0
        if pct:
            csa_players.append({
                'שחקן': f'נטו סוכן ({pct}%)', 'ID': '', 'קלאב': '',
                'P&L': '', 'Rake': round(total_rake * pct / 100, 2),
                'קבלת רייק': '', 'סה"כ לתשלום': '',
            })
        safe_name = re.sub(r'[\[\]\*\?:/\\]', '', csa_name)[:31] or 'SA'
        sheets[safe_name] = csa_players
        pct_by_sheet[safe_name] = _rake_pct_for(csa_pid)
        mtt_pct_by_sheet[safe_name] = _rake_pcts_for(csa_pid)[1]

    # Direct players sheet
    if direct_players:
        direct_players.sort(key=lambda x: x['Rake'], reverse=True)
        direct_players.append({
            'שחקן': 'סה"כ', 'ID': '', 'קלאב': '',
            'P&L': round(sum(r['P&L'] for r in direct_players), 2),
            'Rake': round(sum(r['Rake'] for r in direct_players), 2),
            'קבלת רייק': round(sum(r['קבלת רייק'] for r in direct_players), 2),
            'סה"כ לתשלום': round(sum(r['סה"כ לתשלום'] for r in direct_players), 2),
        })
        sheets['שחקנים ישירים'] = direct_players
        pct_by_sheet['שחקנים ישירים'] = _rake_pct_for(sa_id)
        mtt_pct_by_sheet['שחקנים ישירים'] = _rake_pcts_for(sa_id)[1]

    # ── Sheet 2: My Agents ──
    _agent_filters = [
        SM.sa_id.in_(all_sa_ids), and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''),
        SM.agent_id != '', SM.agent_id != '-',
    ]
    if _mc_names:
        _agent_filters.append(SM.club.notin_(_mc_names))
    agent_stats = SM.query.with_entities(
        SM.agent_id,
        sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
        sqlfunc.sum(SM.hands), sqlfunc.count(sqlfunc.distinct(SM.player_id)),
    ).filter(*_agent_filters, *scope).group_by(SM.agent_id).all()

    agent_rows = []
    for ag in agent_stats:
        ag_name = all_nicks.get(ag[0], ag[0])
        rc = RakeConfig.query.filter_by(entity_type='agent', entity_id=ag[0]).first()
        rake_pct = rc.rake_percent if rc else 0
        rake = round(float(ag[2] or 0), 2)
        agent_rows.append({
            'סוכן': ag_name, 'ID': ag[0], 'שחקנים': int(ag[4] or 0),
            'P&L': round(float(ag[1] or 0) + _agent_xfer.get(ag[0], 0), 2), 'Rake': rake,
            'אחוז רייק %': rake_pct,
        })
    agent_rows.sort(key=lambda x: x['Rake'], reverse=True)
    if agent_rows:
        agent_rows.append({
            'סוכן': 'סה"כ', 'ID': '', 'שחקנים': sum(r['שחקנים'] for r in agent_rows),
            'P&L': round(sum(r['P&L'] for r in agent_rows), 2),
            'Rake': round(sum(r['Rake'] for r in agent_rows), 2),
            'אחוז רייק %': '',
        })
    sheets['סוכנים'] = agent_rows

    # ── Sheet 3: My Super Agents ──
    sa_rows = []
    for csa_id in child_sa_ids:
        _csa_filters = [SM.sa_id == csa_id, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
        if _mc_names:
            _csa_filters.append(SM.club.notin_(_mc_names))
        sa_data = SM.query.with_entities(
            sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
            sqlfunc.sum(SM.hands), sqlfunc.count(sqlfunc.distinct(SM.player_id)),
        ).filter(*_csa_filters, *scope).first()
        sa_name = all_nicks.get(csa_id, csa_id)
        rc = RakeConfig.query.filter_by(entity_type='agent', entity_id=csa_id).first()
        rake_pct = rc.rake_percent if rc else 0
        rake = round(float(sa_data[1] or 0), 2)
        sa_rows.append({
            'Super Agent': sa_name, 'ID': csa_id, 'שחקנים': int(sa_data[3] or 0),
            'P&L': round(float(sa_data[0] or 0) + _sa_xfer.get(csa_id, 0), 2), 'Rake': rake,
            'אחוז רייק %': rake_pct,
        })
    sa_rows.sort(key=lambda x: x['Rake'], reverse=True)
    if sa_rows:
        sa_rows.append({
            'Super Agent': 'סה"כ', 'ID': '', 'שחקנים': sum(r['שחקנים'] for r in sa_rows),
            'P&L': round(sum(r['P&L'] for r in sa_rows), 2),
            'Rake': round(sum(r['Rake'] for r in sa_rows), 2),
            'אחוז רייק %': '',
        })
    if sa_rows:
        sheets['Super Agents'] = sa_rows

    # ── Sheet 4: My Clubs ──
    rake_cfgs = SARakeConfig.query.filter_by(sa_id=sa_id).filter(SARakeConfig.managed_club_id.isnot(None)).all()
    if rake_cfgs:
        clubs_data, _ = get_members_hierarchy()
        club_id_to_name = {c['club_id']: c['name'] for c in clubs_data}
        club_rows = []
        for cfg in rake_cfgs:
            name = club_id_to_name.get(cfg.managed_club_id)
            if not name:
                continue
            cr = SM.query.with_entities(
                sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
                sqlfunc.sum(SM.hands), sqlfunc.count(sqlfunc.distinct(SM.player_id)),
                sqlfunc.sum(SM.mtt_rake),
            ).filter(SM.club == name, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''), *scope).first()
            club_rc = RakeConfig.query.filter(RakeConfig.entity_type == 'club', db.or_(RakeConfig.entity_id == cfg.managed_club_id, RakeConfig.entity_name == cfg.managed_club_id)).first()
            agent_pct = club_rc.rake_percent if club_rc else 0
            agent_mtt_pct = getattr(club_rc, 'mtt_rake_percent', None)
            rake = round(float(cr[1] or 0), 2)
            mtt = round(min(float(cr[4] or 0), max(rake, 0.0)), 2)
            # Honours a club's own tournament rate; NULL = one rate on all.
            agent_net = _agent_rake_amount(rake, mtt, agent_pct, agent_mtt_pct)
            club_net = round(rake - agent_net, 2)               # the club's share
            _crow = {
                'מועדון': name, 'שחקנים': int(cr[3] or 0),
                'P&L': round(float(cr[0] or 0) + _club_xfer.get(name, 0), 2), 'Rake': rake,
                'אחוז בעל המועדון %': agent_pct, 'נטו לבעל המועדון': agent_net, 'נשאר אצלי': club_net,
            }
            if agent_mtt_pct is not None:
                _crow['אחוז טורנירים %'] = agent_mtt_pct
                _crow['רייק טורנירים'] = mtt
            club_rows.append(_crow)
        club_rows.sort(key=lambda x: x['Rake'], reverse=True)
        if club_rows:
            club_rows.append({
                'מועדון': 'סה"כ', 'שחקנים': sum(r['שחקנים'] for r in club_rows),
                'P&L': round(sum(r['P&L'] for r in club_rows), 2),
                'Rake': round(sum(r['Rake'] for r in club_rows), 2),
                'אחוז בעל המועדון %': '', 'נטו לבעל המועדון': round(sum(r['נטו לבעל המועדון'] for r in club_rows), 2),
                'נשאר אצלי': round(sum(r.get('נשאר אצלי', 0) for r in club_rows), 2),
            })
        sheets['מועדונים'] = club_rows

    suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    sheets = _insert_agent_rake(
        sheets, pct_by_sheet, mtt_pct_by_sheet,
        _mtt_by_player(use_archive, archive_buckets, upload_ids_filter))
    sheets = _apply_hide_breakdown(sheets, _hide_breakdown_pct(sa_id))
    return _make_excel(sheets, f'{current_user.username}{suffix}_players.xlsx',
                       period_label=period_label, transfer_pids=[p[0] for p in players])


def _full_box_pdf(rows, columns, agent_name, period_label, generated):
    """Render the full-box report as a ready-to-print A4 (landscape) PDF.

    Same data as the Excel export. Hebrew is right-to-left, so we (a) reverse
    the column order to read right→left and (b) run each cell through the bidi
    algorithm (get_display) since reportlab draws glyphs left→right. Bundled
    DejaVuSans covers Hebrew + Latin + digits so it renders identically on the
    Vercel Linux runtime (no reliance on system fonts).
    """
    import os
    from flask import current_app
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer)
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.enums import TA_RIGHT, TA_CENTER
    try:
        from bidi.algorithm import get_display
    except Exception:                       # newer python-bidi exposes it at top level
        from bidi import get_display

    font_dir = os.path.join(current_app.root_path, 'static', 'fonts')
    if 'DejaVu' not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont('DejaVu', os.path.join(font_dir, 'DejaVuSans.ttf')))
        pdfmetrics.registerFont(TTFont('DejaVu-Bold', os.path.join(font_dir, 'DejaVuSans-Bold.ttf')))

    def rtl(v):
        # bidi-reorder for LTR drawing, then escape reportlab's markup chars
        # (& < >) so a value like the 'P&L' header isn't parsed as an entity.
        s = get_display(str(v if v is not None else ''))
        return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

    # Columns that hold text (right-aligned). Everything else is treated as a
    # number (centred, comma-formatted). 'Rake' may have been renamed to
    # 'הרייק שלי (X%)' by hide-breakdown — anything not in this set is numeric.
    TEXT_COLS = {'שחקן', 'ID', 'קלאב', 'Super Agent', 'סוכן'}
    # Relative column widths (keyed by the ORIGINAL column name).
    WEIGHTS = {'שחקן': 1.9, 'ID': 1.6, 'קלאב': 2.4, 'Super Agent': 1.6, 'סוכן': 1.9,
               'P&L': 1.7, 'Rake': 1.5, 'קבלת רייק': 1.4, 'סה"כ לתשלום': 1.7,
               'סה"כ תשלום לאחר רייק': 1.9, 'ידיים': 1.3}

    def is_num_col(col):
        return col not in TEXT_COLS

    def fmt_num(val):
        try:
            f = float(val)
            return f'{int(f):,}' if f == int(f) else f'{f:,.2f}'
        except (ValueError, TypeError):
            return '' if val is None else str(val)

    # Every cell is a Paragraph so long tokens WRAP inside the column instead of
    # spilling into the neighbour (fixes the agent-name overflow). Font, colour
    # and alignment live on the paragraph style, not on TableStyle.
    def pstyle(size, bold, align, color='#111111'):
        return ParagraphStyle('c', fontName='DejaVu-Bold' if bold else 'DejaVu',
                              fontSize=size, leading=size + 3, alignment=align,
                              textColor=colors.HexColor(color), splitLongWords=1,
                              wordWrap=None)

    # RTL: first logical column goes on the RIGHT → reverse display order.
    disp_cols = list(reversed(columns))

    # Column widths proportional to weights, scaled to the usable page width.
    page_w, page_h = landscape(A4)
    usable = page_w - 20 * mm
    weights = [WEIGHTS.get(c, 1.6) for c in disp_cols]
    wsum = sum(weights) or 1
    col_widths = [usable * w / wsum for w in weights]
    width_of = dict(zip(disp_cols, col_widths))

    def wrap_rtl(text, font, size, avail):
        """Break a multi-word Hebrew label into lines that fit `avail`, running
        bidi PER LINE so each wrapped line keeps the correct visual order (plain
        auto-wrap of a pre-bidi'd string flips the line order)."""
        words, lines, cur = str(text).split(' '), [], ''
        for w in words:
            trial = (cur + ' ' + w).strip()
            if cur and pdfmetrics.stringWidth(trial, font, size) > avail:
                lines.append(cur)
                cur = w
            else:
                cur = trial
        if cur:
            lines.append(cur)
        return '<br/>'.join(rtl(ln) for ln in lines)

    def cell(col, val, kind):                 # kind: 'head' | 'data' | 'total'
        num = is_num_col(col)
        align = TA_CENTER if (num or col == 'ID') else TA_RIGHT
        if kind == 'head':
            return Paragraph(wrap_rtl(col, 'DejaVu-Bold', 12, width_of.get(col, 60) - 10),
                             pstyle(12, True, align, '#1a2b6b'))
        if num:
            s = fmt_num(val)
            if kind == 'total':
                return Paragraph(s, pstyle(12, True, align))
            neg = False
            try:
                neg = float(val) < 0
            except (ValueError, TypeError):
                neg = False
            return Paragraph(s, pstyle(11, False, align, '#c0182b' if neg else '#111111'))
        # text (incl. ID)
        return Paragraph(rtl(val), pstyle(12 if kind == 'total' else 11,
                                          kind == 'total', align))

    table_data = [[cell(c, c, 'head') for c in disp_cols]]
    total_row_idx = None
    for row in rows:
        is_total = str(row.get(columns[0], '')).startswith('סה"כ')
        kind = 'total' if is_total else 'data'
        table_data.append([cell(c, row.get(c, ''), kind) for c in disp_cols])
        if is_total:
            total_row_idx = len(table_data) - 1

    style_cmds = [
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#888888')),
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#eef1fb')),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('LEFTPADDING', (0, 0), (-1, -1), 5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f6f7fb')]),
    ]
    # Grand-total row: boxed + shaded (bold handled by the cell paragraphs).
    if total_row_idx is not None:
        tr = total_row_idx
        style_cmds += [
            ('BACKGROUND', (0, tr), (-1, tr), colors.HexColor('#dfe4f7')),
            ('LINEABOVE', (0, tr), (-1, tr), 1.5, colors.HexColor('#333333')),
        ]

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4),
                            leftMargin=10 * mm, rightMargin=10 * mm,
                            topMargin=10 * mm, bottomMargin=10 * mm,
                            title=f'דוח קופסא מלאה - {agent_name}')
    title_style = ParagraphStyle('t', fontName='DejaVu-Bold', fontSize=18,
                                 alignment=TA_RIGHT, spaceAfter=4, leading=22)
    meta_style = ParagraphStyle('m', fontName='DejaVu', fontSize=11,
                                 alignment=TA_RIGHT, textColor=colors.HexColor('#444444'),
                                 spaceAfter=10, leading=15)
    meta = f'{agent_name}  |  {period_label or "כל התקופות"}  |  הופק: {generated}'
    table = Table(table_data, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle(style_cmds))
    doc.build([
        Paragraph(rtl('דוח קופסא מלאה'), title_style),
        Paragraph(rtl(meta), meta_style),
        Spacer(1, 4),
        table,
    ])
    buf.seek(0)
    fname = f'{agent_name}_full_box.pdf'
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype='application/pdf')


@main_bp.route('/export/agent/full_box')
@login_required
def export_agent_full_box():
    """Full-box report — every player under this agent's scope in ONE flat sheet.

    No per-agent / per-SA grouping. Honors ?dates= like the other agent
    exports, and uses the same scope predicate to avoid cross-channel leakage.
    """
    view_as_id = request.args.get('view_as') if current_user.role == 'admin' else None
    if view_as_id:
        sa_id = view_as_id
    elif current_user.role == 'agent' and current_user.player_id:
        sa_id = current_user.player_id
    else:
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, ArchivedPlayerStats
    from app.union_data import get_agent_scope, get_transfer_adjustments
    from sqlalchemy import func as sqlfunc, or_ as _or

    # Date filter (same logic as export_agent_players)
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    if use_archive and archive_period_id:
        SM = ArchivedPlayerStats
        scope = [_archive_filter(SM, archive_buckets)]
    else:
        SM = DailyPlayerStats
        scope = []
        if upload_ids_filter:
            scope.append(SM.upload_id.in_(upload_ids_filter))

    # Agent scope — zero-leakage rule. Use PER-PLAYER-CURRENT scope (the same
    # get_players_with_current_scope the dashboard/get_agent_totals use) for
    # the hierarchy bucket, NOT a per-row sa_id/agent_id match. A player who
    # MOVED clubs (e.g. 5424-5436: old SPC T row under Omaha, now in a tracked
    # club) must follow his CURRENT home — the per-row match wrongly kept his
    # old in-hierarchy row in this report, inflating the total vs the
    # dashboard. Managed-club rows are still claimed by club name.
    from sqlalchemy import and_ as _and
    from app.union_data import (get_players_with_current_scope,
                                get_managed_clubs_all_cfgs, get_members_hierarchy)
    from app.models import PlayerAssignment
    _scope_sa_ids, _mc_names, _po_clubs = get_agent_scope(sa_id)
    _cur_pids = get_players_with_current_scope(_scope_sa_ids, M=SM) or set()
    # Manual overrides (PlayerAssignment) attached to this hierarchy — the same
    # set get_agent_totals folds in. Without this the report under-counts an
    # admin-attached player (e.g. Pagsos's 3643-7770/1881-1458 SPC T rows).
    _known_ag = {r[0] for r in SM.query.with_entities(SM.agent_id).filter(
        SM.sa_id.in_(_scope_sa_ids), SM.agent_id.isnot(None),
        SM.agent_id != '', SM.agent_id != '-').distinct().all() if r[0]}
    _ov_targets = set(_scope_sa_ids) | _known_ag
    _ov_pids = {pa.player_id for pa in PlayerAssignment.query.all()
                if (pa.assigned_sa_id in _ov_targets) or (pa.assigned_agent_id in _ov_targets)}
    _all_pids = list(_cur_pids | _ov_pids)
    # Carve-out: a scope/override player's rows in a club owned by ANOTHER
    # card (other SA's managed club OR tracked OVERVIEW_CLUBS) belong to that
    # card, not here — mirrors get_agent_totals so totals match.
    _cd_co, _ = get_members_hierarchy()
    _c2n_co = {c['club_id']: c['name'] for c in _cd_co}
    _own_mc = set(_mc_names)
    _other_owned = set()
    for _c in get_managed_clubs_all_cfgs():
        if _c.sa_id == sa_id:
            continue
        _other_owned.add(_c2n_co.get(_c.managed_club_id) or _c.managed_club_id)
    try:
        from app.routes.admin import OVERVIEW_CLUBS as _OVC
        for _, _cid in _OVC:
            _nm = _c2n_co.get(_cid) or (_cid if SM.query.filter(SM.club == _cid).first() else None)
            if _nm:
                _other_owned.add(_nm)
    except Exception:
        pass
    _other_owned -= _own_mc
    if _other_owned:
        _scope_preds = [_and(SM.player_id.in_(_all_pids), SM.club.notin_(list(_other_owned)))]
    else:
        _scope_preds = [SM.player_id.in_(_all_pids)]
    if _mc_names:
        _scope_preds.append(SM.club.in_(_mc_names))
    if _po_clubs:
        _scope_preds.append(_and(SM.club.in_(_po_clubs),
                                 SM.player_id == sa_id))
    # House-club rows permanently claimed into this box (`HouseClubClaim`) —
    # the `_other_owned` carve-out above rightly keeps every OTHER house-club
    # row on the club's own card; a claim is the explicit exception, so it
    # goes in as its own OR'd predicate.
    from app.union_data import house_club_claim_preds as _hccp
    _scope_preds.extend(_hccp(SM, _ov_targets))

    # Nickname lookup (from active data — names are stable across archives)
    all_nicks = dict(DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).group_by(DailyPlayerStats.player_id).all())

    # Group by (player_id, club) — NOT just player_id — so a player who has
    # rows in more than one club is shown under EACH real club separately,
    # with the per-club sa_id/agent_id. The old max(club) collapsed a
    # multi-club player into one line under an alphabetically-arbitrary club
    # (e.g. BROziljero's Fredos rake 115.49 shown under "POKER GARDEN"
    # because his 0-value POKER GARDEN row sorted higher). Totals are
    # unchanged (same rows, finer grouping); pure-empty (0/0/0) club rows are
    # dropped below so a stray 0-row club doesn't add a noise line.
    players = SM.query.with_entities(
        SM.player_id, sqlfunc.max(SM.nickname),
        SM.club, sqlfunc.max(SM.agent_id),
        sqlfunc.max(SM.sa_id),
        sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
        sqlfunc.sum(SM.hands),
    ).filter(
        _or(*_scope_preds), and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''), *scope,
    ).group_by(SM.player_id, SM.club).all()
    # Drop pure-empty per-club rows (no rake, no pnl, no hands) — e.g. a
    # player listed as agent in a club where he never played.
    players = [p for p in players
               if round(float(p[5] or 0), 2) != 0 or round(float(p[6] or 0), 2) != 0 or int(p[7] or 0) != 0]

    xfer_adj = get_transfer_adjustments([p[0] for p in players]) if not had_date_filter else {}
    rake_ref = _collection_rake_by_player([p[0] for p in players]) if not had_date_filter else {}

    # Group players by Super Agent so the sheet reads as an organized list:
    # one SA's players in a block, then the next SA's, etc.
    # Consolidate to ONE row per player (unified across his clubs) — matches the
    # site's unified card. Sum game P&L/rake/hands across clubs, add the transfer
    # ONCE → net, and list the clubs he played in.
    by_player = {}
    for p in players:
        e = by_player.get(p[0])
        if e is None:
            e = by_player[p[0]] = {'nick': p[1], 'clubs': [], 'agent': '', 'sa': '',
                                   'pnl': 0.0, 'rake': 0.0, 'hands': 0}
        if p[2] and p[2] not in e['clubs']:
            e['clubs'].append(p[2])
        e['pnl'] += float(p[5] or 0)
        e['rake'] += float(p[6] or 0)
        e['hands'] += int(p[7] or 0)
        if p[3] and p[3] != '-':
            e['agent'] = p[3]
        if p[4] and p[4] != '-':
            e['sa'] = p[4]

    # Agent-Rake % per row: what the player's own agent (or SA, if he's direct
    # under one) receives = rake × that entity's %. Preloaded in one query.
    from app.models import RakeConfig as _RC
    _fb_ent_ids = set()
    for e in by_player.values():
        if e['agent']:
            _fb_ent_ids.add(e['agent'])
        if e['sa']:
            _fb_ent_ids.add(e['sa'])
    _fb_pct = {rc.entity_id: rc.rake_percent for rc in _RC.query.filter(
        _RC.entity_type.in_(['sub_agent', 'agent']),
        _RC.entity_id.in_(list(_fb_ent_ids))).all()} if _fb_ent_ids else {}

    def _fb_row_pct(e):
        if e['agent'] and e['agent'] in _fb_pct:
            return _fb_pct[e['agent']]
        if e['sa'] and e['sa'] in _fb_pct:
            return _fb_pct[e['sa']]
        return None

    sa_groups = {}  # sa_name -> [row dicts]
    for pid, e in by_player.items():
        sa_name = all_nicks.get(e['sa'], e['sa']) if e['sa'] else ''
        ag_name = all_nicks.get(e['agent'], e['agent']) if e['agent'] else ''
        _pnl = round(e['pnl'] + xfer_adj.get(pid, 0), 2)   # net = game + transfer
        _rr = rake_ref.get(pid, 0)
        _apct = _fb_row_pct(e)
        row = {
            'שחקן': e['nick'],
            'ID': pid,
            'קלאב': ', '.join(e['clubs']),
            'Super Agent': sa_name,
            'סוכן': ag_name,
            'P&L': _pnl,
            'Agent Rake': round(e['rake'] * _apct / 100, 2) if _apct is not None else '',
            'Rake': round(e['rake'], 2),
            'קבלת רייק': round(_rr, 2),
            'סה"כ לתשלום': round(_pnl + _rr, 2),
            'ידיים': e['hands'],
        }
        sa_groups.setdefault(sa_name, []).append(row)

    # Manager self-line(s): a transfer whose counterparty is the manager's OWN
    # identity (an SA/agent id) has no player row, so add an explicit line here.
    # This makes the sheet reconcile with the dashboard card (get_agent_totals,
    # which folds these in) and lets the reader see WHERE a manager-level
    # transfer amount comes from instead of an unexplained shift in the total.
    _mgr_ids = set()
    if not had_date_filter:
        _mgr_ids = (set(_scope_sa_ids) | _known_ag) - {p[0] for p in players}
        _mgr_adj = get_transfer_adjustments(list(_mgr_ids)) if _mgr_ids else {}
        for _mid, _amt in _mgr_adj.items():
            _amt = round(_amt, 2)
            if _amt == 0:
                continue
            _mnick = all_nicks.get(_mid, _mid)
            sa_groups.setdefault(_mnick, []).append({
                'שחקן': _mnick + ' (העברה)',
                'ID': _mid, 'קלאב': '', 'Super Agent': _mnick, 'סוכן': '',
                'P&L': _amt, 'Agent Rake': '', 'Rake': 0.0, 'קבלת רייק': 0.0,
                'סה"כ לתשלום': _amt, 'ידיים': 0,
            })

    # Sort SAs by total rake desc; within each SA sort players by rake desc.
    # Empty-SA bucket is forced to the end so named SAs read as a list first.
    sa_order = sorted(
        sa_groups.items(),
        key=lambda kv: (kv[0] == '', -sum(r['Rake'] for r in kv[1])),
    )

    rows = []
    for sa_name, sa_rows in sa_order:
        # Within each SA, sub-group by Agent (סוכן). Named agents first by
        # total rake desc; the "no-agent" bucket (direct-under-SA players)
        # lands last.
        ag_groups = {}  # agent_name -> [row dicts]
        for r in sa_rows:
            ag_groups.setdefault(r['סוכן'], []).append(r)
        ag_order = sorted(
            ag_groups.items(),
            key=lambda kv: (kv[0] == '', -sum(r['Rake'] for r in kv[1])),
        )
        for _ag_name, ag_rows in ag_order:
            ag_rows.sort(key=lambda r: r['Rake'], reverse=True)
            rows.extend(ag_rows)

    if rows:
        # Grand total row — label matches the exact 'סה"כ' string so
        # _make_excel applies its bold-total formatting to it.
        data_rows = [r for r in rows if not str(r['שחקן']).startswith('סה"כ')]
        rows.append({
            'שחקן': 'סה"כ', 'ID': '', 'קלאב': '', 'Super Agent': '', 'סוכן': '',
            'P&L': round(sum(r['P&L'] for r in data_rows), 2),
            'Agent Rake': round(sum(r['Agent Rake'] for r in data_rows
                                    if isinstance(r.get('Agent Rake'), (int, float))), 2),
            'Rake': round(sum(r['Rake'] for r in data_rows), 2),
            'קבלת רייק': round(sum(r['קבלת רייק'] for r in data_rows), 2),
            'סה"כ לתשלום': round(sum(r['סה"כ לתשלום'] for r in data_rows), 2),
            'ידיים': sum(r['ידיים'] for r in data_rows),
        })

    suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    sheets = _apply_hide_breakdown({'קופסא מלאה': rows}, _hide_breakdown_pct(sa_id))
    # Full rake only for the agents on that list — applied before the PDF
    # branch so both downloads of this report carry the same columns.
    if sa_id in FULL_BOX_NO_AGENT_RAKE:
        sheets = _drop_agent_rake(sheets)

    # Ready-to-print A4 PDF (large fonts) — identical data to the Excel, but a
    # downloaded file the agent can print without the browser print dialog.
    # Triggered from the same "דוח קופסא מלאה" button via ?format=pdf.
    if request.args.get('format') == 'pdf':
        from datetime import datetime as _dt
        pdf_rows = sheets.get('קופסא מלאה', [])
        # Kenny777's report gets a manager-tailored layout: add a
        # "total payment after rake" column = P&L (רווח/הפסד) + the entity's
        # rakeback (his own Rake × the % he receives in rake-management), and
        # drop the hands + club columns he doesn't need.
        # The % is looked up the SAME way the dashboard resolves it: a pure
        # player is entity_type='player', but an agent/sub-agent (e.g. niminimi,
        # an agent under Kenny) is entity_type in ('agent','sub_agent') — so a
        # player-only lookup returned 0 for him. Check all three; agent/sub_agent
        # wins if an id somehow carries both.
        if sa_id == '7526-3392' and pdf_rows:
            from app.models import RakeConfig
            _player_pct = {rc.entity_id: (rc.rake_percent or 0)
                           for rc in RakeConfig.query.filter_by(entity_type='player').all()}
            _agent_pct = {rc.entity_id: (rc.rake_percent or 0)
                          for rc in RakeConfig.query.filter(
                              RakeConfig.entity_type.in_(['agent', 'sub_agent'])).all()}

            def _pct_for(pid):
                return _agent_pct[pid] if pid in _agent_pct else _player_pct.get(pid, 0)

            def _money(x):
                x = float(x or 0)
                return f'{int(x):,}' if x == int(x) else f'{x:,.2f}'

            _new_rows, _rb_sum = [], 0.0
            for _r in pdf_rows:
                _is_total = str(_r.get('שחקן', '')).startswith('סה"כ')
                if _is_total:
                    _rb, _pct = round(_rb_sum, 2), None
                else:
                    _pct = _pct_for(_r.get('ID'))
                    _rb = round(float(_r.get('Rake') or 0) * _pct / 100.0, 2)
                    _rb_sum += _rb
                _after = round(float(_r.get('P&L') or 0) + _rb, 2)
                _nr = {}
                for _k, _v in _r.items():
                    if _k in ('ידיים', 'קלאב', 'Agent Rake'):
                        continue
                    if _k == 'Rake' and _rb and not _is_total:
                        # rake, with the % he receives shown in a small green line
                        # below it (markup rendered by the cell Paragraph)
                        _nr[_k] = (f'{_money(_v)}<br/>'
                                   f'<font size="8" color="#1a7f37">({_pct:g}%)</font>')
                    elif _k == 'קבלת רייק' and _rb:
                        # the net rakeback amount he actually receives (was 0)
                        _nr[_k] = _rb
                    else:
                        _nr[_k] = _v
                    if _k == 'סה"כ לתשלום':
                        _nr['סה"כ תשלום לאחר רייק'] = _after
                _new_rows.append(_nr)
            pdf_rows = _new_rows
        columns = list(pdf_rows[0].keys()) if pdf_rows else []
        return _full_box_pdf(pdf_rows, columns,
                             agent_name=current_user.username,
                             period_label=period_label,
                             generated=_dt.now().strftime('%d/%m/%Y %H:%M'))

    return _make_excel(sheets,
                       f'{current_user.username}{suffix}_full_box.xlsx',
                       period_label=period_label, transfer_pids=[p[0] for p in players] + list(_mgr_ids))


@main_bp.route('/export/agent/club/<club_id>')
@login_required
def export_agent_club(club_id):
    """Export specific club details - SAs, Agents, Players.

    Honors ?dates= — limits to the selected upload dates."""
    if current_user.role not in ('agent', 'admin') or (current_user.role == 'agent' and not current_user.player_id):
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, ArchivedPlayerStats
    from app.union_data import get_members_hierarchy, get_transfer_adjustments
    from sqlalchemy import func as sqlfunc
    import re

    # Resolve the club name that DailyPlayerStats/ArchivedPlayerStats actually
    # uses. Priority order:
    #   1. ?name= — the dashboard tells us the resolved name directly. This
    #      is the most reliable source because the dashboard rendered the
    #      card with this exact name; it must match the DB rows.
    #   2. resolve_club_name(club_id) — fall back to Excel hierarchy / DB /
    #      SARakeConfig lookup if no name was passed (or the dashboard JS
    #      is from a stale browser cache that doesn't include the name).
    #   3. club_id verbatim — last-resort lenient mode so we never block the
    #      export with "מועדון לא נמצא" for a card the user can clearly see.
    from app.union_data import resolve_club_name
    club_name = request.args.get('name') or resolve_club_name(club_id) or club_id

    # Date filter
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    if use_archive and archive_period_id:
        SM = ArchivedPlayerStats
        scope = [_archive_filter(SM, archive_buckets)]
    else:
        SM = DailyPlayerStats
        scope = []
        if upload_ids_filter:
            scope.append(SM.upload_id.in_(upload_ids_filter))

    players = SM.query.with_entities(
        SM.player_id, sqlfunc.max(SM.nickname),
        sqlfunc.max(SM.sa_id), sqlfunc.max(SM.agent_id),
        sqlfunc.max(SM.role), sqlfunc.sum(SM.pnl),
        sqlfunc.sum(SM.rake), sqlfunc.sum(SM.hands),
    ).filter(SM.club == club_name, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''), *scope
    ).group_by(SM.player_id).all()

    # Nickname map (always from active data so names resolve even if the SA
    # itself has no rows in the filtered range)
    all_nicks = dict(DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).group_by(DailyPlayerStats.player_id).all())

    xfer_adj = get_transfer_adjustments([p[0] for p in players]) if not had_date_filter else {}

    full_mode = request.args.get('mode') == 'full'

    all_rows = []
    sa_groups = {}   # sa_name -> [rows]
    sa_name_to_id = {}   # SA nick → id, for the Agent-Rake % lookup
    no_sa_rows = []
    for p in players:
        sa_name = all_nicks.get(p[2], p[2]) if p[2] and p[2] != '-' else ''
        ag_name = all_nicks.get(p[3], p[3]) if p[3] and p[3] != '-' else ''
        row = {
            'שחקן': p[1], 'ID': p[0],
            'Super Agent': sa_name,
            'סוכן': ag_name,
            'רווח/הפסד': round(float(p[5] or 0) + xfer_adj.get(p[0], 0), 2),
            'Rake': round(float(p[6] or 0), 2),
        }
        all_rows.append(row)
        if sa_name:
            if sa_name not in sa_groups:
                sa_groups[sa_name] = []
            sa_groups[sa_name].append(row)
            sa_name_to_id.setdefault(sa_name, p[2])
        else:
            no_sa_rows.append(row)

    sheets = {}
    pct_by_sheet = {}
    mtt_pct_by_sheet = {}   # each SA sheet by its own %

    if full_mode:
        # Group by Super Agent so the single sheet reads as an organized list:
        # all of SA1's players, then SA2's, etc. Empty-SA bucket goes last.
        grouped_rows = []
        full_groups = dict(sa_groups)
        if no_sa_rows:
            full_groups[''] = no_sa_rows
        sa_order = sorted(
            full_groups.items(),
            key=lambda kv: (kv[0] == '', -sum(r['Rake'] for r in kv[1])),
        )
        for sa_name, sa_rows in sa_order:
            # Sub-group by Agent within each SA.
            ag_groups = {}
            for r in sa_rows:
                ag_groups.setdefault(r['סוכן'], []).append(r)
            ag_order = sorted(
                ag_groups.items(),
                key=lambda kv: (kv[0] == '', -sum(r['Rake'] for r in kv[1])),
            )
            for _ag_name, ag_rows in ag_order:
                ag_rows.sort(key=lambda r: r['Rake'], reverse=True)
                grouped_rows.extend(ag_rows)
        if grouped_rows:
            data_rows = [r for r in grouped_rows if not str(r['שחקן']).startswith('סה"כ')]
            grouped_rows.append({
                'שחקן': 'סה"כ', 'ID': '', 'Super Agent': '', 'סוכן': '',
                'רווח/הפסד': round(sum(r['רווח/הפסד'] for r in data_rows), 2),
                'Rake': round(sum(r['Rake'] for r in data_rows), 2),
            })
        sheets[club_name[:31]] = grouped_rows
    else:
        # Sheet per SA
        for sa_name, sa_rows in sorted(sa_groups.items(), key=lambda x: sum(r['Rake'] for r in x[1]), reverse=True):
            sa_rows_clean = [{'שחקן': r['שחקן'], 'ID': r['ID'], 'סוכן': r['סוכן'],
                              'רווח/הפסד': r['רווח/הפסד'], 'Rake': r['Rake']} for r in sa_rows]
            sa_rows_clean.sort(key=lambda x: x['Rake'], reverse=True)
            sa_rows_clean.append({
                'שחקן': 'סה"כ', 'ID': '', 'סוכן': '',
                'רווח/הפסד': round(sum(r['רווח/הפסד'] for r in sa_rows_clean), 2),
                'Rake': round(sum(r['Rake'] for r in sa_rows_clean), 2),
            })
            safe_name = re.sub(r'[\[\]\*\?:/\\]', '', sa_name)[:31] or 'SA'
            sheets[safe_name] = sa_rows_clean
            pct_by_sheet[safe_name] = _rake_pct_for(sa_name_to_id.get(sa_name))
            mtt_pct_by_sheet[safe_name] = _rake_pcts_for(sa_name_to_id.get(sa_name))[1]

        if no_sa_rows:
            no_sa_clean = [{'שחקן': r['שחקן'], 'ID': r['ID'], 'סוכן': r['סוכן'],
                            'רווח/הפסד': r['רווח/הפסד'], 'Rake': r['Rake']} for r in no_sa_rows]
            no_sa_clean.sort(key=lambda x: x['Rake'], reverse=True)
            no_sa_clean.append({
                'שחקן': 'סה"כ', 'ID': '', 'סוכן': '',
                'רווח/הפסד': round(sum(r['רווח/הפסד'] for r in no_sa_clean), 2),
                'Rake': round(sum(r['Rake'] for r in no_sa_clean), 2),
            })
            sheets['ללא סוכן'] = no_sa_clean

    if not sheets:
        sheets[club_name[:31]] = []

    suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    sheets = _insert_agent_rake(
        sheets, pct_by_sheet, mtt_pct_by_sheet,
        _mtt_by_player(use_archive, archive_buckets, upload_ids_filter))
    if current_user.role == 'agent' and current_user.player_id:
        sheets = _apply_hide_breakdown(sheets, _hide_breakdown_pct(current_user.player_id))
    return _make_excel(sheets, f'{club_name}{suffix}_report.xlsx',
                       period_label=period_label, transfer_pids=[p[0] for p in players])


@main_bp.route('/export/agent/period')
@login_required
def export_agent_period():
    """Export agent data for specific date range."""
    if current_user.role != 'agent' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.models import SAHierarchy, SARakeConfig, DailyPlayerStats, DailyUpload, PlayerSession
    from app.models import ArchivedUpload, ArchivedPlayerStats, ArchivedPlayerSession
    from app.union_data import get_members_hierarchy
    from sqlalchemy import func as sqlfunc
    from datetime import datetime

    from_date = request.args.get('from', '')
    to_date = request.args.get('to', '')
    player_id_filter = request.args.get('player_id', '')
    period_id = request.args.get('period_id', '')
    if not from_date or not to_date:
        flash('יש לבחור תאריכים.', 'danger')
        return redirect(url_for('main.agent_reports'))

    fd = datetime.strptime(from_date, '%Y-%m-%d').date()
    td = datetime.strptime(to_date, '%Y-%m-%d').date()

    sa_id = current_user.player_id
    all_sa_ids = [sa_id]
    child_sa_ids = [h.child_sa_id for h in SAHierarchy.query.filter_by(parent_sa_id=sa_id).all()]
    all_sa_ids.extend(child_sa_ids)

    # Unified scope: sa_id/agent_id in hierarchy OR club in managed clubs.
    from app.union_data import get_agent_scope
    from sqlalchemy import or_ as _or, and_ as _and
    _scope_sa_ids, _mc_names, _po_clubs = get_agent_scope(current_user.player_id)
    _po_pid = current_user.player_id

    def _scope_preds(M):
        preds = [M.sa_id.in_(_scope_sa_ids), M.agent_id.in_(_scope_sa_ids)]
        if _mc_names:
            preds.append(M.club.in_(_mc_names))
        if _po_clubs:
            preds.append(_and(M.club.in_(_po_clubs), M.player_id == _po_pid))
        return _or(*preds)

    if period_id:
        # Query from archive tables
        uploads = ArchivedUpload.query.filter(
            ArchivedUpload.period_id == int(period_id),
            ArchivedUpload.upload_date >= fd, ArchivedUpload.upload_date <= td
        ).all()
        upload_ids = [u.original_id for u in uploads]
        if not upload_ids:
            flash('אין נתונים בטווח התאריכים.', 'warning')
            return redirect(url_for('main.agent_reports'))

        base_filters = [
            ArchivedPlayerStats.period_id == int(period_id),
            ArchivedPlayerStats.upload_id.in_(upload_ids),
            _scope_preds(ArchivedPlayerStats),
            and_(ArchivedPlayerStats.role != 'Name Entry', ArchivedPlayerStats.role.isnot(None), ArchivedPlayerStats.role != ''),
        ]
        if player_id_filter:
            base_filters.append(ArchivedPlayerStats.player_id == player_id_filter)

        players = ArchivedPlayerStats.query.with_entities(
            ArchivedPlayerStats.player_id, sqlfunc.max(ArchivedPlayerStats.nickname),
            sqlfunc.max(ArchivedPlayerStats.club), sqlfunc.sum(ArchivedPlayerStats.pnl),
            sqlfunc.sum(ArchivedPlayerStats.rake), sqlfunc.sum(ArchivedPlayerStats.hands),
        ).filter(*base_filters).group_by(ArchivedPlayerStats.player_id).all()

        SessionModel = ArchivedPlayerSession
        session_period_filter = [ArchivedPlayerSession.period_id == int(period_id)]
    else:
        # Query from active tables (existing behavior)
        uploads = DailyUpload.query.filter(DailyUpload.upload_date >= fd, DailyUpload.upload_date <= td).all()
        upload_ids = [u.id for u in uploads]
        if not upload_ids:
            flash('אין נתונים בטווח התאריכים.', 'warning')
            return redirect(url_for('main.agent_reports'))

        base_filters = [
            DailyPlayerStats.upload_id.in_(upload_ids),
            _scope_preds(DailyPlayerStats),
            and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
        ]
        if player_id_filter:
            base_filters.append(DailyPlayerStats.player_id == player_id_filter)

        players = DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname),
            sqlfunc.max(DailyPlayerStats.club), sqlfunc.sum(DailyPlayerStats.pnl),
            sqlfunc.sum(DailyPlayerStats.rake), sqlfunc.sum(DailyPlayerStats.hands),
        ).filter(*base_filters).group_by(DailyPlayerStats.player_id).all()

        SessionModel = PlayerSession
        session_period_filter = []

    # Transfer adjustments
    from app.union_data import get_transfer_adjustments
    xfer_adj = get_transfer_adjustments([p[0] for p in players])

    rows = []
    for p in players:
        raw_pnl = round(float(p[3] or 0), 2)
        rows.append({'שחקן': p[1], 'ID': p[0], 'קלאב': p[2],
                     'P&L': round(raw_pnl + xfer_adj.get(p[0], 0), 2),
                     'Rake': round(float(p[4] or 0), 2),
                     })
    rows.sort(key=lambda x: x['Rake'], reverse=True)

    sheets = {f'{from_date} - {to_date}': rows}

    # If single player selected, add game sessions sheet
    if player_id_filter and rows:
        sessions = SessionModel.query.filter(
            *session_period_filter,
            SessionModel.upload_id.in_(upload_ids),
            SessionModel.player_id == player_id_filter
        ).all()
        if sessions:
            sess_rows = [{'משחק': s.table_name, 'סוג': s.game_type,
                          'בליינדס': s.blinds or '', 'רווח/הפסד': round(s.pnl, 2)} for s in sessions]
            sess_rows.sort(key=lambda x: x['רווח/הפסד'])
            total_pnl = round(sum(s['רווח/הפסד'] for s in sess_rows), 2)
            sess_rows.append({'משחק': 'סה"כ', 'סוג': '', 'בליינדס': '', 'רווח/הפסד': total_pnl})
            sheets['משחקים'] = sess_rows

    player_nick = rows[0]['שחקן'] if len(rows) == 1 else current_user.username
    sheets = _insert_agent_rake(
        sheets, {f'{from_date} - {to_date}': _rake_pct_for(sa_id)},
        {f'{from_date} - {to_date}': _rake_pcts_for(sa_id)[1]},
        _mtt_by_player(upload_ids=upload_ids))
    sheets = _apply_hide_breakdown(sheets, _hide_breakdown_pct(sa_id))
    return _make_excel(sheets, f'{player_nick}_{from_date}_{to_date}.xlsx',
                       transfer_pids=[p[0] for p in players])


@main_bp.route('/export/club/report')
@login_required
def export_club_report():
    """Export club report - all SAs, Agents, Players with balances.

    Honors ?dates= — supports both active and archived uploads, with a
    banner on each sheet showing the period."""
    if current_user.role != 'club' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, ArchivedPlayerStats
    from app.union_data import get_members_hierarchy, get_transfer_adjustments
    from sqlalchemy import func as sqlfunc

    club_id = current_user.player_id
    from app.union_data import resolve_club_name
    club_name = resolve_club_name(club_id)
    if not club_name:
        flash('מועדון לא נמצא.', 'danger')
        return redirect(url_for('main.dashboard'))

    # Date filter (shared helper — supports active + archive)
    requested_dates = requested_date_filter()
    had_date_filter = bool(requested_dates)
    selected_dates = requested_dates
    upload_ids_filter = []
    archive_period_id = None
    archive_upload_ids = []
    archive_buckets = []
    use_archive = False
    if selected_dates:
        upload_ids_filter, archive_period_id, archive_upload_ids, selected_dates, archive_buckets = _resolve_date_uploads(selected_dates)
        use_archive = bool(archive_upload_ids)

    if use_archive and archive_period_id:
        SM = ArchivedPlayerStats
        base_filters = [SM.club == club_name, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != ''),
                        _archive_filter(SM, archive_buckets)]
    else:
        SM = DailyPlayerStats
        base_filters = [SM.club == club_name, and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
        if upload_ids_filter:
            base_filters.append(SM.upload_id.in_(upload_ids_filter))

    # All players in this club
    players = SM.query.with_entities(
        SM.player_id, sqlfunc.max(SM.nickname),
        sqlfunc.max(SM.sa_id), sqlfunc.max(SM.agent_id),
        sqlfunc.sum(SM.pnl), sqlfunc.sum(SM.rake),
        sqlfunc.sum(SM.hands),
    ).filter(*base_filters).group_by(SM.player_id).all()

    # Nickname map (always from active data so names resolve)
    all_nicks = dict(DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).group_by(DailyPlayerStats.player_id).all())

    import re
    xfer_adj = get_transfer_adjustments([p[0] for p in players]) if not had_date_filter else {}
    sheets = {}

    # Group by SA - each SA gets its own sheet with all their players
    sa_groups = {}  # sa_id -> [players]
    no_sa_players = []
    for p in players:
        sa_id = p[2] if p[2] and p[2] != '-' else None
        ag_id = p[3] if p[3] and p[3] != '-' else None
        ag_name = all_nicks.get(ag_id, ag_id) if ag_id else ''
        row = {
            'שחקן': p[1], 'ID': p[0],
            'Agent': ag_name,
            'P&L': round(float(p[4] or 0) + xfer_adj.get(p[0], 0), 2),
            'Rake': round(float(p[5] or 0), 2),
        }
        if sa_id:
            if sa_id not in sa_groups:
                sa_groups[sa_id] = []
            sa_groups[sa_id].append(row)
        else:
            no_sa_players.append(row)

    # Sheet per SA
    for sa_id, sa_players in sorted(sa_groups.items(), key=lambda x: sum(r['Rake'] for r in x[1]), reverse=True):
        sa_name = all_nicks.get(sa_id, sa_id)
        sa_players.sort(key=lambda x: x['Rake'], reverse=True)
        sa_players.append({
            'שחקן': 'סה"כ', 'ID': '', 'Agent': '',
            'P&L': round(sum(r['P&L'] for r in sa_players), 2),
            'Rake': round(sum(r['Rake'] for r in sa_players), 2),
        })
        safe_name = re.sub(r'[\[\]\*\?:/\\]', '', sa_name)[:31] or 'SA'
        sheets[safe_name] = sa_players

    # Players without SA
    if no_sa_players:
        no_sa_players.sort(key=lambda x: x['Rake'], reverse=True)
        no_sa_players.append({
            'שחקן': 'סה"כ', 'ID': '', 'Agent': '',
            'P&L': round(sum(r['P&L'] for r in no_sa_players), 2),
            'Rake': round(sum(r['Rake'] for r in no_sa_players), 2),
        })
        sheets['ללא SA'] = no_sa_players

    # Summary sheet - all SAs
    sa_rows = []
    for sa_id, sa_players_list in sa_groups.items():
        real_players = [p for p in sa_players_list if p['שחקן'] != 'סה"כ']
        sa_rows.append({
            'Super Agent': all_nicks.get(sa_id, sa_id), 'ID': sa_id,
            'שחקנים': len(real_players),
            'P&L': round(sum(r['P&L'] for r in real_players), 2),
            'Rake': round(sum(r['Rake'] for r in real_players), 2),
        })
    sa_rows.sort(key=lambda x: x['Rake'], reverse=True)
    if sa_rows:
        sa_rows.append({
            'Super Agent': 'סה"כ', 'ID': '', 'שחקנים': sum(r['שחקנים'] for r in sa_rows),
            'P&L': round(sum(r['P&L'] for r in sa_rows), 2),
            'Rake': round(sum(r['Rake'] for r in sa_rows), 2),
        })
        sheets['Super Agents'] = sa_rows

    filename_suffix = ('_' + '_'.join(selected_dates)) if selected_dates else ''
    period_label = _format_period_label(selected_dates)
    return _make_excel(sheets, f'{club_name}_report{filename_suffix}.xlsx',
                       period_label=period_label, transfer_pids=[p[0] for p in players])


@main_bp.route('/club/reports')
@login_required
def club_reports():
    if not hasattr(current_user, 'role') or current_user.role != 'club' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats
    from app.union_data import get_members_hierarchy
    from sqlalchemy import func as sqlfunc

    club_id = current_user.player_id
    from app.union_data import resolve_club_name
    club_name = resolve_club_name(club_id)
    if not club_name:
        flash('מועדון לא נמצא.', 'danger')
        return redirect(url_for('main.dashboard'))

    # All players in this club
    club_players = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).filter(
        DailyPlayerStats.club == club_name,
        and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')
    ).group_by(DailyPlayerStats.player_id).all()

    players = [{'player_id': pid, 'nickname': nick} for pid, nick in club_players]
    player_ids = [pid for pid, _ in club_players]

    return render_template('main/club_reports.html', players=players, player_ids=player_ids)


@main_bp.route('/export/club/period')
@login_required
def export_club_period():
    """Export club data for specific date range."""
    if current_user.role != 'club' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, DailyUpload, PlayerSession
    from app.union_data import get_members_hierarchy
    from sqlalchemy import func as sqlfunc
    from datetime import datetime

    from_date = request.args.get('from', '')
    to_date = request.args.get('to', '')
    player_id_filter = request.args.get('player_id', '')
    if not from_date or not to_date:
        flash('יש לבחור תאריכים.', 'danger')
        return redirect(url_for('main.club_reports'))

    fd = datetime.strptime(from_date, '%Y-%m-%d').date()
    td = datetime.strptime(to_date, '%Y-%m-%d').date()

    club_id = current_user.player_id
    from app.union_data import resolve_club_name
    club_name = resolve_club_name(club_id)
    if not club_name:
        flash('מועדון לא נמצא.', 'danger')
        return redirect(url_for('main.club_reports'))

    uploads = DailyUpload.query.filter(DailyUpload.upload_date >= fd, DailyUpload.upload_date <= td).all()
    upload_ids = [u.id for u in uploads]
    if not upload_ids:
        flash('אין נתונים בטווח התאריכים.', 'warning')
        return redirect(url_for('main.club_reports'))

    base_filters = [
        DailyPlayerStats.upload_id.in_(upload_ids),
        DailyPlayerStats.club == club_name,
        and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
    ]
    if player_id_filter:
        base_filters.append(DailyPlayerStats.player_id == player_id_filter)

    players = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname),
        sqlfunc.max(DailyPlayerStats.club), sqlfunc.sum(DailyPlayerStats.pnl),
        sqlfunc.sum(DailyPlayerStats.rake), sqlfunc.sum(DailyPlayerStats.hands),
    ).filter(
        *base_filters
    ).group_by(DailyPlayerStats.player_id).all()

    from app.union_data import get_transfer_adjustments
    xfer_adj = get_transfer_adjustments([p[0] for p in players])
    rows = [{'שחקן': p[1], 'ID': p[0], 'קלאב': p[2],
             'P&L': round(float(p[3] or 0) + xfer_adj.get(p[0], 0), 2),
             'Rake': round(float(p[4] or 0), 2),
             } for p in players]
    rows.sort(key=lambda x: x['Rake'], reverse=True)

    sheets = {f'{from_date} - {to_date}': rows}

    if player_id_filter and rows:
        sessions = PlayerSession.query.filter(
            PlayerSession.upload_id.in_(upload_ids),
            PlayerSession.player_id == player_id_filter
        ).all()
        if sessions:
            sess_rows = [{'משחק': s.table_name, 'סוג': s.game_type,
                          'בליינדס': s.blinds or '', 'רווח/הפסד': round(s.pnl, 2)} for s in sessions]
            sess_rows.sort(key=lambda x: x['רווח/הפסד'])
            total_pnl = round(sum(s['רווח/הפסד'] for s in sess_rows), 2)
            sess_rows.append({'משחק': 'סה"כ', 'סוג': '', 'בליינדס': '', 'רווח/הפסד': total_pnl})
            sheets['משחקים'] = sess_rows

    player_nick = rows[0]['שחקן'] if len(rows) == 1 else club_name
    return _make_excel(sheets, f'{player_nick}_{from_date}_{to_date}.xlsx',
                       transfer_pids=[p[0] for p in players])


@main_bp.route('/club/transfers', methods=['GET', 'POST'])
@login_required
def club_transfers():
    if not hasattr(current_user, 'role') or current_user.role != 'club' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.union_data import get_player_balance, get_all_balances, get_members_hierarchy, resolve_transfer
    from app.models import MoneyTransfer, DailyPlayerStats
    from sqlalchemy import func as sqlfunc

    club_id = current_user.player_id
    from app.union_data import resolve_club_name
    club_name = resolve_club_name(club_id)
    if not club_name:
        flash('מועדון לא נמצא.', 'danger')
        return redirect(url_for('main.dashboard'))

    # All players in this club
    club_players_db = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
    ).filter(
        DailyPlayerStats.club == club_name,
        and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != '')
    ).group_by(DailyPlayerStats.player_id).all()

    my_player_ids = set()
    my_players = []
    for pid, nick in club_players_db:
        my_player_ids.add(pid)
        my_players.append({'player_id': pid, 'nickname': nick})

    if request.method == 'POST':
        action = request.form.get('action')
        if action == 'add':
            from_key = request.form.get('from_key', '').strip()
            to_key = request.form.get('to_key', '').strip()
            description = request.form.get('description', '').strip()
            try:
                amount = float(request.form.get('amount', 0))
            except ValueError:
                flash('סכום לא תקין.', 'danger')
                return redirect(url_for('main.club_transfers'))

            if not from_key or not to_key or '|' not in from_key or '|' not in to_key:
                flash('יש לבחור שולח ומקבל.', 'danger')
            elif from_key == to_key:
                flash('לא ניתן להעביר לאותו שחקן.', 'warning')
            elif amount <= 0:
                flash('הסכום חייב להיות חיובי.', 'danger')
            else:
                from_pid = from_key.split('|', 1)[0]
                to_pid = to_key.split('|', 1)[0]
                from_name = from_key.split('|', 1)[1]
                to_name = to_key.split('|', 1)[1]
                if from_pid not in my_player_ids or to_pid not in my_player_ids:
                    flash('אין הרשאה להעביר לשחקן שלא שייך למועדון.', 'danger')
                else:
                    ok, fp, fn, tp, tn, store_amt, msg = resolve_transfer(from_pid, from_name, to_pid, to_name, amount)
                    if not ok:
                        flash(msg, 'danger')
                    else:
                        t = MoneyTransfer(user_id=current_user.id,
                                          from_player_id=fp, from_name=fn,
                                          to_player_id=tp, to_name=tn,
                                          amount=store_amt, description=description)
                        db.session.add(t)
                        db.session.commit()
                        flash(f'העברה של {amount} מ-{from_name} ל-{to_name} בוצעה.', 'success')
        elif action == 'delete':
            tid = request.form.get('transfer_id')
            t = MoneyTransfer.query.get(tid)
            if t and (t.from_player_id in my_player_ids or t.to_player_id in my_player_ids):
                db.session.delete(t)
                db.session.commit()
                flash('העברה נמחקה.', 'success')
        return redirect(url_for('main.club_transfers'))

    balances = get_all_balances(my_player_ids)
    my_transfers = MoneyTransfer.query.filter(
        db.or_(
            MoneyTransfer.from_player_id.in_(my_player_ids),
            MoneyTransfer.to_player_id.in_(my_player_ids)
        )
    ).order_by(MoneyTransfer.created_at.desc()).all()

    return render_template('main/club_transfers.html',
                           players=my_players, balances=balances,
                           transfers=my_transfers)


@main_bp.route('/agent/transfers', methods=['GET', 'POST'])
@login_required
def agent_transfers():
    if not hasattr(current_user, 'role') or current_user.role != 'agent' or not current_user.player_id:
        return redirect(url_for('main.dashboard'))

    from app.union_data import (get_player_balance, get_all_balances,
                                 resolve_transfer, get_players_with_current_scope,
                                 get_agent_scope, get_agent_scope_predicate)
    from app.models import MoneyTransfer, PlayerAssignment, DailyPlayerStats

    sa_id = current_user.player_id
    # RETIRED: the per-agent synthetic "house" (inner box). New house rows can
    # no longer be created — the feature confused settlement, because a house
    # row is not zero-sum inside the box: it silently moved money out of the
    # card totals while the cash sat with the agent. The id is still resolved
    # so rows written before the removal stay visible and deletable below.
    house_id = f'__house__{sa_id}'

    # The agent's OWN box: every player whose CURRENT attribution (their
    # latest upload row's sa_id/agent_id) is this agent — i.e. their direct
    # players plus their sub-agents' members. This is the same current-scope
    # source the dashboard uses; the old get_super_agent_tables box was
    # missing most of the agent's players. Child super-agents and managed
    # clubs are folded in further down.
    box_pids = set(get_players_with_current_scope({sa_id}))
    # Manual overrides that attach a player directly to this agent.
    for a in PlayerAssignment.query.filter(
            db.or_(PlayerAssignment.assigned_sa_id == sa_id,
                   PlayerAssignment.assigned_agent_id == sa_id)).all():
        if a.player_id:
            box_pids.add(a.player_id)
    box_pids.add(sa_id)  # the agent himself is part of his own box

    scope_sa_ids, managed_clubs, po_clubs = get_agent_scope(sa_id)
    # ...plus every player of the clubs this agent MANAGES. They sit on his
    # dashboard inside the club card, but their current attribution is a
    # sub-agent (or nobody), so current-scope alone left them out of the
    # picker — an agent responsible for two clubs couldn't settle an SPC T
    # debtor against a POKER GARDEN creditor, only move the club wallet as a
    # lump. Verified against prod: every managed-club player is already in
    # get_agent_scope_predicate's dashboard scope, so this adds no visibility
    # the agent didn't already have. PLAYER_ONLY clubs stay out — there the
    # agent only plays, the roster isn't his (his own row is already in box).
    if managed_clubs:
        for (pid,) in DailyPlayerStats.query.with_entities(
                DailyPlayerStats.player_id).filter(
                DailyPlayerStats.club.in_(list(set(managed_clubs))),
                DailyPlayerStats.role != 'Name Entry').distinct().all():
            box_pids.add(pid)

    # ...and the players of the child SUPER-AGENTS under him. The agent is
    # responsible for the whole sub-tree, so he settles inside it directly
    # instead of only pushing a lump to the 👤 sub-agent wallet (which stays
    # available for exactly that). Sourced from get_agent_scope_predicate —
    # the dashboard's own scope — rather than a raw walk of the child SAs: a
    # shared sub-agent can carry players whose rows belong to ANOTHER card's
    # club, and the predicate's carve-out is what keeps Riko's Fredos players
    # off Mangisto's picker. It also subsumes the managed-club union above;
    # that stays explicit so managing a club always yields its roster, even
    # if the club later becomes shared and the predicate narrows.
    scope_pred = get_agent_scope_predicate(sa_id)
    if scope_pred is not None:
        for (pid,) in DailyPlayerStats.query.with_entities(
                DailyPlayerStats.player_id).filter(
                scope_pred,
                DailyPlayerStats.role != 'Name Entry').distinct().all():
            box_pids.add(pid)

    my_player_ids = set(box_pids)
    # Resolve a nickname + club for each player from their latest row.
    my_players = []
    if box_pids:
        latest = {}
        for pid, nick, club, uid in DailyPlayerStats.query.with_entities(
                DailyPlayerStats.player_id, DailyPlayerStats.nickname,
                DailyPlayerStats.club, DailyPlayerStats.upload_id).filter(
                DailyPlayerStats.player_id.in_(list(box_pids))).all():
            cur = latest.get(pid)
            if cur is None or (uid or 0) > cur[2]:
                latest[pid] = (nick, club, uid or 0)
        for pid in box_pids:
            info = latest.get(pid)
            my_players.append({'player_id': pid,
                               'nickname': info[0] if info and info[0] else pid,
                               'club': info[1] if info else ''})
    my_players.sort(key=lambda r: (r['nickname'] or '').lower())

    # ── Extra counterparties: move money between ANY dashboard entity ──
    # Managed clubs and sub-agents in this box become transfer counterparties
    # alongside players. Clubs are synthetic wallets (__club__<name>) whose
    # balance is simply their net transfers; agents use their real SA id.
    from sqlalchemy import func as sqlfunc
    club_targets = []   # [{'id','name'}]
    for cn in list(dict.fromkeys((managed_clubs or []) + (po_clubs or []))):
        if cn:
            club_targets.append({'id': f'__club__{cn}', 'name': cn})
    agent_targets = []  # sub-agents not already surfaced as players
    _existing = {p['player_id'] for p in my_players}
    _agent_pool = [a for a in (scope_sa_ids or []) if a and a != sa_id and a not in _existing]
    if _agent_pool:
        _ag_nick = dict(DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname)
        ).filter(DailyPlayerStats.player_id.in_(_agent_pool)
        ).group_by(DailyPlayerStats.player_id).all())
        for aid in _agent_pool:
            agent_targets.append({'id': aid, 'name': _ag_nick.get(aid) or aid})

    club_ids = {c['id'] for c in club_targets}
    agent_ids = {a['id'] for a in agent_targets}
    # Everything this box may pay to / from.
    allowed_ids = set(my_player_ids) | club_ids | agent_ids

    # Ledger scope: all box entities for validation, the transfers list and
    # delete permission. The retired inner box (house_id) stays in scope on
    # purpose — creating house rows is gone, but rows created before the
    # feature was removed must remain visible and deletable here.
    ledger_ids = set(allowed_ids) | {house_id}

    if request.method == 'POST':
        action = request.form.get('action')
        if action == 'add':
            from_key = request.form.get('from_key', '').strip()
            to_key = request.form.get('to_key', '').strip()
            description = request.form.get('description', '').strip()
            try:
                amount = float(request.form.get('amount', 0))
            except ValueError:
                flash('סכום לא תקין.', 'danger')
                return redirect(url_for('main.agent_transfers'))

            if not from_key or not to_key or '|' not in from_key or '|' not in to_key:
                flash('יש לבחור שולח ומקבל.', 'danger')
            elif from_key == to_key:
                flash('לא ניתן להעביר לאותו שחקן.', 'warning')
            elif amount <= 0:
                flash('הסכום חייב להיות חיובי.', 'danger')
            else:
                from_pid = from_key.split('|', 1)[0]
                to_pid = to_key.split('|', 1)[0]
                from_name = from_key.split('|', 1)[1]
                to_name = to_key.split('|', 1)[1]
                # Verify both sides belong to this box (player / club / agent).
                if from_pid not in allowed_ids or to_pid not in allowed_ids:
                    flash('אין הרשאה להעביר לישות שלא שייכת אליך.', 'danger')
                elif from_pid.startswith('__club__') or to_pid.startswith('__club__'):
                    # A club wallet is a free-moving internal bucket (may go
                    # negative) — store the directed move as-is, no smart cap.
                    t = MoneyTransfer(user_id=current_user.id,
                                      from_player_id=from_pid, from_name=from_name,
                                      to_player_id=to_pid, to_name=to_name,
                                      amount=round(amount, 2), description=description)
                    db.session.add(t)
                    db.session.commit()
                    flash(f'העברה של {amount} מ-{from_name} ל-{to_name} בוצעה.', 'success')
                else:
                    ok, fp, fn, tp, tn, store_amt, msg = resolve_transfer(from_pid, from_name, to_pid, to_name, amount)
                    if not ok:
                        flash(msg, 'danger')
                    else:
                        t = MoneyTransfer(user_id=current_user.id,
                                          from_player_id=fp, from_name=fn,
                                          to_player_id=tp, to_name=tn,
                                          amount=store_amt, description=description)
                        db.session.add(t)
                        db.session.commit()
                        flash(f'העברה של {amount} מ-{from_name} ל-{to_name} בוצעה.', 'success')
        elif action == 'delete':
            tid = request.form.get('transfer_id')
            t = MoneyTransfer.query.get(tid)
            if t and (t.from_player_id in ledger_ids or t.to_player_id in ledger_ids):
                db.session.delete(t)
                db.session.commit()
                flash('העברה נמחקה.', 'success')
        # Every POST action is done here and redirects (PRG).
        return redirect(url_for('main.agent_transfers'))

    balances = get_all_balances(my_player_ids)

    # Combined counterparty list for the transfer autocomplete: players, then
    # managed clubs (🏛️), then sub-agents (👤). Club/agent balances are their
    # net transfers (get_player_balance handles ids that have no game rows).
    xfer_targets = []
    for p in my_players:
        b = balances.get(p['player_id'], 0)
        club = f" ({p['club']})" if p['club'] else ''
        xfer_targets.append({'key': f"{p['player_id']}|{p['nickname']}",
                             'label': f"{p['nickname']}{club} — יתרה: {b:,.2f}",
                             'balance': b})
    for c in club_targets:
        b = get_player_balance(c['id'])
        xfer_targets.append({'key': f"{c['id']}|{c['name']}",
                             'label': f"🏛️ {c['name']} (מועדון) — יתרה: {b:,.2f}",
                             'balance': b})
    for a in agent_targets:
        b = get_player_balance(a['id'])
        xfer_targets.append({'key': f"{a['id']}|{a['name']}",
                             'label': f"👤 {a['name']} (סוכן) — יתרה: {b:,.2f}",
                             'balance': b})

    # Transfers touching any box entity or the inner box.
    my_transfers = MoneyTransfer.query.filter(
        db.or_(
            MoneyTransfer.from_player_id.in_(ledger_ids),
            MoneyTransfer.to_player_id.in_(ledger_ids)
        )
    ).order_by(MoneyTransfer.created_at.desc()).all()

    return render_template('main/agent_transfers.html',
                           players=my_players, balances=balances,
                           xfer_targets=xfer_targets,
                           transfers=my_transfers)


@main_bp.route('/export/admin/period')
@login_required
def export_admin_period():
    """Export all players data for specific date range (admin)."""
    if current_user.role != 'admin':
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, DailyUpload, PlayerSession
    from sqlalchemy import func as sqlfunc
    from datetime import datetime

    from_date = request.args.get('from', '')
    to_date = request.args.get('to', '')
    player_id_filter = request.args.get('player_id', '')
    if not from_date or not to_date:
        flash('יש לבחור תאריכים.', 'danger')
        return redirect(url_for('admin.reports'))

    fd = datetime.strptime(from_date, '%Y-%m-%d').date()
    td = datetime.strptime(to_date, '%Y-%m-%d').date()

    uploads = DailyUpload.query.filter(DailyUpload.upload_date >= fd, DailyUpload.upload_date <= td).all()
    upload_ids = [u.id for u in uploads]
    if not upload_ids:
        flash('אין נתונים בטווח התאריכים.', 'warning')
        return redirect(url_for('admin.reports'))

    base_filters = [
        DailyPlayerStats.upload_id.in_(upload_ids),
        and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
    ]
    if player_id_filter:
        base_filters.append(DailyPlayerStats.player_id == player_id_filter)

    players = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname),
        sqlfunc.max(DailyPlayerStats.club), sqlfunc.sum(DailyPlayerStats.pnl),
        sqlfunc.sum(DailyPlayerStats.rake), sqlfunc.sum(DailyPlayerStats.hands),
    ).filter(*base_filters).group_by(DailyPlayerStats.player_id).all()

    from app.union_data import get_transfer_adjustments
    xfer_adj = get_transfer_adjustments([p[0] for p in players])

    rows = []
    for p in players:
        raw_pnl = round(float(p[3] or 0), 2)
        rows.append({'שחקן': p[1], 'ID': p[0], 'קלאב': p[2],
                     'P&L': round(raw_pnl + xfer_adj.get(p[0], 0), 2),
                     'Rake': round(float(p[4] or 0), 2),
                     })
    rows.sort(key=lambda x: x['Rake'], reverse=True)

    sheets = {f'{from_date} - {to_date}': rows}

    if player_id_filter and rows:
        sessions = PlayerSession.query.filter(
            PlayerSession.upload_id.in_(upload_ids),
            PlayerSession.player_id == player_id_filter
        ).all()
        if sessions:
            sess_rows = [{'משחק': s.table_name, 'סוג': s.game_type,
                          'בליינדס': s.blinds or '', 'רווח/הפסד': round(s.pnl, 2)} for s in sessions]
            sess_rows.sort(key=lambda x: x['רווח/הפסד'])
            total_pnl = round(sum(s['רווח/הפסד'] for s in sess_rows), 2)
            sess_rows.append({'משחק': 'סה"כ', 'סוג': '', 'בליינדס': '', 'רווח/הפסד': total_pnl})
            sheets['משחקים'] = sess_rows

    player_nick = rows[0]['שחקן'] if len(rows) == 1 else 'all'
    return _make_excel(sheets, f'{player_nick}_{from_date}_{to_date}.xlsx',
                       transfer_pids=[p[0] for p in players])


@main_bp.route('/reports/periodic')
@login_required
def periodic_report():
    """Periodic report page — pick date range, download Excel."""
    if current_user.role not in ('admin', 'agent'):
        return redirect(url_for('main.dashboard'))
    from app.models import PlayerSession
    from sqlalchemy import func as sqlfunc
    game_types = [r[0] for r in PlayerSession.query.with_entities(
        sqlfunc.distinct(PlayerSession.game_type)
    ).filter(PlayerSession.game_type.isnot(None)).all() if r[0]]
    return render_template('main/periodic_report.html', game_types=sorted(game_types))


@main_bp.route('/export/periodic')
@login_required
def export_periodic():
    """Generate periodic Excel report for date range."""
    if current_user.role not in ('admin', 'agent'):
        return redirect(url_for('main.dashboard'))

    from app.models import DailyPlayerStats, DailyUpload, PlayerSession, MoneyTransfer, SAHierarchy
    from app.union_data import get_transfer_adjustments
    from sqlalchemy import func as sqlfunc, or_
    from datetime import datetime, timedelta

    from_date = request.args.get('from', '')
    to_date = request.args.get('to', '')
    game_type_filter = request.args.get('game_type', '')
    if not from_date or not to_date:
        flash('יש לבחור תאריכים.', 'danger')
        return redirect(url_for('main.periodic_report'))

    fd = datetime.strptime(from_date, '%Y-%m-%d').date()
    td = datetime.strptime(to_date, '%Y-%m-%d').date()

    # Get uploads in range
    uploads = DailyUpload.query.filter(DailyUpload.upload_date >= fd, DailyUpload.upload_date <= td).all()
    upload_ids = [u.id for u in uploads]
    if not upload_ids:
        flash('אין נתונים בטווח התאריכים.', 'warning')
        return redirect(url_for('main.periodic_report'))

    # Filter by role: agent sees only their players
    base_filters = [
        DailyPlayerStats.upload_id.in_(upload_ids),
        and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
    ]
    if current_user.role == 'agent' and current_user.player_id:
        # Unified scope — hierarchy + managed clubs (no leakage).
        from app.union_data import get_agent_scope
        from sqlalchemy import and_ as _and_po
        _scope_sa_ids, _mc_names, _po_clubs = get_agent_scope(current_user.player_id)
        _scope_preds = [DailyPlayerStats.sa_id.in_(_scope_sa_ids),
                        DailyPlayerStats.agent_id.in_(_scope_sa_ids)]
        if _mc_names:
            _scope_preds.append(DailyPlayerStats.club.in_(_mc_names))
        if _po_clubs:
            _scope_preds.append(_and_po(DailyPlayerStats.club.in_(_po_clubs),
                                        DailyPlayerStats.player_id == current_user.player_id))
        base_filters.append(or_(*_scope_preds))

    # Sheet 1: Player summary
    players = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, sqlfunc.max(DailyPlayerStats.nickname),
        sqlfunc.max(DailyPlayerStats.club), sqlfunc.sum(DailyPlayerStats.pnl),
        sqlfunc.sum(DailyPlayerStats.rake), sqlfunc.sum(DailyPlayerStats.hands),
    ).filter(*base_filters).group_by(DailyPlayerStats.player_id).all()

    player_ids = [p[0] for p in players]
    xfer_adj = get_transfer_adjustments(player_ids)

    summary_rows = []
    for p in players:
        summary_rows.append({
            'שחקן': p[1], 'ID': p[0], 'קלאב': p[2],
            'P&L': round(float(p[3] or 0) + xfer_adj.get(p[0], 0), 2),
            'Rake': round(float(p[4] or 0), 2),
        })
    summary_rows.sort(key=lambda x: x['Rake'], reverse=True)
    if summary_rows:
        summary_rows.append({
            'שחקן': 'סה"כ', 'ID': '', 'קלאב': '',
            'P&L': round(sum(r['P&L'] for r in summary_rows), 2),
            'Rake': round(sum(r['Rake'] for r in summary_rows), 2),
        })

    # Sheet 2: Sessions
    sess_filters = [PlayerSession.upload_id.in_(upload_ids), PlayerSession.player_id.in_(player_ids)]
    if game_type_filter:
        sess_filters.append(PlayerSession.game_type == game_type_filter)
    sessions = (PlayerSession.query
                .join(DailyUpload, PlayerSession.upload_id == DailyUpload.id)
                .add_columns(DailyUpload.upload_date)
                .filter(*sess_filters)
                .order_by(DailyUpload.upload_date.asc())
                .all())

    sess_rows = []
    for s, upload_date in sessions:
        sess_rows.append({
            'תאריך': upload_date.strftime('%d/%m/%Y') if upload_date else '',
            'שחקן': s.player_id,
            'משחק': s.table_name, 'סוג': s.game_type,
            'בליינדס': s.blinds or '',
            'P&L': round(s.pnl, 2),
        })
    if sess_rows:
        sess_rows.append({
            'תאריך': '', 'שחקן': '', 'משחק': 'סה"כ', 'סוג': '', 'בליינדס': '',
            'P&L': round(sum(r['P&L'] for r in sess_rows), 2),
        })

    # Sheet 3: Transfers in period
    transfer_filters = [MoneyTransfer.created_at >= datetime.combine(fd, datetime.min.time()),
                        MoneyTransfer.created_at <= datetime.combine(td, datetime.max.time())]
    if current_user.role == 'agent' and player_ids:
        transfer_filters.append(or_(
            MoneyTransfer.from_player_id.in_(player_ids),
            MoneyTransfer.to_player_id.in_(player_ids),
        ))
    transfers = MoneyTransfer.query.filter(*transfer_filters).order_by(MoneyTransfer.created_at.asc()).all()

    xfer_rows = []
    for t in transfers:
        il_time = t.created_at + timedelta(hours=3) if t.created_at else None
        xfer_rows.append({
            'תאריך': il_time.strftime('%d/%m/%Y %H:%M') if il_time else '',
            'משלם': t.from_name, 'מקבל': t.to_name,
            'סכום': round(t.amount, 2),
            'תיאור': t.description or '',
        })
    if xfer_rows:
        xfer_rows.append({
            'תאריך': '', 'משלם': '', 'מקבל': 'סה"כ',
            'סכום': round(sum(r['סכום'] for r in xfer_rows), 2),
            'תיאור': '',
        })

    sheets = {'סיכום שחקנים': summary_rows or []}
    if sess_rows:
        sheets['רקורד משחקים'] = sess_rows
    if xfer_rows:
        sheets['העברות'] = xfer_rows

    return _make_excel(sheets, f'periodic_{from_date}_{to_date}.xlsx',
                       transfer_pids=[p[0] for p in players])


@main_bp.route('/api/periodic-report')
@login_required
def periodic_report_api():
    """Return periodic report data as JSON for preview."""
    if current_user.role not in ('admin', 'agent'):
        return jsonify({'error': 'unauthorized'}), 403

    from app.models import DailyPlayerStats, DailyUpload, MoneyTransfer, SAHierarchy
    from app.union_data import get_transfer_adjustments
    from sqlalchemy import func as sqlfunc, or_
    from datetime import datetime, timedelta

    from_date = request.args.get('from', '')
    to_date = request.args.get('to', '')
    if not from_date or not to_date:
        return jsonify({'error': 'missing dates'}), 400

    fd = datetime.strptime(from_date, '%Y-%m-%d').date()
    td = datetime.strptime(to_date, '%Y-%m-%d').date()

    # Check active + archive
    active_ids, arc_pid, arc_ids, _, arc_buckets = _resolve_date_uploads(
        [(fd + timedelta(days=i)).strftime('%Y-%m-%d') for i in range((td - fd).days + 1)]
    )
    all_upload_ids = active_ids + arc_ids

    if arc_buckets:
        from app.models import ArchivedPlayerStats
        SM = ArchivedPlayerStats
        base_filters = [_archive_filter(SM, arc_buckets), and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
    else:
        SM = DailyPlayerStats
        base_filters = [and_(SM.role != 'Name Entry', SM.role.isnot(None), SM.role != '')]
        if active_ids:
            base_filters.append(SM.upload_id.in_(active_ids))

    game_type_filter = request.args.get('game_type', '')

    if current_user.role == 'agent' and current_user.player_id:
        # Unified scope — hierarchy + managed clubs (no leakage across channels).
        from app.union_data import get_agent_scope
        from sqlalchemy import and_ as _and_po
        _scope_sa_ids, _mc_names, _po_clubs = get_agent_scope(current_user.player_id)
        _scope_preds = [SM.sa_id.in_(_scope_sa_ids), SM.agent_id.in_(_scope_sa_ids)]
        if _mc_names:
            _scope_preds.append(SM.club.in_(_mc_names))
        if _po_clubs:
            _scope_preds.append(_and_po(SM.club.in_(_po_clubs),
                                        SM.player_id == current_user.player_id))
        base_filters.append(or_(*_scope_preds))

    if game_type_filter:
        # Filter by game type — use PlayerSession for P&L per game type
        from app.models import PlayerSession
        all_upload_ids = active_ids + arc_ids
        sess_filters = [PlayerSession.game_type == game_type_filter]
        if all_upload_ids:
            sess_filters.append(PlayerSession.upload_id.in_(all_upload_ids))

        # Get player_ids from the base SM query first (for permission filtering)
        allowed_pids = [r[0] for r in SM.query.with_entities(SM.player_id).filter(*base_filters).distinct().all()]
        if allowed_pids:
            sess_filters.append(PlayerSession.player_id.in_(allowed_pids))

        players = db.session.query(
            PlayerSession.player_id,
            sqlfunc.sum(PlayerSession.pnl),
        ).filter(*sess_filters).group_by(PlayerSession.player_id).all()

        # Get nicknames/clubs from SM
        nick_map = dict(SM.query.with_entities(SM.player_id, sqlfunc.max(SM.nickname)).filter(
            SM.player_id.in_([p[0] for p in players])
        ).group_by(SM.player_id).all())
        club_map = dict(SM.query.with_entities(SM.player_id, sqlfunc.max(SM.club)).filter(
            SM.player_id.in_([p[0] for p in players])
        ).group_by(SM.player_id).all())

        player_ids = [p[0] for p in players]
        xfer_adj = get_transfer_adjustments(player_ids)

        summary = []
        tot_pnl = tot_rake = tot_hands = 0
        for p in players:
            pnl = round(float(p[1] or 0) + xfer_adj.get(p[0], 0), 2)
            summary.append({'name': nick_map.get(p[0], p[0]), 'id': p[0],
                            'club': club_map.get(p[0], ''), 'pnl': pnl, 'rake': 0, 'hands': 0})
            tot_pnl += pnl
        summary.sort(key=lambda x: x['pnl'])
    else:
        players = SM.query.with_entities(
            SM.player_id, sqlfunc.max(SM.nickname),
            sqlfunc.max(SM.club), sqlfunc.sum(SM.pnl),
            sqlfunc.sum(SM.rake), sqlfunc.sum(SM.hands),
        ).filter(*base_filters).group_by(SM.player_id).all()

        player_ids = [p[0] for p in players]
        xfer_adj = get_transfer_adjustments(player_ids)

        summary = []
        tot_pnl = tot_rake = tot_hands = 0
        for p in players:
            pnl = round(float(p[3] or 0) + xfer_adj.get(p[0], 0), 2)
            rake = round(float(p[4] or 0), 2)
            hands = int(p[5] or 0)
            summary.append({'name': p[1], 'id': p[0], 'club': p[2], 'pnl': pnl, 'rake': rake, 'hands': hands})
            tot_pnl += pnl
            tot_rake += rake
            tot_hands += hands
        summary.sort(key=lambda x: x['rake'], reverse=True)

    # Transfers
    transfer_filters = [MoneyTransfer.created_at >= datetime.combine(fd, datetime.min.time()),
                        MoneyTransfer.created_at <= datetime.combine(td, datetime.max.time())]
    if current_user.role == 'agent' and player_ids:
        transfer_filters.append(or_(MoneyTransfer.from_player_id.in_(player_ids), MoneyTransfer.to_player_id.in_(player_ids)))
    transfers = MoneyTransfer.query.filter(*transfer_filters).order_by(MoneyTransfer.created_at.asc()).all()

    xfer_list = []
    for t in transfers:
        il_time = t.created_at + timedelta(hours=3) if t.created_at else None
        xfer_list.append({
            'date': il_time.strftime('%d/%m/%Y %H:%M') if il_time else '',
            'from': t.from_name, 'to': t.to_name,
            'amount': round(t.amount, 2), 'desc': t.description or '',
        })

    return jsonify({
        'summary': summary,
        'totals': {'pnl': round(tot_pnl, 2), 'rake': round(tot_rake, 2), 'hands': tot_hands},
        'transfers': xfer_list,
    })


@main_bp.route('/api/report')
@login_required
def report_api():
    from app.models import DailyPlayerStats, DailyUpload, ArchivedUpload, ArchivedPlayerStats
    from datetime import datetime
    from sqlalchemy import func, or_
    from app.models import SAHierarchy, SARakeConfig

    from_date = request.args.get('from')
    to_date = request.args.get('to')
    player_id = request.args.get('player_id', '')
    period_id = request.args.get('period_id', '')
    club_names_raw = request.args.get('club_names', '')
    club_names = [c for c in club_names_raw.split(',') if c.strip()]

    if not from_date or not to_date:
        return jsonify({'error': 'missing dates'}), 400

    try:
        fd = datetime.strptime(from_date, '%Y-%m-%d').date()
        td = datetime.strptime(to_date, '%Y-%m-%d').date()
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400

    # Compute the agent's hierarchy for row-level channel filtering. When a
    # player appears in multiple channels (e.g. rows under sa_id=Hatofer AND
    # rows under club=AnDenDino), only the rows that belong to the agent's
    # own channels should be aggregated into their totals — otherwise reports
    # mixes in activity from outside the agent's scope.
    agent_sa_ids = []
    agent_club_names = list(club_names)
    if getattr(current_user, 'role', None) == 'agent' and current_user.player_id:
        _sa = current_user.player_id
        _all = {_sa}
        _all.update(h.child_sa_id for h in SAHierarchy.query.filter_by(parent_sa_id=_sa).all())
        _all.discard(''); _all.discard('-')
        agent_sa_ids = list(_all)
        if not agent_club_names:
            _rake_cfgs = SARakeConfig.query.filter_by(sa_id=_sa).filter(
                SARakeConfig.managed_club_id.isnot(None)).all()
            if _rake_cfgs:
                from app.union_data import get_members_hierarchy
                _clubs_data, _ = get_members_hierarchy()
                _cid_to_name = {c['club_id']: c['name'] for c in _clubs_data}
                # Fall back to raw managed_club_id as literal club name when
                # not registered in clubs_data (e.g. "Spc o").
                agent_club_names = [_cid_to_name.get(c.managed_club_id) or c.managed_club_id
                                    for c in _rake_cfgs]

    def _hierarchy_row_filter(M):
        """Row-level filter: keep only rows whose sa_id/agent_id is in our
        hierarchy, or whose club is one of our managed clubs. Returns None
        if the user is not an agent (no filtering applied — admin case)."""
        if not agent_sa_ids and not agent_club_names:
            return None
        preds = []
        if agent_sa_ids:
            preds.append(M.sa_id.in_(agent_sa_ids))
            preds.append(M.agent_id.in_(agent_sa_ids))
        if agent_club_names:
            preds.append(M.club.in_(agent_club_names))
        return or_(*preds)

    if period_id == 'all':
        # Free-choice: query both active and ALL archive periods in the
        # date range, sum per player. Caveat — if the same date exists in
        # multiple sources (e.g. an archive duplicates active), rows count
        # twice. Normal operation never produces such overlap; the admin
        # archive-period delete tool exists to clean up the rare cases.
        active_uploads = DailyUpload.query.filter(
            DailyUpload.upload_date >= fd,
            DailyUpload.upload_date <= td,
        ).all()
        active_upload_ids = [u.id for u in active_uploads]
        arch_pairs = ArchivedUpload.query.with_entities(
            ArchivedUpload.period_id, ArchivedUpload.original_id,
        ).filter(
            ArchivedUpload.upload_date >= fd,
            ArchivedUpload.upload_date <= td,
        ).all()

        if not active_upload_ids and not arch_pairs:
            return jsonify({'players': [], 'totals': {'pnl': 0, 'rake': 0, 'hands': 0}, 'days': 0,
                            'managed_clubs_totals': None})

        merged = {}  # player_id -> {nickname, club, pnl, rake, hands}

        def _merge(pid, nick, club, pnl, rake, hands):
            cur = merged.get(pid)
            if cur is None:
                merged[pid] = {'nickname': nick, 'club': club,
                               'pnl': float(pnl or 0), 'rake': float(rake or 0),
                               'hands': int(hands or 0)}
            else:
                cur['pnl'] += float(pnl or 0)
                cur['rake'] += float(rake or 0)
                cur['hands'] += int(hands or 0)

        if active_upload_ids:
            base_filters = [
                DailyPlayerStats.upload_id.in_(active_upload_ids),
                and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
            ]
            row_filter = _hierarchy_row_filter(DailyPlayerStats)
            if row_filter is not None:
                base_filters.append(row_filter)
            q = DailyPlayerStats.query.with_entities(
                DailyPlayerStats.player_id,
                func.max(DailyPlayerStats.nickname),
                func.max(DailyPlayerStats.club),
                func.sum(DailyPlayerStats.pnl),
                func.sum(DailyPlayerStats.rake),
                func.sum(DailyPlayerStats.hands),
            ).filter(*base_filters)
            if player_id:
                q = q.filter(DailyPlayerStats.player_id == player_id)
            for row in q.group_by(DailyPlayerStats.player_id).all():
                _merge(*row)

        if arch_pairs:
            from collections import defaultdict
            by_period = defaultdict(list)
            for ap_pid, uid in arch_pairs:
                by_period[ap_pid].append(uid)
            for ap_pid, uids in by_period.items():
                base_filters = [
                    ArchivedPlayerStats.period_id == ap_pid,
                    ArchivedPlayerStats.upload_id.in_(uids),
                    and_(ArchivedPlayerStats.role != 'Name Entry', ArchivedPlayerStats.role.isnot(None), ArchivedPlayerStats.role != ''),
                ]
                row_filter = _hierarchy_row_filter(ArchivedPlayerStats)
                if row_filter is not None:
                    base_filters.append(row_filter)
                q = ArchivedPlayerStats.query.with_entities(
                    ArchivedPlayerStats.player_id,
                    func.max(ArchivedPlayerStats.nickname),
                    func.max(ArchivedPlayerStats.club),
                    func.sum(ArchivedPlayerStats.pnl),
                    func.sum(ArchivedPlayerStats.rake),
                    func.sum(ArchivedPlayerStats.hands),
                ).filter(*base_filters)
                if player_id:
                    q = q.filter(ArchivedPlayerStats.player_id == player_id)
                for row in q.group_by(ArchivedPlayerStats.player_id).all():
                    _merge(*row)

        # Synthesize the same row-shape the rest of the function expects.
        results = [(pid, m['nickname'], m['club'], m['pnl'], m['rake'], m['hands'])
                   for pid, m in merged.items()]
        upload_ids = active_upload_ids + [uid for _, uid in arch_pairs]

        from app.union_data import get_transfer_adjustments
        xfer_adj = get_transfer_adjustments([r[0] for r in results])
        players = []
        total_pnl = total_rake = 0.0
        total_hands = 0
        for pid, nick, club, pnl, rake, hands in results:
            p = round(float(pnl) + xfer_adj.get(pid, 0), 2)
            r_ = round(float(rake), 2)
            h = int(hands)
            players.append({'player_id': pid, 'nickname': nick, 'club': club,
                            'pnl': p, 'rake': r_, 'hands': h})
            total_pnl += p; total_rake += r_; total_hands += h
        players.sort(key=lambda x: x['pnl'], reverse=True)
        return jsonify({
            'players': players,
            'totals': {'pnl': round(total_pnl, 2), 'rake': round(total_rake, 2), 'hands': total_hands},
            'days': len(upload_ids),
            'managed_clubs_totals': None,
        })

    if period_id:
        # Query from archive tables
        uploads = ArchivedUpload.query.filter(
            ArchivedUpload.period_id == int(period_id),
            ArchivedUpload.upload_date >= fd,
            ArchivedUpload.upload_date <= td
        ).all()
        upload_ids = [u.original_id for u in uploads]

        if not upload_ids:
            return jsonify({'players': [], 'totals': {'pnl': 0, 'rake': 0, 'hands': 0}, 'days': 0,
                            'managed_clubs_totals': None})

        base_filters = [
            ArchivedPlayerStats.period_id == int(period_id),
            ArchivedPlayerStats.upload_id.in_(upload_ids),
            and_(ArchivedPlayerStats.role != 'Name Entry', ArchivedPlayerStats.role.isnot(None), ArchivedPlayerStats.role != ''),
        ]
        row_filter = _hierarchy_row_filter(ArchivedPlayerStats)
        if row_filter is not None:
            base_filters.append(row_filter)
        query = ArchivedPlayerStats.query.with_entities(
            ArchivedPlayerStats.player_id,
            func.max(ArchivedPlayerStats.nickname),
            func.max(ArchivedPlayerStats.club),
            func.sum(ArchivedPlayerStats.pnl),
            func.sum(ArchivedPlayerStats.rake),
            func.sum(ArchivedPlayerStats.hands),
        ).filter(*base_filters)
        if player_id:
            query = query.filter(ArchivedPlayerStats.player_id == player_id)
        query = query.group_by(ArchivedPlayerStats.player_id)
    else:
        # Query from active tables (existing behavior)
        uploads = DailyUpload.query.filter(
            DailyUpload.upload_date >= fd,
            DailyUpload.upload_date <= td
        ).all()
        upload_ids = [u.id for u in uploads]

        if not upload_ids:
            return jsonify({'players': [], 'totals': {'pnl': 0, 'rake': 0, 'hands': 0}, 'days': 0,
                            'managed_clubs_totals': None})

        base_filters = [
            DailyPlayerStats.upload_id.in_(upload_ids),
            and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
        ]
        row_filter = _hierarchy_row_filter(DailyPlayerStats)
        if row_filter is not None:
            base_filters.append(row_filter)
        query = DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id,
            func.max(DailyPlayerStats.nickname),
            func.max(DailyPlayerStats.club),
            func.sum(DailyPlayerStats.pnl),
            func.sum(DailyPlayerStats.rake),
            func.sum(DailyPlayerStats.hands),
        ).filter(*base_filters)
        if player_id:
            query = query.filter(DailyPlayerStats.player_id == player_id)
        query = query.group_by(DailyPlayerStats.player_id)

    results = query.all()

    from app.union_data import get_transfer_adjustments
    xfer_adj = get_transfer_adjustments([r[0] for r in results])

    players = []
    total_pnl = 0
    total_rake = 0
    total_hands = 0
    for pid, nick, club, pnl, rake, hands in results:
        p = round(float(pnl or 0) + xfer_adj.get(pid, 0), 2)
        r = round(float(rake or 0), 2)
        h = int(hands or 0)
        players.append({'player_id': pid, 'nickname': nick, 'club': club,
                        'pnl': p, 'rake': r, 'hands': h})
        total_pnl += p
        total_rake += r
        total_hands += h

    players.sort(key=lambda x: x['pnl'], reverse=True)

    # Managed-clubs totals — sum rake/pnl over ALL players in the given clubs
    # in the same date range. Mirrors the dashboard's "רייק מועדונים" bucket,
    # which is added on top of the hierarchy total (overlap is counted twice —
    # this is intentional, to match dashboard arithmetic).
    managed_clubs_totals = None
    if club_names and upload_ids:
        if period_id:
            mc_q = ArchivedPlayerStats.query.with_entities(
                func.sum(ArchivedPlayerStats.pnl),
                func.sum(ArchivedPlayerStats.rake),
                func.sum(ArchivedPlayerStats.hands),
            ).filter(
                ArchivedPlayerStats.period_id == int(period_id),
                ArchivedPlayerStats.upload_id.in_(upload_ids),
                ArchivedPlayerStats.club.in_(club_names),
                and_(ArchivedPlayerStats.role != 'Name Entry', ArchivedPlayerStats.role.isnot(None), ArchivedPlayerStats.role != ''),
            ).first()
        else:
            mc_q = DailyPlayerStats.query.with_entities(
                func.sum(DailyPlayerStats.pnl),
                func.sum(DailyPlayerStats.rake),
                func.sum(DailyPlayerStats.hands),
            ).filter(
                DailyPlayerStats.upload_id.in_(upload_ids),
                DailyPlayerStats.club.in_(club_names),
                and_(DailyPlayerStats.role != 'Name Entry', DailyPlayerStats.role.isnot(None), DailyPlayerStats.role != ''),
            ).first()
        mc_pnl, mc_rake, mc_hands = mc_q if mc_q else (0, 0, 0)
        managed_clubs_totals = {
            'pnl': round(float(mc_pnl or 0), 2),
            'rake': round(float(mc_rake or 0), 2),
            'hands': int(mc_hands or 0),
        }

    return jsonify({
        'players': players,
        'totals': {'pnl': round(total_pnl, 2), 'rake': round(total_rake, 2), 'hands': total_hands},
        'days': len(upload_ids),
        'managed_clubs_totals': managed_clubs_totals,
    })


@main_bp.route('/api/report-dates')
@login_required
def report_dates_api():
    """Return list of dates that have upload data, plus archived periods."""
    from app.models import DailyUpload, ArchivedUpload, ArchivePeriod

    period_id = request.args.get('period_id', '')

    if period_id == 'all':
        # Free-choice mode: union of every dated row anywhere — active +
        # all archive periods. Lets the user pick a date range that spans
        # cycle boundaries.
        active = {u[0] for u in DailyUpload.query.with_entities(DailyUpload.upload_date).distinct().all() if u[0]}
        arch = {u[0] for u in ArchivedUpload.query.with_entities(ArchivedUpload.upload_date).distinct().all() if u[0]}
        dates = sorted({d.strftime('%Y-%m-%d') for d in (active | arch)})
    elif period_id:
        # Return dates for specific archived period
        archived = ArchivedUpload.query.with_entities(ArchivedUpload.upload_date).filter(
            ArchivedUpload.period_id == int(period_id)
        ).distinct().all()
        dates = [u[0].strftime('%Y-%m-%d') for u in archived]
    else:
        # Return active dates
        uploads = DailyUpload.query.with_entities(DailyUpload.upload_date).distinct().all()
        dates = [u[0].strftime('%Y-%m-%d') for u in uploads]

    # Always return periods list
    periods = ArchivePeriod.query.order_by(ArchivePeriod.last_date.desc()).all()
    periods_list = [{'id': p.id, 'label': p.label} for p in periods]

    # Current period label from active uploads
    from sqlalchemy import func as sqlfunc
    current_range = db.session.query(
        sqlfunc.min(DailyUpload.upload_date),
        sqlfunc.max(DailyUpload.upload_date)
    ).first()
    current_label = ''
    if current_range and current_range[0] is not None:
        f, l = current_range
        current_label = f"{f.strftime('%d/%m/%Y')} — {l.strftime('%d/%m/%Y')}"

    return jsonify({'dates': dates, 'periods': periods_list, 'current_label': current_label})


@main_bp.route('/api/tournament-players')
@login_required
def tournament_players_api():
    """Return players who played in a specific tournament."""
    from app.models import PlayerSession
    title = request.args.get('title', '')
    if not title:
        return jsonify({'players': []})
    sessions = PlayerSession.query.filter_by(table_name=title, game_type='MTT').all()
    players = []
    for s in sessions:
        players.append({
            'player_id': s.player_id,
            'pnl': round(s.pnl, 2),
        })
    # Get nicknames
    from app.models import DailyPlayerStats
    nicks = dict(DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id, func.max(DailyPlayerStats.nickname)
    ).group_by(DailyPlayerStats.player_id).all())
    for p in players:
        p['nickname'] = nicks.get(p['player_id'], p['player_id'])
    players.sort(key=lambda x: x['pnl'], reverse=True)
    return jsonify({'players': players})


@main_bp.route('/api/player-record/<player_id>')
@login_required
def player_record_api(player_id):
    from app.models import (PlayerSession, DailyUpload,
                             ArchivedPlayerSession, ArchivedUpload)
    # Date filter — same shape as the dashboard; when present, scope to
    # active uploads in the range AND archived uploads in the matching
    # period buckets. Without this, the drill-down only ever shows
    # active-table sessions and silently hides the archive history that
    # the parent card is actually summing.
    requested_dates = requested_date_filter()
    sessions = []

    if requested_dates:
        upload_ids_filter, _, _, _, archive_buckets = _resolve_date_uploads(requested_dates)

        # Active sessions in the filtered active uploads
        if upload_ids_filter:
            for s, upload_date in (PlayerSession.query
                                    .join(DailyUpload, PlayerSession.upload_id == DailyUpload.id)
                                    .add_columns(DailyUpload.upload_date)
                                    .filter(PlayerSession.player_id == player_id,
                                            PlayerSession.upload_id.in_(upload_ids_filter))
                                    .order_by(DailyUpload.upload_date.asc())
                                    .all()):
                sessions.append({
                    'table': s.table_name,
                    'game': s.game_type,
                    'blinds': s.blinds or '',
                    'date': upload_date.strftime('%d/%m/%Y') if upload_date else '',
                    'pnl': round(s.pnl, 2),
                })

        # Archived sessions across the (period_id, upload_ids) buckets.
        # Join to ArchivedUpload so we get the original upload_date for display.
        if archive_buckets:
            arc_clause = _archive_filter(ArchivedPlayerSession, archive_buckets)
            au_join = and_(
                ArchivedUpload.period_id == ArchivedPlayerSession.period_id,
                ArchivedUpload.original_id == ArchivedPlayerSession.upload_id,
            )
            for s, upload_date in (ArchivedPlayerSession.query
                                    .join(ArchivedUpload, au_join)
                                    .add_columns(ArchivedUpload.upload_date)
                                    .filter(ArchivedPlayerSession.player_id == player_id,
                                            arc_clause)
                                    .order_by(ArchivedUpload.upload_date.asc())
                                    .all()):
                sessions.append({
                    'table': s.table_name,
                    'game': s.game_type,
                    'blinds': s.blinds or '',
                    'date': upload_date.strftime('%d/%m/%Y') if upload_date else '',
                    'pnl': round(s.pnl, 2),
                })

        # Re-sort by date so active + archive interleave chronologically
        sessions.sort(key=lambda x: x['date'].split('/')[::-1] if x['date'] else [])
    else:
        # No filter — keep the legacy all-active behaviour
        db_sessions = (PlayerSession.query
                       .join(DailyUpload, PlayerSession.upload_id == DailyUpload.id)
                       .add_columns(DailyUpload.upload_date)
                       .filter(PlayerSession.player_id == player_id)
                       .order_by(DailyUpload.upload_date.asc())
                       .all())
        for s, upload_date in db_sessions:
            sessions.append({
                'table': s.table_name,
                'game': s.game_type,
                'blinds': s.blinds or '',
                'date': upload_date.strftime('%d/%m/%Y') if upload_date else '',
                'pnl': round(s.pnl, 2),
            })

    total_pnl = round(sum(s['pnl'] for s in sessions), 2)

    # Manual rake (rakeback) credited to this player in collection cycles —
    # shown as extra rows in the record so the total reflects what the
    # player actually received.
    from app.models import CollectionCycle, PlayerPayment
    rake_rows = []
    for pay in PlayerPayment.query.filter_by(player_id=player_id).all():
        if pay.manual_rake:
            cyc = CollectionCycle.query.get(pay.cycle_id)
            rake_rows.append({
                'cycle': cyc.label if cyc else '',
                'date': pay.paid_at.strftime('%d/%m/%Y') if pay.paid_at else '',
                'amount': round(pay.manual_rake, 2),
            })
    rake_total = round(sum(r['amount'] for r in rake_rows), 2)
    grand_total = round(total_pnl + rake_total, 2)
    return jsonify({'sessions': sessions, 'total_pnl': total_pnl,
                    'rake_rows': rake_rows, 'rake_total': rake_total,
                    'grand_total': grand_total})


@main_bp.route('/transactions')
@login_required
def transactions():
    tx_type = request.args.get('type', '')
    category = request.args.get('category', '')

    query = Transaction.query.filter_by(user_id=current_user.id)

    if tx_type in ('income', 'expense'):
        query = query.filter_by(type=tx_type)
    if category:
        query = query.filter_by(category=category)

    all_transactions = query.order_by(Transaction.date.desc()).all()

    return render_template('main/transactions.html',
                           transactions=all_transactions,
                           income_categories=INCOME_CATEGORIES,
                           expense_categories=EXPENSE_CATEGORIES,
                           selected_type=tx_type,
                           selected_category=category)


@main_bp.route('/transactions/add', methods=['GET', 'POST'])
@login_required
def add_transaction():
    if request.method == 'POST':
        tx_type = request.form.get('type')
        amount_str = request.form.get('amount', '')
        category = request.form.get('category', '').strip()
        description = request.form.get('description', '').strip()
        date_str = request.form.get('date', '')

        error = None
        try:
            amount = float(amount_str)
            if amount <= 0:
                error = 'הסכום חייב להיות חיובי.'
        except ValueError:
            error = 'סכום לא תקין.'

        if not error:
            if tx_type not in ('income', 'expense'):
                error = 'סוג עסקה לא תקין.'
            elif not category:
                error = 'יש לבחור קטגוריה.'

        if not error:
            try:
                tx_date = date.fromisoformat(date_str)
            except ValueError:
                tx_date = date.today()

            transaction = Transaction(
                user_id=current_user.id,
                type=tx_type,
                amount=amount,
                category=category,
                description=description,
                date=tx_date
            )
            db.session.add(transaction)
            db.session.commit()
            flash('העסקה נוספה בהצלחה.', 'success')
            return redirect(url_for('main.transactions'))

        flash(error, 'danger')

    return render_template('main/add_transaction.html',
                           income_categories=INCOME_CATEGORIES,
                           expense_categories=EXPENSE_CATEGORIES,
                           today=date.today().isoformat())


@main_bp.route('/transactions/delete/<int:tx_id>', methods=['POST'])
@login_required
def delete_transaction(tx_id):
    transaction = Transaction.query.filter_by(id=tx_id, user_id=current_user.id).first_or_404()
    db.session.delete(transaction)
    db.session.commit()
    flash('העסקה נמחקה.', 'info')
    return redirect(url_for('main.transactions'))
