import pandas as pd
import os

# Mutable config so reset can clear it
_config = {
    'excel_path': os.environ.get(
        'UNION_EXCEL_PATH',
        r'C:\Users\Administrator\Downloads\קבצים\18.xlsx'
    )
}


def set_excel_path(path):
    _config['excel_path'] = path


def get_excel_path():
    return _config['excel_path']


def _load_sa_hierarchy():
    """Load parent→children SA mapping from DB. Cached per-request — see
    `get_sa_children` for the public lookup."""
    return _request_cached('sa_hierarchy_map', _load_sa_hierarchy_uncached)


def _load_sa_hierarchy_uncached():
    from app.models import SAHierarchy
    hierarchy = {}
    for row in SAHierarchy.query.all():
        hierarchy.setdefault(row.parent_sa_id, []).append(row.child_sa_id)
    return hierarchy


def get_sa_children(parent_sa_id):
    """Return [child_sa_id, ...] for a parent SA, using a single cached
    SAHierarchy.query.all() per request instead of one query per parent.

    Hot paths called this `SAHierarchy.query.filter_by(parent_sa_id=X).all()`
    inside loops, multiplying DB roundtrips. The full table is small enough
    to fetch once and look up locally."""
    return list(_load_sa_hierarchy().get(parent_sa_id, []))


def get_sa_descendants(parent_sa_id):
    """Return every SA id below `parent_sa_id`, at any depth.

    `get_sa_children` is one level only. That was fine while the tree was
    flat, but a sub-SA can itself have sub-SAs (e.g. Mangisto San →
    niroha27 → niroha02), and those grandchildren fell out of the parent's
    roll-up entirely: not in the parent's totals, and not inside any card
    on the parent's dashboard. Walking to full depth keeps a branch whole,
    so a manager's number always covers everyone actually under them.

    Cycle-safe — a malformed hierarchy row (A→B, B→A) would otherwise
    recurse forever. Order is breadth-first; the parent itself is never
    included.
    """
    hierarchy = _load_sa_hierarchy()
    out, seen = [], {parent_sa_id}
    queue = list(hierarchy.get(parent_sa_id, []))
    while queue:
        node = queue.pop(0)
        if not node or node in seen:
            continue
        seen.add(node)
        out.append(node)
        queue.extend(hierarchy.get(node, []))
    return out


def get_managed_clubs_all_cfgs():
    """All SARakeConfig rows that have a managed_club_id (i.e. SA→club
    assignments). Cached per-request — many helpers walked this list once
    each, multiplying DB roundtrips."""
    from app.models import SARakeConfig
    return _request_cached(
        'managed_clubs_all_cfgs',
        lambda: SARakeConfig.query.filter(SARakeConfig.managed_club_id.isnot(None)).all(),
    )


def get_all_player_assignments():
    """All PlayerAssignment rows. Cached per-request — `get_agent_totals`
    walks them once per call, and admin overview calls `get_agent_totals`
    6 times."""
    from app.models import PlayerAssignment
    return _request_cached(
        'player_assignments_all',
        lambda: PlayerAssignment.query.all(),
    )


def get_all_super_agents():
    """Returns list of all unique super agents from the Excel: [{id, nick, club}]."""
    sheets = _read_sheets()
    if 'Union Member Statistics' not in sheets:
        return []
    df = sheets['Union Member Statistics']
    sa_map = {}
    current_club = ''
    for i in range(6, len(df)):
        row = df.iloc[i]
        if '(ID:' in str(row.iloc[0]):
            current_club = str(row.iloc[0]).split(' (ID:')[0]
        sa_id = str(row.iloc[2])
        sa_nick = str(row.iloc[3])
        if sa_id not in ('-', 'nan') and sa_id not in sa_map:
            sa_map[sa_id] = {'id': sa_id, 'nick': sa_nick, 'club': current_club}
    return sorted(sa_map.values(), key=lambda x: x['nick'].lower())


def resolve_club_name(club_id):
    """Return the club display name for a given club_id.

    Matches the Excel Union Member Statistics first, then falls back to
    treating club_id as a literal club name if rows exist anywhere in
    the system for that name (active uploads, the archive, or as a
    managed club in SARakeConfig). Returns None if no such club is
    known. Used by report/export routes that need to accept either
    numeric Excel club_ids or DB-only names (e.g. "Spc o", "SPC TP").

    Why all three fallbacks: a "My Clubs" card can be rendered on the
    agent dashboard for a managed club that has only archive rows
    (cycle just rolled), or for one that is administratively configured
    in SARakeConfig but has no uploads yet. Both cases used to fail
    the export button with "מועדון לא נמצא" because we only checked the
    active table.
    """
    if not club_id:
        return None
    clubs_data, _ = get_members_hierarchy()
    for c in clubs_data:
        if c['club_id'] == club_id:
            return c['name']
    # Fall back to DB — accept the literal as a club name if it is known
    # in any of these sources.
    from app.models import DailyPlayerStats, ArchivedPlayerStats, SARakeConfig
    if DailyPlayerStats.query.filter(
            DailyPlayerStats.club == club_id).first():
        return club_id
    if ArchivedPlayerStats.query.filter(
            ArchivedPlayerStats.club == club_id).first():
        return club_id
    if SARakeConfig.query.filter(
            SARakeConfig.managed_club_id == club_id).first():
        return club_id
    return None


def get_all_clubs():
    """Returns list of all clubs: [{club_id, name}].

    Includes clubs from the Excel Union Member Statistics sheet (with real
    club_id), plus clubs that appear only in DailyPlayerStats rows but have
    no Excel entry (e.g. "Spc o"). For DB-only clubs, club_id equals the
    club name — SARakeConfig handles this via literal-name fallback.
    """
    clubs = []
    seen_names = set()
    sheets = _read_sheets()
    if 'Union Member Statistics' in sheets:
        df = sheets['Union Member Statistics']
        for i in range(6, len(df)):
            cell = str(df.iloc[i, 0])
            if '(ID:' in cell:
                name = cell.split(' (ID:')[0]
                clubs.append({
                    'club_id': cell.split('(ID:')[1].rstrip(')'),
                    'name': name,
                })
                seen_names.add(name)
    # Append DB-only clubs (not in Excel) — use name as club_id
    from app.models import DailyPlayerStats
    db_clubs = {r[0] for r in DailyPlayerStats.query.with_entities(
        DailyPlayerStats.club
    ).filter(DailyPlayerStats.club.isnot(None),
             DailyPlayerStats.club != '').distinct().all() if r[0]}
    for c in sorted(db_clubs - seen_names):
        clubs.append({'club_id': c, 'name': c})
    return clubs


def get_all_members():
    """Returns list of all unique members: [{player_id, nickname, role, club, sa_nick, agent_nick}]."""
    sheets = _read_sheets()
    if 'Union Member Statistics' not in sheets:
        return []
    df = sheets['Union Member Statistics']
    members = []
    seen = set()
    current_club = ''
    for i in range(6, len(df)):
        row = df.iloc[i]
        if '(ID:' in str(row.iloc[0]):
            current_club = str(row.iloc[0]).split(' (ID:')[0]

        # Add Super Agent if not seen
        sa_id = str(row.iloc[2])
        sa_nick = str(row.iloc[3])
        if sa_id not in ('-', 'nan') and sa_id not in seen:
            seen.add(sa_id)
            members.append({
                'player_id': sa_id, 'nickname': sa_nick,
                'role': 'Super Agent', 'club': current_club,
                'sa_nick': '-', 'agent_nick': '-',
            })

        # Add Agent if not seen
        ag_id = str(row.iloc[4])
        ag_nick = str(row.iloc[5])
        if ag_id not in ('-', 'nan') and ag_id not in seen:
            seen.add(ag_id)
            members.append({
                'player_id': ag_id, 'nickname': ag_nick,
                'role': 'Agent', 'club': current_club,
                'sa_nick': sa_nick, 'agent_nick': '-',
            })

        # Add Player
        pid = str(row.iloc[8])
        nickname = str(row.iloc[9])
        if nickname in ('nan', '-') or pid in seen:
            continue
        seen.add(pid)
        members.append({
            'player_id': pid,
            'nickname': nickname,
            'role': str(row.iloc[7]),
            'club': current_club,
            'sa_nick': sa_nick if sa_nick not in ('nan', '-') else '-',
            'agent_nick': ag_nick if ag_nick not in ('nan', '-') else '-',
        })
    return sorted(members, key=lambda x: x['nickname'].lower())


_CACHE_MISS = object()


def _request_cached(key, factory):
    """Memoize `factory()` on flask.g for the lifetime of one request.

    Many helpers here (Excel parsing, get_members_hierarchy,
    get_player_overrides) are called 3–10 times per dashboard render; caching
    them per-request collapses that to a single computation. Each new request
    still re-runs `factory`, so upload/DB changes appear on the very next
    page load — no stale-data risk."""
    try:
        from flask import g, has_app_context
    except Exception:
        return factory()
    if not has_app_context():
        return factory()
    cache = getattr(g, '_union_request_cache', None)
    if cache is None:
        cache = {}
        g._union_request_cache = cache
    val = cache.get(key, _CACHE_MISS)
    if val is _CACHE_MISS:
        val = factory()
        cache[key] = val
    return val


def _read_sheets():
    return _request_cached('sheets', _read_sheets_uncached)


def _read_sheets_uncached():
    import io
    # Try local file first
    path = get_excel_path()
    if path and os.path.exists(path):
        return pd.read_excel(path, sheet_name=None, header=None)

    # Fallback: read from DB (for Vercel/cloud)
    try:
        from app.models import ActiveExcelData
        active = ActiveExcelData.query.order_by(ActiveExcelData.id.desc()).first()
        if active and active.file_data:
            return pd.read_excel(io.BytesIO(active.file_data), sheet_name=None, header=None)
    except Exception:
        pass

    return {}


def get_union_overview():
    sheets = _read_sheets()
    if 'Union Overview' not in sheets:
        meta = {'union_name': '-', 'union_id': '-', 'period': '-'}
        return meta, [], {'active_players': 0, 'total_hands': 0, 'total_fee': 0, 'pnl': 0}
    df = sheets['Union Overview']

    meta = {
        'union_name': str(df.iloc[0, 0]).replace('Union Name : ', ''),
        'union_id': str(df.iloc[1, 0]).replace('Union ID : ', ''),
        'period': str(df.iloc[2, 0]).replace('Period : ', ''),
    }

    # Col layout: 0=No, 1=NaN(Country), 2=ClubID, 3=ClubName, 4=MasterID,
    #             5=MasterNick, 6=ActivePlayers, 7=TotalHands, 8=TotalFee,
    #             9-19=sub-fees (incl. Non-Chip Prize Value added 2026-05), 20=P&L
    clubs = []
    for i in range(5, len(df)):
        row = df.iloc[i]
        no = str(row.iloc[0])
        if no == 'TOTAL':
            total = {
                'active_players': _num(row.iloc[6]),
                'total_hands': _num(row.iloc[7]),
                'total_fee': _num(row.iloc[8]),
                'pnl': (_num(row.iloc[20]) if len(row) > 20
                        else (_num(row.iloc[17]) if len(row) > 17 else 0)),
            }
            break
        clubs.append({
            'no': _num(row.iloc[0]),
            'club_id': str(row.iloc[2]),
            'club_name': str(row.iloc[3]),
            'master_id': str(row.iloc[4]),
            'master_nickname': str(row.iloc[5]),
            'active_players': _num(row.iloc[6]),
            'total_hands': _num(row.iloc[7]),
            'total_fee': _num(row.iloc[8]),
            'pnl': (_num(row.iloc[20]) if len(row) > 20
                    else (_num(row.iloc[17]) if len(row) > 17 else 0)),
        })
    else:
        total = {}

    return meta, clubs, total


def get_ring_games():
    sheets = _read_sheets()
    if 'Union Ring Game Statistics' not in sheets:
        return [], {'hands': 0, 'buy_in': 0, 'rake': 0}
    df = sheets['Union Ring Game Statistics']

    # Col layout: 0=ClubID, 1=ClubName, 2=TableName, 3=GameType, 4=Role,
    #             5=CreatorID, 6=CreatorNick, 7=BuyinMin, 8=BuyinMax,
    #             9=Rake%, 10=RakeCap, 11=SB, 12=BB, 13=Ante,
    #             14=Insurance, 15=EVCashout, 16=Start, 17=End, 18=Duration,
    #             19=Players, 20=Hands, 21=BuyinAmt, 22=Rake
    games = []
    total_hands = 0
    for i in range(5, len(df)):
        row = df.iloc[i]
        club_name = str(row.iloc[1])
        if club_name in ('nan', 'TOTAL'):
            continue
        hands = _num(row.iloc[20])
        total_hands += hands
        start_raw = str(row.iloc[16])[:10]  # "2026-04-08"
        try:
            parts = start_raw.split('-')
            date_fmt = f'{parts[2]}/{parts[1]}/{parts[0]}'
        except Exception:
            date_fmt = start_raw
        games.append({
            'club_name': club_name,
            'table_name': str(row.iloc[2]),
            'game_type': str(row.iloc[3]),
            'creator': str(row.iloc[6]),
            'blinds': f"{row.iloc[11]}/{row.iloc[12]}",
            'players': _num(row.iloc[19]),
            'hands': hands,
            'buy_in': _num(row.iloc[21]),
            'rake': _num(row.iloc[22]),
            'start': str(row.iloc[16])[:16],
            'date': date_fmt,
            'duration': str(row.iloc[18]),
        })

    last = df.iloc[-1]
    totals = {
        'hands': total_hands,
        'buy_in': _num(last.iloc[21]),
        'rake': _num(last.iloc[22]),
    }
    return games, totals


def get_mtts():
    sheets = _read_sheets()
    if 'Union MTT Statistics' not in sheets:
        return [], {'entries': 0, 'total_buyin': 0, 'prize_pool': 0}
    df = sheets['Union MTT Statistics']

    # Col layout: 0=ClubID, 1=ClubName, 2=Title, 3=Status, 4=GameType,
    #             5=Role, 6=CreatorID, 7=CreatorNick, 8=Buyin, 9=Fee,
    #             10=ReEntry, 11=GTD, 12=Structure, 13=Rake%,
    #             14=Start, 15=End, 16=Duration, 17=Entries,
    #             18=TotalBuyinChips, 19=TotalBuyinTickets,
    #             20=TotalReEntryChips, 21=TotalReEntryTickets,
    #             22=PayoutPrizeChips, 23=PayoutPrizeTickets,
    #             24=BountyPrize, 25=..., 26=TotalPrizePool, 27=..., 28=Overlay
    mtts = []
    total_entries = 0
    for i in range(6, len(df)):
        row = df.iloc[i]
        club_name = str(row.iloc[1])
        if club_name in ('nan', 'TOTAL'):
            continue
        title = str(row.iloc[2])
        if title == 'TOTAL':
            break
        entries = _num(row.iloc[17])
        total_entries += int(entries)
        mtts.append({
            'club_name': club_name,
            'title': title,
            'status': str(row.iloc[3]),
            'game_type': str(row.iloc[4]),
            'creator': str(row.iloc[7]),
            'buyin': _num(row.iloc[8]),
            'fee': _num(row.iloc[9]),
            'reentry': str(row.iloc[10]),
            'gtd': _num(row.iloc[11]),
            'entries': entries,
            'prize_pool': _num(row.iloc[26]),
            'start': str(row.iloc[14])[:16] if str(row.iloc[14]) != 'nan' else '-',
            'duration': str(row.iloc[16]),
        })

    last = df.iloc[-1]
    total_rake = round(sum(m['fee'] * m['entries'] for m in mtts if m['fee'] > 0), 2)
    totals = {
        'entries': total_entries,
        'total_buyin': _num(last.iloc[18]),
        'prize_pool': _num(last.iloc[26]),
        'total_rake': total_rake,
    }
    return mtts, totals


def get_top_members(limit=20):
    sheets = _read_sheets()
    if 'Union Member Statistics' not in sheets:
        return [], []
    df = sheets['Union Member Statistics']
    # Hands Total is always the last column; layout shifted 152→156 on 2026-04-16
    hands_col = df.shape[1] - 1

    # Col layout (row 5 sub-headers): 0=ClubGroup, 1=No, 2=SuperAgentID,
    # 3=SuperAgentNick, 4=AgentID, 5=AgentNick, 6=Country, 7=Role,
    # 8=MemberID, 9=Nickname, 10=P&L_Ring_NLH, 11=P&L_Ring_PLO,
    # 12-17=other game P&L, 37=P&L_Total, 64=Rake_Total, last=Hands_Total
    members = []
    current_club = ''
    for i in range(6, len(df)):
        row = df.iloc[i]
        club_cell = str(row.iloc[0])
        if '(ID:' in club_cell:
            current_club = club_cell.split(' (ID:')[0]

        nickname = str(row.iloc[9])
        if nickname in ('nan', '-'):
            continue

        members.append({
            'club': current_club,
            'member_id': str(row.iloc[8]),
            'nickname': nickname,
            'country': str(row.iloc[6]),
            'pnl_total': _num(row.iloc[37]),
            'rake_total': _num(row.iloc[64]),
            'hands_total': _num(row.iloc[hands_col]),
        })

    members.sort(key=lambda x: x['pnl_total'], reverse=True)
    return members[:limit], members[-limit:][::-1]


def get_members_hierarchy():
    """Returns list of clubs, each with super_agents → agents → players hierarchy."""
    return _request_cached('members_hierarchy', _get_members_hierarchy_uncached)


def _get_members_hierarchy_uncached():
    sheets = _read_sheets()
    if 'Union Member Statistics' not in sheets:
        return [], {'rake': 0, 'pnl': 0}
    df = sheets['Union Member Statistics']
    hands_col = df.shape[1] - 1

    clubs = []
    current_club = None

    for i in range(6, len(df)):
        row = df.iloc[i]
        club_cell = str(row.iloc[0])

        # New club block
        if '(ID:' in club_cell:
            current_club = {
                'name': club_cell.split(' (ID:')[0],
                'club_id': club_cell.split('(ID:')[1].rstrip(')'),
                'super_agents': {},   # sa_id → {id, nick, agents: {}, direct_members: []}
                'no_sa_members': [],  # members without super agent
            }
            clubs.append(current_club)

        nickname = str(row.iloc[9])
        if nickname in ('nan', '-') or current_club is None:
            continue

        member = {
            'player_id': str(row.iloc[8]),
            'nickname': nickname,
            'role': str(row.iloc[7]),
            'country': str(row.iloc[6]),
            'sa_id': str(row.iloc[2]),
            'sa_nick': str(row.iloc[3]),
            'agent_id': str(row.iloc[4]),
            'agent_nick': str(row.iloc[5]),
            'pnl_total': _num(row.iloc[37]),
            'rake_total': _num(row.iloc[64]),
            'hands_total': _num(row.iloc[hands_col]),
        }

        sa_id = member['sa_id']
        agent_id = member['agent_id']

        # Accumulate club totals
        current_club['total_rake'] = round(current_club.get('total_rake', 0) + member['rake_total'], 2)
        current_club['total_pnl']  = round(current_club.get('total_pnl', 0)  + member['pnl_total'],  2)

        if sa_id == '-':
            current_club['no_sa_members'].append(member)
            continue

        # Ensure super agent entry exists
        if sa_id not in current_club['super_agents']:
            current_club['super_agents'][sa_id] = {
                'id': sa_id,
                'nick': member['sa_nick'],
                'agents': {},
                'direct_members': [],
            }
        sa = current_club['super_agents'][sa_id]

        if agent_id == '-':
            sa['direct_members'].append(member)
        else:
            if agent_id not in sa['agents']:
                sa['agents'][agent_id] = {
                    'id': agent_id,
                    'nick': member['agent_nick'],
                    'members': [],
                }
            sa['agents'][agent_id]['members'].append(member)

    # Apply SA hierarchy: nest child SAs under parent SAs
    hierarchy = _load_sa_hierarchy()
    # Build reverse map: child_sa_id → parent_sa_id
    child_to_parent = {}
    for parent_id, children in hierarchy.items():
        for child_id in children:
            child_to_parent[child_id] = parent_id

    for club in clubs:
        sa_dict = club['super_agents']
        # For each child SA that exists in this club, move it under its parent
        for child_id, parent_id in child_to_parent.items():
            if child_id in sa_dict and parent_id in sa_dict:
                parent_sa = sa_dict[parent_id]
                if 'child_super_agents' not in parent_sa:
                    parent_sa['child_super_agents'] = {}
                parent_sa['child_super_agents'][child_id] = sa_dict[child_id]
                del sa_dict[child_id]

    # Grand totals across all clubs
    grand_rake = round(sum(c.get('total_rake', 0) for c in clubs), 2)
    grand_pnl  = round(sum(c.get('total_pnl',  0) for c in clubs), 2)
    grand = {'rake': grand_rake, 'pnl': grand_pnl}

    return clubs, grand


def get_ring_game_detail():
    """Returns list of table sessions with player results."""
    sheets = _read_sheets()
    if 'Union Ring Game Detail' not in sheets:
        return []
    df = sheets['Union Ring Game Detail']

    tables = []
    current = None
    pending_date = ''  # date from Start/End Time row, applied to next table

    for i in range(len(df)):
        col0 = str(df.iloc[i, 0])

        if col0.startswith('Start/End Time :'):
            # "Start/End Time : 2026-04-08 01:49:18 ~ Not Ended (UTC -5:00)"
            try:
                raw = col0.split('Start/End Time :')[1].strip()
                date_str = raw.split(' ')[0]  # "2026-04-08"
                parts = date_str.split('-')
                pending_date = f'{parts[2]}/{parts[1]}/{parts[0]}'  # "08/04/2026"
            except Exception:
                pending_date = ''

        elif col0.startswith('Table Name :'):
            # "Table Name : PLO6 1/2 D.B , Creator : SHIFKA(1478-4435) , Club : SPC Un(970996)"
            try:
                table_name = col0.split('Table Name : ')[1].split(' , Creator')[0].strip()
                club = col0.split('Club : ')[1].rsplit('(', 1)[0].strip()
            except Exception:
                table_name, club = col0, ''
            current = {'table_name': table_name, 'club': club,
                       'game_type': '', 'blinds': '', 'date': pending_date, 'players': []}
            tables.append(current)

        elif col0.startswith('Table Information :'):
            if current:
                try:
                    current['game_type'] = col0.split('Game : ')[1].split(' ,')[0].strip()
                    current['blinds'] = col0.split('Blinds : ')[1].split(' ,')[0].strip()
                except Exception:
                    pass

        elif current is not None and col0 not in ('Club', 'ID', 'Total', 'nan'):
            # Player data row: col0 is club ID (numeric string), col2 is player ID (XXXX-XXXX)
            player_id = str(df.iloc[i, 2])
            if '-' in player_id and len(player_id) == 9:
                current['players'].append({
                    'club_id': col0,
                    'club_name': str(df.iloc[i, 1]),
                    'player_id': player_id,
                    'nickname': str(df.iloc[i, 3]),
                    'buyin': _num(df.iloc[i, 4]),
                    'cashout': _num(df.iloc[i, 5]),
                    'hands': _num(df.iloc[i, 6]),
                    'rake': _num(df.iloc[i, 12]),
                    'pnl': _num(df.iloc[i, 13]),
                })

    return tables


def get_super_agent_tables():
    """Returns list of super agents, each with their agents and members + stats."""
    sheets = _read_sheets()
    if 'Union Member Statistics' not in sheets:
        return []
    df = sheets['Union Member Statistics']
    hands_col = df.shape[1] - 1

    sa_map = {}   # (club, sa_id) → sa dict
    order = []    # preserve insertion order

    current_club = ''
    for i in range(6, len(df)):
        row = df.iloc[i]
        if '(ID:' in str(row.iloc[0]):
            current_club = str(row.iloc[0]).split(' (ID:')[0]

        nickname = str(row.iloc[9])
        if nickname in ('nan', '-'):
            continue

        sa_id   = str(row.iloc[2])
        sa_nick = str(row.iloc[3])
        if sa_id == '-':
            continue

        ag_id   = str(row.iloc[4])
        ag_nick = str(row.iloc[5])
        role    = str(row.iloc[7])
        pnl     = _num(row.iloc[37])
        rake    = _num(row.iloc[64])
        hands   = _num(row.iloc[hands_col])
        pid     = str(row.iloc[8])

        key = (current_club, sa_id)
        if key not in sa_map:
            sa_map[key] = {
                'sa_id': sa_id,
                'sa_nick': sa_nick,
                'club': current_club,
                'agents': {},   # ag_id → {id, nick, members:[]}
                'direct': [],
                'total_pnl': 0, 'total_rake': 0, 'total_hands': 0,
            }
            order.append(key)

        sa = sa_map[key]
        sa['total_pnl']   = round(sa['total_pnl']   + pnl,   2)
        sa['total_rake']  = round(sa['total_rake']  + rake,  2)
        sa['total_hands'] = round(sa['total_hands'] + hands, 0)

        member = {'player_id': pid, 'nickname': nickname, 'role': role,
                  'pnl': pnl, 'rake': rake, 'hands': hands}

        if ag_id == '-':
            sa['direct'].append(member)
        else:
            if ag_id not in sa['agents']:
                sa['agents'][ag_id] = {'id': ag_id, 'nick': ag_nick,
                                       'members': [],
                                       'total_pnl': 0, 'total_rake': 0, 'total_hands': 0}
            ag = sa['agents'][ag_id]
            ag['members'].append(member)
            ag['total_pnl']   = round(ag['total_pnl']   + pnl,   2)
            ag['total_rake']  = round(ag['total_rake']  + rake,  2)
            ag['total_hands'] = round(ag['total_hands'] + hands, 0)

    return [sa_map[k] for k in order]


def get_child_sa_entries(parent_sa_ids, managed_club_names=None):
    """Resolve the list of child Super Agents under one or more parent SAs,
    DB-first with Excel enrichment.

    This is the canonical way to enumerate child SAs for dashboards,
    reports, and audits. It guarantees DB-only children (e.g. added via
    the admin control panel without appearing in the Excel workbook yet)
    are never dropped — preventing the recurring "SA assigned in control
    panel but invisible in the dashboard" bug class.

    Each returned entry has the same shape used by the agent-dashboard
    template:
        sa_id, sa_nick, club, agents, direct, total_pnl, total_rake,
        total_hands, _source ('excel' | 'db_only')

    Parameters
    ----------
    parent_sa_ids : iterable of str
        Player ids of the parent SA(s). The function queries SAHierarchy
        for each and collects every child_sa_id.
    managed_club_names : iterable of str, optional
        Club names that belong to the parent's managed-club bucket. Any
        Excel entry whose only club matches these is skipped so personal
        (SA-hierarchy) and clubs buckets never overlap.

    Returns
    -------
    list of dicts, deduplicated by sa_id. Excel entries with the same
    sa_id in multiple clubs are merged — their `agents` dicts combined
    and their `club` strings joined with ", ".
    """
    from app.models import DailyPlayerStats
    from sqlalchemy import func as sqlfunc

    managed_set = set(managed_club_names or [])

    # DB = source of truth for "which SAs are my children"
    child_ids = []
    seen_ids = set()
    for pid in parent_sa_ids:
        if not pid:
            continue
        for cid in get_sa_children(pid):
            if cid and cid not in seen_ids:
                seen_ids.add(cid)
                child_ids.append(cid)

    if not child_ids:
        return []

    # Excel = optional enrichment. Only call it when there are children
    # to resolve (keeps cheap paths cheap).
    excel_by_sa = {}
    for sa in get_super_agent_tables():
        if sa.get('sa_id') in seen_ids and sa.get('club', '') not in managed_set:
            excel_by_sa.setdefault(sa['sa_id'], []).append(sa)

    # Nickname/club fallback for DB-only children not represented in Excel
    missing_ids = [cid for cid in child_ids if cid not in excel_by_sa]
    fallback = {}
    if missing_ids:
        rows = DailyPlayerStats.query.with_entities(
            DailyPlayerStats.player_id,
            sqlfunc.max(DailyPlayerStats.nickname),
            sqlfunc.max(DailyPlayerStats.club),
        ).filter(DailyPlayerStats.player_id.in_(missing_ids)
                 ).group_by(DailyPlayerStats.player_id).all()
        fallback = {pid: (nick, club) for pid, nick, club in rows}

    result = []
    for cid in child_ids:
        entries = excel_by_sa.get(cid)
        if entries:
            # Merge multiple Excel sheets for the same SA (different clubs)
            merged = dict(entries[0])
            merged.setdefault('agents', {})
            merged.setdefault('direct', [])
            merged['_source'] = 'excel'
            for extra in entries[1:]:
                for m in extra.get('direct', []) or []:
                    merged['direct'].append(m)
                for ag_id, ag in (extra.get('agents') or {}).items():
                    if ag_id in merged['agents']:
                        merged['agents'][ag_id]['members'].extend(
                            ag.get('members', []) or [])
                    else:
                        merged['agents'][ag_id] = ag
                if extra.get('club'):
                    merged['club'] = (merged.get('club', '') + ', '
                                      + extra['club']).strip(', ')
            result.append(merged)
        else:
            nick, club = fallback.get(cid, (cid, ''))
            # Skip if this DB-only SA's only activity is in a managed
            # club — keeps the personal / clubs buckets disjoint.
            if club and club in managed_set:
                continue
            result.append({
                'sa_id': cid,
                'sa_nick': nick or cid,
                'club': club or '',
                'agents': {},
                'direct': [],
                'total_pnl': 0, 'total_rake': 0, 'total_hands': 0,
                '_source': 'db_only',
            })
    return result


def get_player_detail(player_id):
    """Returns all club entries + ring game sessions for a given player_id."""
    sheets = _read_sheets()
    if 'Union Member Statistics' not in sheets:
        return {}, [], []
    df = sheets['Union Member Statistics']
    hands_col = df.shape[1] - 1

    # Collect ALL club entries for this player
    club_entries = []
    current_club = ''
    for i in range(6, len(df)):
        row = df.iloc[i]
        if '(ID:' in str(row.iloc[0]):
            current_club = str(row.iloc[0]).split(' (ID:')[0]
        if str(row.iloc[8]) == player_id:
            club_entries.append({
                'club': current_club,
                'role': str(row.iloc[7]),
                'country': str(row.iloc[6]),
                'sa_nick': str(row.iloc[3]),
                'agent_nick': str(row.iloc[5]),
                'pnl_total': _num(row.iloc[37]),
                'rake_total': _num(row.iloc[64]),
                'hands_total': _num(row.iloc[hands_col]),
            })

    # Build member_info from first entry (for basic info)
    member_info = {}
    if club_entries:
        first = club_entries[0]
        member_info = {
            'player_id': player_id,
            'nickname': '',
            'role': first['role'],
            'country': first['country'],
            'club': first['club'],
            'sa_nick': first['sa_nick'],
            'agent_nick': first['agent_nick'],
            'pnl_total': first['pnl_total'],
            'rake_total': first['rake_total'],
            'hands_total': first['hands_total'],
        }
        # Get nickname from first entry
        for i in range(6, len(df)):
            if str(df.iloc[i, 8]) == player_id:
                member_info['nickname'] = str(df.iloc[i, 9])
                break

    # Ring game sessions
    sessions = []
    for table in get_ring_game_detail():
        for p in table['players']:
            if p['player_id'] == player_id:
                sessions.append({
                    'table_name': table['table_name'],
                    'game_type': table['game_type'],
                    'blinds': table['blinds'],
                    'club': table['club'],
                    'date': table.get('date', ''),
                    'club_name': p['club_name'],
                    'buyin': p['buyin'],
                    'cashout': p['cashout'],
                    'hands': p['hands'],
                    'rake': p['rake'],
                    'pnl': p['pnl'],
                })

    return member_info, sessions, club_entries


def get_cumulative_stats(player_ids=None):
    """Returns cumulative stats from all uploads: {player_id: {pnl, rake, hands, nickname, club}}."""
    from app.models import DailyPlayerStats
    from sqlalchemy import func

    query = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id,
        func.sum(DailyPlayerStats.pnl),
        func.sum(DailyPlayerStats.rake),
        func.sum(DailyPlayerStats.hands),
        func.max(DailyPlayerStats.nickname),
        func.max(DailyPlayerStats.club),
        func.sum(DailyPlayerStats.mtt_rake),
    ).group_by(DailyPlayerStats.player_id)

    if player_ids:
        query = query.filter(DailyPlayerStats.player_id.in_(player_ids))

    result = {}
    for pid, pnl, rake, hands, nick, club, mtt in query.all():
        rake_f = float(rake or 0)
        mtt_f = max(0.0, min(float(mtt or 0), max(rake_f, 0.0)))
        result[pid] = {
            'pnl': round(float(pnl or 0), 2),
            'rake': round(rake_f, 2),
            # Game-type split. Pre-feature rows carry mtt_rake = 0, so
            # ring_rake == rake there and every % formula keeps its old value.
            'mtt_rake': round(mtt_f, 2),
            'ring_rake': round(rake_f - mtt_f, 2),
            'hands': int(hands or 0),
            'nickname': nick,
            'club': club,
        }
    return result


def get_cumulative_totals(upload_ids=None, archive_period_id=None,
                           archive_upload_ids=None, archive_buckets=None):
    """Returns cumulative totals across uploads for dashboard.

    Optional filters:
      upload_ids: list of DailyUpload ids → limit to these active uploads
      archive_period_id + archive_upload_ids: legacy single-period archive
      archive_buckets: list of {'period_id', 'upload_ids'} for multi-period
        archive ranges (preferred over the single-period pair when given).
    """
    from app.models import DailyPlayerStats, DailyUpload, ArchivedPlayerStats, ArchivedUpload
    from sqlalchemy import func, and_, or_

    # Normalize: archive_buckets supersedes the legacy single-period pair.
    if archive_buckets:
        use_archive = True
    else:
        use_archive = bool(archive_period_id and archive_upload_ids)
        if use_archive:
            archive_buckets = [{'period_id': archive_period_id,
                                'upload_ids': list(archive_upload_ids)}]

    # Cross-source: split a range that covers both active and archive into
    # two single-source calls and sum. Otherwise the binary use_archive flag
    # would drop one of them. The dashboard's top totals need this so the
    # numbers reconcile with per-card sums when the range crosses cycles.
    if use_archive and upload_ids:
        t_active = get_cumulative_totals(upload_ids=upload_ids)
        t_archive = get_cumulative_totals(archive_buckets=archive_buckets)
        # Merge: sum monetary fields, union date-range edges, union club rows.
        out = dict(t_active)
        out['total_rake'] = round(t_active['total_rake'] + t_archive['total_rake'], 2)
        out['total_pnl'] = round(t_active['total_pnl'] + t_archive['total_pnl'], 2)
        out['ring_rake'] = round(t_active.get('ring_rake', 0) + t_archive.get('ring_rake', 0), 2)
        out['mtt_rake'] = round(t_active.get('mtt_rake', 0) + t_archive.get('mtt_rake', 0), 2)
        out['total_hands'] = t_active['total_hands'] + t_archive['total_hands']
        out['total_players'] = max(t_active['total_players'], t_archive['total_players'])
        out['uploads_count'] = t_active.get('uploads_count', 0) + t_archive.get('uploads_count', 0)
        # Date range: combine both — `period` is a display string here.
        # The dashboard only reads it for the header label so a joined form
        # is sufficient ("DD/MM/YYYY — DD/MM/YYYY" per source, separated).
        out['period'] = (t_active.get('period', '-') + ', ' + t_archive.get('period', '-')).strip(', ')
        # Clubs: merge by club_name, summing rake/pnl/hands and maxing players.
        clubs_map = {c['club_name']: dict(c) for c in t_active.get('clubs', [])}
        for c in t_archive.get('clubs', []):
            nm = c['club_name']
            if nm in clubs_map:
                clubs_map[nm]['pnl'] = round(clubs_map[nm]['pnl'] + c['pnl'], 2)
                clubs_map[nm]['total_fee'] = round(clubs_map[nm]['total_fee'] + c['total_fee'], 2)
                clubs_map[nm]['total_hands'] += c['total_hands']
                clubs_map[nm]['active_players'] = max(clubs_map[nm]['active_players'], c['active_players'])
            else:
                clubs_map[nm] = dict(c)
        out['clubs'] = list(clubs_map.values())
        return out
    if use_archive:
        StatsModel = ArchivedPlayerStats
        # `_archive_filter`-equivalent: one `(period_id == X AND upload_id IN [...])`
        # clause per bucket, OR'd. Without this, a multi-period range silently
        # filters only the first period and matches WRONG rows in it (each
        # archive period has its own 1..N upload_id range).
        _clauses = [and_(ArchivedPlayerStats.period_id == b['period_id'],
                         ArchivedPlayerStats.upload_id.in_(b['upload_ids']))
                    for b in archive_buckets]
        base_filters = [_clauses[0] if len(_clauses) == 1 else or_(*_clauses)]
    else:
        StatsModel = DailyPlayerStats
        base_filters = []
        if upload_ids:
            base_filters.append(DailyPlayerStats.upload_id.in_(upload_ids))

    stats = StatsModel.query.with_entities(
        func.sum(StatsModel.pnl),
        func.sum(StatsModel.rake),
        func.sum(StatsModel.hands),
        func.count(func.distinct(StatsModel.player_id)),
    ).filter(*base_filters).first()

    # Uploads count reflects the filtered view
    if use_archive:
        uploads_count = sum(len(b['upload_ids']) for b in archive_buckets)
    elif upload_ids:
        uploads_count = len(upload_ids)
    else:
        uploads_count = DailyUpload.query.count()

    # Date range
    if use_archive:
        _au_clauses = [and_(ArchivedUpload.period_id == b['period_id'],
                            ArchivedUpload.original_id.in_(b['upload_ids']))
                       for b in archive_buckets]
        dr = ArchivedUpload.query.with_entities(
            func.min(ArchivedUpload.upload_date),
            func.max(ArchivedUpload.upload_date),
        ).filter(_au_clauses[0] if len(_au_clauses) == 1 else or_(*_au_clauses)).first()
    elif upload_ids:
        dr = DailyUpload.query.with_entities(
            func.min(DailyUpload.upload_date),
            func.max(DailyUpload.upload_date),
        ).filter(DailyUpload.id.in_(upload_ids)).first()
    else:
        dr = DailyUpload.query.with_entities(
            func.min(DailyUpload.upload_date),
            func.max(DailyUpload.upload_date),
        ).first()
    first_date = dr[0].strftime('%d/%m/%Y') if dr and dr[0] else '-'
    last_date = dr[1].strftime('%d/%m/%Y') if dr and dr[1] else '-'

    # Per-club totals
    club_stats = StatsModel.query.with_entities(
        StatsModel.club,
        func.sum(StatsModel.pnl),
        func.sum(StatsModel.rake),
        func.sum(StatsModel.hands),
        func.count(func.distinct(StatsModel.player_id)),
    ).filter(*base_filters).group_by(StatsModel.club).all()

    clubs = []
    for club_name, pnl, rake, hands, players in club_stats:
        if club_name:
            clubs.append({
                'club_name': club_name,
                'pnl': round(float(pnl or 0), 2),
                'total_fee': round(float(rake or 0), 2),
                'total_hands': int(hands or 0),
                'active_players': int(players or 0),
            })

    # Rake breakdown from sessions (Ring vs MTT)
    from app.models import PlayerSession
    ring_rake_total = 0
    mtt_rake_total = 0
    try:
        ring_sessions = PlayerSession.query.with_entities(
            func.count(PlayerSession.id)
        ).filter(PlayerSession.game_type != 'MTT').first()
        mtt_sessions = PlayerSession.query.with_entities(
            func.count(PlayerSession.id)
        ).filter(PlayerSession.game_type == 'MTT').first()

        from app.models import TournamentStats
        mtt_rake_data = TournamentStats.query.with_entities(
            func.sum(TournamentStats.fee * TournamentStats.entries)
        ).first()
        mtt_rake_total = round(float(mtt_rake_data[0] or 0), 2)
    except Exception:
        pass

    total_rake = round(float(stats[1] or 0), 2)
    ring_rake_total = round(total_rake - mtt_rake_total, 2)

    return {
        'total_pnl': round(float(stats[0] or 0), 2),
        'total_rake': total_rake,
        'ring_rake': ring_rake_total,
        'mtt_rake': mtt_rake_total,
        'total_hands': int(stats[2] or 0),
        'total_players': int(stats[3] or 0),
        'uploads_count': uploads_count,
        'clubs': clubs,
        'period': f'{first_date} — {last_date}' if first_date != last_date else first_date,
    }


def get_agent_scope(player_id):
    """Resolve the hierarchy SA IDs and managed-club names for an agent.

    Returns (all_sa_ids, managed_club_names, player_only_clubs).
    PLAYER_ONLY clubs are NOT in managed_club_names — they need a
    different predicate (own player_id only, since the SA plays
    through someone else's club rather than managing the roster).

    Build the row-level scope predicate like:
      or_(M.sa_id.in_(all_sa_ids),
          M.agent_id.in_(all_sa_ids),
          M.club.in_(managed_club_names),               # full club
          and_(M.club.in_(player_only_clubs),
               M.player_id == player_id))                # own play only
    Use managed_club_names with notin_() when aggregating the
    'personal' (hier-only-not-club) bucket so it excludes overlap rows.
    """
    from app.models import DailyPlayerStats, ArchivedPlayerStats, SAHierarchy, SARakeConfig

    known_ids = {player_id}
    for M in (DailyPlayerStats, ArchivedPlayerStats):
        if M.query.filter(M.sa_id == player_id).first():
            break
        if M.query.filter(M.agent_id == player_id).first():
            break
    else:
        # player_id isn't literally used as sa_id/agent_id anywhere —
        # fall back to resolving via their own role row.
        own_row = (DailyPlayerStats.query.filter(DailyPlayerStats.player_id == player_id).first()
                   or ArchivedPlayerStats.query.filter(ArchivedPlayerStats.player_id == player_id).first())
        if own_row:
            role_lower = (own_row.role or '').lower()
            if 'super' in role_lower or role_lower in ('sa',):
                if own_row.sa_id and own_row.sa_id != '-':
                    known_ids.add(own_row.sa_id)
            elif 'agent' in role_lower:
                if own_row.agent_id and own_row.agent_id != '-':
                    known_ids.add(own_row.agent_id)
    known_ids.discard(''); known_ids.discard('-')

    # Full depth, not just direct children — a sub-SA can have sub-SAs of
    # its own, and those used to fall out of the parent's roll-up.
    child_sa_ids = []
    for kid in list(known_ids):
        child_sa_ids.extend(get_sa_descendants(kid))
    all_sa_ids = list(set(list(known_ids) + child_sa_ids))

    try:
        from app.routes.admin import MANAGED_CLUB_PLAYER_ONLY as _PO
    except Exception:
        _PO = set()
    is_player_only = player_id in _PO

    rake_cfgs = [c for c in get_managed_clubs_all_cfgs() if c.sa_id == player_id]
    managed_club_names = []
    player_only_clubs = []
    if rake_cfgs:
        clubs_data, _ = get_members_hierarchy()
        cid_to_name = {c['club_id']: c['name'] for c in clubs_data}
        # Resolve managed_club_id → club name. If the id isn't registered in
        # clubs_data (e.g. "Spc o" which has no club_id in the Excel hierarchy),
        # fall back to using the managed_club_id value itself as a literal
        # club name — matches rows where DailyPlayerStats.club == that value.
        for c in rake_cfgs:
            nm = cid_to_name.get(c.managed_club_id) or c.managed_club_id
            if is_player_only:
                player_only_clubs.append(nm)
            else:
                managed_club_names.append(nm)
    return all_sa_ids, managed_club_names, player_only_clubs


def get_players_with_current_scope(scope_ids, M=None, exclude_self=None,
                                    period_id=None, period_ids=None):
    """Return the set of player_ids whose CURRENT sa_id or agent_id is in
    scope_ids. "Current" = the sa_id/agent_id from the player's most recent
    upload row (ignoring Name Entry rows).

    This replaces the per-row sa_id/agent_id check with a player-centric
    "who owns this player now" check, matching ClubGG's behaviour: when a
    player is moved between agents, their full history follows them. Zero
    leakage is preserved — each player's rows still count for exactly ONE
    SA (the current one).

    `exclude_self`: player_ids to drop from the result — typically the
    agent being viewed (their own play is "Member Detail" in ClubGG terms,
    not downline activity).

    `period_id` / `period_ids`: required when M is `ArchivedPlayerStats`.
    Archive rows are partitioned by period (each period has its own
    upload_id range 1..N), so without this filter `max(upload_id)` mixes
    periods and the `(player_id, upload_id)` join can resolve to a row in
    a different period — pulling in stale sa/agent attribution and dropping
    players whose latest in-period row IS in scope. Pass the periods being
    viewed so scope is computed within them only. For a single period use
    `period_id=`; for a multi-period selection use `period_ids=[p1, p2, ...]`.
    "Current" is then the latest row WITHIN the union of those periods —
    i.e., the most recent attribution that's actually visible in the view.
    """
    from app.models import DailyPlayerStats
    from sqlalchemy import func as sqlfunc, and_, or_
    if M is None:
        M = DailyPlayerStats

    has_period = hasattr(M, 'period_id')
    # Normalize period_id / period_ids to a single clause (or None) so the
    # subquery and join apply the same predicate.
    period_clause = None
    if has_period:
        pids = []
        if period_ids:
            pids = list({p for p in period_ids if p is not None})
        elif period_id is not None:
            pids = [period_id]
        if len(pids) == 1:
            period_clause = M.period_id == pids[0]
        elif len(pids) > 1:
            period_clause = M.period_id.in_(pids)

    # Per-player latest upload among rows that actually carry an sa/agent.
    # Rows with sa_id and agent_id both empty/'-' (e.g. master/own-club play
    # in a session where PPPoker drops the SA attribution) must NOT be picked
    # as the player's "current" assignment — that would erase their real,
    # historical SA on a single bad day and orphan all their prior rows in
    # SPC T/SPC C. Truly unassigned players (no real row anywhere) still
    # fall through to the orphan list.
    real_sa = and_(M.sa_id.isnot(None), M.sa_id != '', M.sa_id != '-')
    real_ag = and_(M.agent_id.isnot(None), M.agent_id != '', M.agent_id != '-')
    subq_filters = [and_(M.role != 'Name Entry', M.role.isnot(None), M.role != ''), or_(real_sa, real_ag)]
    if period_clause is not None:
        subq_filters.append(period_clause)
    latest_uid_subq = M.query.with_entities(
        M.player_id,
        sqlfunc.max(M.upload_id).label('max_uid')
    ).filter(*subq_filters
    ).group_by(M.player_id).subquery()

    # The sa_id / agent_id recorded in each player's latest real row.
    join_clauses = [M.player_id == latest_uid_subq.c.player_id,
                    M.upload_id == latest_uid_subq.c.max_uid]
    if period_clause is not None:
        join_clauses.append(period_clause)
    rows = M.query.with_entities(
        M.player_id, M.sa_id, M.agent_id
    ).join(
        latest_uid_subq,
        and_(*join_clauses)
    ).all()

    scope_set = {s for s in scope_ids if s}
    # Manual overrides (PlayerAssignment) are an explicit statement of who owns
    # a player NOW, so they win over the raw latest-row sa/agent here — the one
    # place "current ownership" is decided. This moves an overridden player's
    # membership wholesale to his assigned SA/agent: he counts in the target
    # box and disappears from the box his uploaded sa_id/agent_id named, instead
    # of showing in both.
    _ovr = get_player_overrides()
    current_pids = set()
    for pid, sa, ag in rows:
        ov = _ovr.get(pid)
        if ov and (ov.get('sa_id') or ov.get('agent_id')):
            sa = ov.get('sa_id') or ''
            ag = ov.get('agent_id') or ''
        if (sa and sa in scope_set) or (ag and ag in scope_set):
            current_pids.add(pid)
    if exclude_self:
        if isinstance(exclude_self, str):
            current_pids.discard(exclude_self)
        else:
            for x in exclude_self:
                current_pids.discard(x)
    return current_pids


def _overview_club_names(M, cid_to_name):
    """Resolve the admin OVERVIEW_CLUBS list to the club-name strings used in
    DailyPlayerStats rows. Tolerant of clubs that have no Excel club_id."""
    try:
        from app.routes.admin import OVERVIEW_CLUBS
    except Exception:
        return set()
    names = set()
    for _, cid in OVERVIEW_CLUBS:
        nm = cid_to_name.get(cid)
        if not nm and M.query.filter(M.club == cid).first():
            nm = cid
        if nm:
            names.add(nm)
    return names


def house_club_names(M=None):
    """Club NAMES of the admin-tracked house clubs (`OVERVIEW_CLUBS`).

    A house club owns its rows: no SA/agent override reaches into one (see
    the `other_managed_names` carve-outs in `build_agent_scope_preds`), so
    anything deciding how a house club's rows are LABELLED has to know it is
    looking at one."""
    from app.models import DailyPlayerStats
    if M is None:
        M = DailyPlayerStats
    clubs_data, _ = get_members_hierarchy()
    return _overview_club_names(M, {c['club_id']: c['name'] for c in clubs_data})


def owned_club_names(M=None):
    """Every club NAME that has a card of its own: an SA's managed club
    (`SARakeConfig.managed_club_id`) or a house club (`OVERVIEW_CLUBS`).

    A row in one of these clubs is already counted on that card, so it is
    the set a club ADOPTION must never reach into. The complement — SPC T,
    SPC C and friends — is where an orphan actually lives."""
    from app.models import DailyPlayerStats
    if M is None:
        M = DailyPlayerStats
    clubs_data, _ = get_members_hierarchy()
    cid_to_name = {c['club_id']: c['name'] for c in clubs_data}
    names = set(_overview_club_names(M, cid_to_name))
    for c in get_managed_clubs_all_cfgs():
        names.add(cid_to_name.get(c.managed_club_id) or c.managed_club_id)
    names.discard('')
    return names


def club_owner_sa(club_name, M=None):
    """The sa_id that registered `club_name` as a managed club, or '' if the
    club has no owner (a house club on the overview has a card, not an SA)."""
    from app.models import DailyPlayerStats
    if M is None:
        M = DailyPlayerStats
    clubs_data, _ = get_members_hierarchy()
    cid_to_name = {c['club_id']: c['name'] for c in clubs_data}
    for c in get_managed_clubs_all_cfgs():
        if (cid_to_name.get(c.managed_club_id) or c.managed_club_id) == club_name:
            return c.sa_id or ''
    return ''


def club_adoptions():
    """{club_name: {player_id, ...}} from `PlayerAssignment.assigned_club`.

    An adoption is the club-card twin of an sa/agent override: the player is
    placed by it ALONE, so `build_agent_scope_preds` drops him from every
    agent's raw/current-scope predicate (he is already in `override_any_pids`)
    and the club card below picks his unowned-club rows up."""
    out = {}
    for ov in get_all_player_assignments():
        nm = (getattr(ov, 'assigned_club', '') or '').strip()
        if nm:
            out.setdefault(nm, set()).add(ov.player_id)
    return out


def club_adopted_pids(club_name):
    """player_ids adopted by `club_name`."""
    return club_adoptions().get(club_name, set())


def club_adoption_pred(club_name, M):
    """Predicate for the rows a club adoption adds to `club_name`'s card:
    the adopted players' rows in clubs no OTHER card owns. Returns None when
    the club has adopted nobody."""
    from sqlalchemy import and_, not_
    pids = club_adopted_pids(club_name)
    if not pids:
        return None
    other_owned = owned_club_names(M) - {club_name}
    pred = M.player_id.in_(list(pids))
    if other_owned:
        pred = and_(pred, not_(M.club.in_(list(other_owned))))
    return pred


def get_house_club_claims():
    """All `HouseClubClaim` rows. Cached per-request — the scope builder and
    every club-side view ask for them within one request."""
    from app.models import HouseClubClaim
    return _request_cached('house_club_claims_all',
                           lambda: HouseClubClaim.query.all())


def _house_claims_by_club_name(M):
    """{club_name: {player_id: {'sa_id', 'agent_id'}}}.

    Claims are stored against the club_id (rename-proof); stats rows carry
    the club NAME, so resolve through the hierarchy with the same fallback
    `_overview_club_names` uses — a club with no Excel entry stores its id
    as the literal club name on the rows."""
    claims = get_house_club_claims()
    if not claims:
        return {}
    clubs_data, _ = get_members_hierarchy()
    cid_to_name = {c['club_id']: c['name'] for c in clubs_data}
    out = {}
    for cl in claims:
        nm = cid_to_name.get(cl.club_id)
        if not nm and M.query.filter(M.club == cl.club_id).first():
            nm = cl.club_id
        if not nm:
            continue
        out.setdefault(nm, {})[cl.player_id] = {
            'sa_id': cl.assigned_sa_id or '',
            'agent_id': cl.assigned_agent_id or '',
        }
    return out


def claimed_pids_in_club(club_name, M=None):
    """player_ids whose rows in `club_name` were claimed into an agent box.

    Club-side surfaces (the club card, the club dashboard) MUST drop them:
    the agent box now counts those rows, so leaving them on the club side
    too would count the same rake twice."""
    from app.models import DailyPlayerStats
    if M is None:
        M = DailyPlayerStats
    return set(_house_claims_by_club_name(M).get(club_name, {}))


def house_clubs_claimed_for(player_id, targets=None, M=None):
    """Club names where `player_id`'s OWN rows were claimed into a box held
    by one of `targets` (defaults to the player himself).

    Used by the dashboard's self-row, which otherwise drops every house-club
    row of the box owner."""
    from app.models import DailyPlayerStats
    if M is None:
        M = DailyPlayerStats
    tgt = {t for t in (targets if targets is not None else [player_id]) if t}
    out = set()
    for club_name, pid_map in _house_claims_by_club_name(M).items():
        claim = pid_map.get(player_id)
        if not claim:
            continue
        if (claim['sa_id'] and claim['sa_id'] in tgt) or \
           (claim['agent_id'] and claim['agent_id'] in tgt):
            out.add(club_name)
    return out


def house_club_claim_preds(M, scope_ids):
    """Rows a box has claimed out of a house club, as `or_()`-able predicates.

    This is the ONLY path that moves a house-club row onto an agent card.
    Everywhere else a house club owns its rows outright, because it has its
    own card on the admin overview."""
    from sqlalchemy import and_
    scope = {s for s in (scope_ids or ()) if s and s != '-'}
    if not scope:
        return []
    preds = []
    for club_name, pid_map in _house_claims_by_club_name(M).items():
        pids = [pid for pid, tgt in pid_map.items()
                if (tgt['sa_id'] and tgt['sa_id'] in scope)
                or (tgt['agent_id'] and tgt['agent_id'] in scope)]
        if pids:
            preds.append(and_(M.club == club_name, M.player_id.in_(pids)))
    return preds


def _sa_hierarchy_ids(sa_id, M=None):
    """IDs that mean 'in this SA's hierarchy' for per-row attribution:
    the SA itself, child SAs (SAHierarchy), and regular agents whose own
    rows sit under any of those SAs. Used to carve rows in shared clubs
    (SA's managed_club AND an admin OVERVIEW_CLUBS)."""
    from app.models import DailyPlayerStats
    if M is None:
        M = DailyPlayerStats
    ids = {sa_id}
    for child in get_sa_children(sa_id):
        ids.add(child)
    agent_rows = M.query.with_entities(M.agent_id).filter(
        M.sa_id.in_(list(ids)),
        M.agent_id.isnot(None), M.agent_id != '', M.agent_id != '-',
    ).distinct().all()
    for r in agent_rows:
        if r[0]:
            ids.add(r[0])
    ids.discard(''); ids.discard('-')
    return ids


def _sas_managing_club(club_name, cid_to_name):
    """sa_ids whose SARakeConfig.managed_club_id resolves to `club_name`
    (via Excel club_id or literal match)."""
    out = set()
    for c in get_managed_clubs_all_cfgs():
        nm = cid_to_name.get(c.managed_club_id) or c.managed_club_id
        if nm == club_name:
            out.add(c.sa_id)
    return out


def build_agent_scope_preds(uid, M, time_filters=None, period_ids=None):
    """The canonical "which rows belong to this agent's box" predicate list.

    Returns (scope_preds, ctx):
      scope_preds — list to hand to or_(); EMPTY means nothing is in scope
                    (callers must treat that as zero, not as "no filter").
      ctx         — {'all_ids', 'known_agent_ids', 'managed_club_names',
                     'exclusive', 'shared', 'player_only'} so callers that
                    narrow to one box (one child SA / one managed club) can
                    intersect against the same resolved hierarchy.

    Extracted verbatim from get_agent_totals so every surface that needs the
    box scope — totals, the per-day P&L page — counts exactly the same rows.
    Extend HERE, never in a copy.

    `time_filters` scopes the known-IDs probe to the viewed period;
    `period_ids` does the same for current-assignment resolution (archive).
    """
    from sqlalchemy import or_, and_, not_
    time_filters = list(time_filters or [])

    known_ids = {uid}

    # Known-IDs resolution so hierarchy breadth matches the dashboard even
    # if the agent's own player_id isn't used directly as sa_id/agent_id.
    is_sa = M.query.filter(M.sa_id == uid, *time_filters).first() is not None
    is_ag = M.query.filter(M.agent_id == uid, *time_filters).first() is not None
    if not is_sa and not is_ag:
        own_row = M.query.filter(M.player_id == uid, *time_filters).first()
        if own_row:
            role_lower = (own_row.role or '').lower()
            if 'super' in role_lower or role_lower in ('sa',):
                if own_row.sa_id and own_row.sa_id != '-':
                    known_ids.add(own_row.sa_id)
            elif 'agent' in role_lower:
                if own_row.agent_id and own_row.agent_id != '-':
                    known_ids.add(own_row.agent_id)
    known_ids.discard(''); known_ids.discard('-')

    # Full depth, not just direct children — a sub-SA can have sub-SAs of
    # its own, and those used to fall out of the parent's roll-up.
    child_sa_ids = []
    for kid in list(known_ids):
        child_sa_ids.extend(get_sa_descendants(kid))
    all_ids = list(set(list(known_ids) + child_sa_ids))

    # Managed clubs this agent oversees (resolved via Excel club_id → name).
    # Filter the request-cached global list locally — saves a DB roundtrip.
    rake_cfgs = [c for c in get_managed_clubs_all_cfgs() if c.sa_id == uid]
    managed_club_names = []
    managed_club_names_exclusive = []   # clubs only we manage
    managed_club_names_shared = []      # clubs we manage AND tracked in OVERVIEW_CLUBS
    managed_club_names_player_only = [] # clubs we registered in player-only mode
                                        # (we play there, don't manage roster)
    try:
        from app.routes.admin import MANAGED_CLUB_PLAYER_ONLY as _PLAYER_ONLY
    except Exception:
        _PLAYER_ONLY = set()
    is_player_only = uid in _PLAYER_ONLY
    if rake_cfgs:
        clubs_data, _ = get_members_hierarchy()
        cid_to_name = {c['club_id']: c['name'] for c in clubs_data}
        overview_clubs = _overview_club_names(M, cid_to_name)
        # Fall back to raw managed_club_id as club name when it's not
        # a registered club_id (e.g. "Spc o" with no Excel entry).
        for c in rake_cfgs:
            nm = cid_to_name.get(c.managed_club_id) or c.managed_club_id
            managed_club_names.append(nm)
            if is_player_only:
                # Player-only: only claim rows where player_id == self.
                managed_club_names_player_only.append(nm)
            elif nm in overview_clubs:
                managed_club_names_shared.append(nm)
            else:
                managed_club_names_exclusive.append(nm)

    # Manual overrides from PlayerAssignment (/admin/lost-players) — assign a
    # player explicitly to an SA/agent regardless of their raw Excel values.
    # If the override points into THIS scope, include all the player's rows.
    # Scope targets: our SAs (all_ids) PLUS agent_ids sitting under our SAs
    # (regular agents aren't in all_ids, so without this, overrides attached
    # to them would miss the totals).
    known_agent_ids_rows = M.query.with_entities(M.agent_id).filter(
        M.sa_id.in_(all_ids),
        M.agent_id.isnot(None),
        M.agent_id != '',
        M.agent_id != '-',
    ).distinct().all()
    known_agent_ids = {r[0] for r in known_agent_ids_rows if r[0]}
    override_in_pids = []
    override_any_pids = []   # players carrying ANY explicit manual override
    override_target_set = set(all_ids) | known_agent_ids
    for ov in get_all_player_assignments():
        ov_sa = ov.assigned_sa_id or ''
        ov_ag = ov.assigned_agent_id or ''
        ov_club = (getattr(ov, 'assigned_club', '') or '').strip()
        if not (ov_sa or ov_ag or ov_club):
            continue
        # A club adoption counts as "explicitly placed" just like an sa/agent
        # override: the club card claims the player's unowned-club rows, so no
        # agent box may also claim them through raw hierarchy / current scope.
        override_any_pids.append(ov.player_id)
        if not (ov_sa or ov_ag):
            continue
        if (ov_sa and ov_sa in override_target_set) or (ov_ag and ov_ag in override_target_set):
            override_in_pids.append(ov.player_id)

    # Current-assignment scope: all rows of players whose LATEST row is in
    # this agent's hierarchy. This makes a player's full history follow them
    # when they are re-attached to a new SA (matches ClubGG behaviour).
    # In archive mode, scope must be evaluated WITHIN the viewed period(s) —
    # without a period filter, max(upload_id) mixes periods and pulls in
    # stale attributions, dropping players whose latest in-period row IS in
    # scope but whose globally-max upload_id row sits in another period.
    current_scope_pids = get_players_with_current_scope(
        all_ids, M=M, period_ids=period_ids)

    # Rows that belong to OTHER cards — excluded from this agent's
    # current-scope predicate to prevent double-count. A row is "owned"
    # elsewhere if its club is:
    #   - managed by another SA (SARakeConfig), or
    #   - an admin-tracked club on the overview (OVERVIEW_CLUBS).
    # In both cases it will be counted in that other card; current-scope
    # here must not also claim it.
    other_managed_names = set()
    clubs_data_all, _ = get_members_hierarchy()
    cid_to_name_all = {c['club_id']: c['name'] for c in clubs_data_all}
    for c in get_managed_clubs_all_cfgs():
        if c.sa_id == uid:
            continue
        nm = cid_to_name_all.get(c.managed_club_id) or c.managed_club_id
        other_managed_names.add(nm)
    try:
        from app.routes.admin import OVERVIEW_CLUBS
        for _, cid in OVERVIEW_CLUBS:
            nm = cid_to_name_all.get(cid)
            if not nm and M.query.filter(M.club == cid).first():
                nm = cid
            if nm:
                other_managed_names.add(nm)
    except Exception:
        pass

    # Unified scope predicate: a row is in scope iff ANY of these hold.
    # Note: per-row sa_id/agent_id is NO LONGER the attribution source —
    # current_scope_pids replaces it. Club (managed clubs) and explicit
    # override are orthogonal sources that still apply.
    scope_preds = []
    # PER-DAY attribution for genuinely split players, WITHOUT losing the
    # rows where PPPoker drops the sa/agent entirely (~16% of rake sits in
    # rows with no attribution — those must NOT vanish from the cards).
    #   • A row that carries an explicit sa/agent belongs to THAT agent's box
    #     (per-day): a player who moved mid-cycle shows up in each agent's
    #     card for the days he was actually under them.
    #   • A row with NO attribution is recovered to the player's CURRENT sa
    #     (unchanged from before), so those rows still land in exactly one box.
    # For any player whose rows all sit under a single sa this is identical to
    # the old current-scope behaviour; it only splits players that genuinely
    # have rows under more than one sa. delta=0 is preserved — every row lands
    # in exactly one box (its explicit sa, or the current sa when unattributed).
    _hier_pr = list(set(all_ids) | set(known_agent_ids))
    _no_attr = and_(
        or_(M.sa_id.is_(None), M.sa_id == '', M.sa_id == '-'),
        or_(M.agent_id.is_(None), M.agent_id == '', M.agent_id == '-'),
    )
    _row_ours = or_(
        or_(M.sa_id.in_(_hier_pr), M.agent_id.in_(_hier_pr)),
        and_(M.player_id.in_(list(current_scope_pids)), _no_attr),
    )
    # A manual override is authoritative: a player attached to an SA/agent via
    # PlayerAssignment is placed by that override ALONE (added below through
    # override_in_pids, to whichever box it targets). Exclude every overridden
    # player from the raw-hierarchy / current-scope predicate so he is not ALSO
    # claimed by the box his uploaded sa_id/agent_id happens to name. Without
    # this, relocating an already-attributed player double-counts him (old box
    # via his raw rows + new box via the override). override_in_pids re-adds the
    # ones that belong to THIS box, so each row still lands in exactly one box.
    if override_any_pids:
        _row_ours = and_(_row_ours, not_(M.player_id.in_(override_any_pids)))
    if other_managed_names:
        scope_preds.append(and_(_row_ours, not_(M.club.in_(list(other_managed_names)))))
    else:
        scope_preds.append(_row_ours)
    if managed_club_names_exclusive:
        # Clubs only we manage — claim every row there, EXCEPT rows
        # whose player_id is a PLAYER_ONLY SA that registered the same
        # club (those rows belong to that SA's own card on his dashboard).
        excl_pred = M.club.in_(managed_club_names_exclusive)
        _po_overlap_pids = []
        for _c in get_managed_clubs_all_cfgs():
            if _c.sa_id == uid or _c.sa_id not in _PLAYER_ONLY:
                continue
            _nm = cid_to_name_all.get(_c.managed_club_id) or _c.managed_club_id
            if _nm in managed_club_names_exclusive:
                _po_overlap_pids.append(_c.sa_id)
        if _po_overlap_pids:
            excl_pred = and_(excl_pred, not_(M.player_id.in_(_po_overlap_pids)))
        scope_preds.append(excl_pred)
    if managed_club_names_shared:
        # Clubs we manage that are ALSO tracked as standalone OVERVIEW_CLUBS
        # cards — per-row attribution: only claim rows whose sa/agent is
        # in our hierarchy. The rest belong to the CLUB card.
        _hier_list = list(set(all_ids) | set(known_agent_ids))
        scope_preds.append(and_(
            M.club.in_(managed_club_names_shared),
            or_(M.sa_id.in_(_hier_list), M.agent_id.in_(_hier_list)),
        ))
    if managed_club_names_player_only:
        # Player-only clubs: we don't manage the roster, we just play
        # there. Claim only rows whose player_id is us. Everything else
        # in the club stays with whoever manages it.
        scope_preds.append(and_(
            M.club.in_(managed_club_names_player_only),
            M.player_id == uid,
        ))
    if override_in_pids:
        # Same club carve-out as current_scope: rows whose club is owned by
        # another card (other SAs' managed_clubs OR admin OVERVIEW_CLUBS)
        # belong to THAT card, not here — even when an override attaches
        # the player to us. Without this, e.g. areyoufold's POKER GARDEN
        # rows (Riko's managed club) would count both in Riko's managed-club
        # card AND in niroha's total via the override.
        if other_managed_names:
            scope_preds.append(and_(
                M.player_id.in_(override_in_pids),
                not_(M.club.in_(list(other_managed_names))),
            ))
        else:
            scope_preds.append(M.player_id.in_(override_in_pids))

    # House-club claims (`HouseClubClaim`) — a player whose play in a house
    # club was permanently attached to THIS box. Deliberately its own OR'd
    # predicate: the `other_managed_names` carve-outs above exist so a house
    # club keeps its rows on its own card, and a claim is the one explicit
    # statement that overrules that, for one player in one club. The club
    # side drops the same rows (`claimed_pids_in_club`), so each row still
    # lands in exactly one place.
    scope_preds.extend(
        house_club_claim_preds(M, set(all_ids) | set(known_agent_ids)))

    ctx = {'all_ids': all_ids, 'known_agent_ids': known_agent_ids,
           'managed_club_names': managed_club_names,
           'exclusive': managed_club_names_exclusive,
           'shared': managed_club_names_shared,
           'player_only': managed_club_names_player_only}
    return scope_preds, ctx


def get_agent_totals(player_id, upload_ids=None, archive_period_id=None,
                     archive_upload_ids=None, archive_buckets=None):
    """Unified-scope totals for an agent.

    Each row (in the given period) is counted exactly ONCE if it belongs to
    the agent's scope — defined as:
      sa_id in hierarchy  OR  agent_id in hierarchy  OR  club in managed clubs
    No leakage from external channels and no double-counting of overlap rows.

    Returns dict with total_rake, total_pnl, total_hands, player_count.

    `archive_buckets`: list of {'period_id', 'upload_ids'} for multi-period
    selections. When provided, supersedes the legacy `archive_period_id` /
    `archive_upload_ids` pair (which can only represent a single period and
    silently corrupts multi-period queries). Pass it whenever the caller
    has it (post-`_resolve_date_uploads`); legacy params remain for older
    callers.
    """
    from app.models import DailyPlayerStats, ArchivedPlayerStats, SAHierarchy, SARakeConfig, PlayerAssignment
    from sqlalchemy import func as sqlfunc, or_, and_, not_

    # Prefer archive_buckets when provided (multi-period correct); fall back
    # to single archive_period_id+archive_upload_ids for legacy callers.
    if archive_buckets:
        use_archive = True
    else:
        use_archive = bool(archive_period_id and archive_upload_ids)
        if use_archive:
            archive_buckets = [{'period_id': archive_period_id,
                                'upload_ids': list(archive_upload_ids)}]

    # Cross-source: when the date range covers BOTH the current active cycle
    # AND a previously archived cycle, split the call into two single-source
    # runs and sum the monetary totals. Without this, the binary `use_archive`
    # flag below picks one source and the other half of the range is silently
    # dropped (e.g. selecting 09–13/05 with active=11–13 and archive=09–10
    # would show only the archive rake unless we recurse).
    if use_archive and upload_ids:
        t_active = get_agent_totals(player_id, upload_ids=upload_ids)
        t_archive = get_agent_totals(player_id, archive_buckets=archive_buckets)
        return {
            'total_rake': round(t_active['total_rake'] + t_archive['total_rake'], 2),
            'total_pnl': round(t_active['total_pnl'] + t_archive['total_pnl'], 2),
            'total_hands': t_active['total_hands'] + t_archive['total_hands'],
            # Distinct player_count across sources isn't trivial without
            # exposing the player_id set; max is a reasonable approximation
            # (a player active in both sources counts once; non-overlapping
            # players from one source still inflate the larger). Refine if
            # the dashboard ever displays a precise per-source split.
            'player_count': max(t_active['player_count'], t_archive['player_count']),
        }
    M = ArchivedPlayerStats if use_archive else DailyPlayerStats
    time_filters = []
    if use_archive:
        from sqlalchemy import and_ as _and, or_ as _or
        _clauses = [_and(M.period_id == b['period_id'],
                         M.upload_id.in_(b['upload_ids']))
                    for b in archive_buckets]
        time_filters = [_clauses[0] if len(_clauses) == 1 else _or(*_clauses)]
    elif upload_ids:
        time_filters = [M.upload_id.in_(upload_ids)]

    scope_preds, _scope_ctx = build_agent_scope_preds(
        player_id, M, time_filters=time_filters,
        period_ids=([b['period_id'] for b in archive_buckets]
                    if use_archive else None))
    # If nothing in scope, fall back to an always-false predicate so the
    # query returns zero (instead of SQL error on empty or_()).
    if not scope_preds:
        scope_filters = [sqlfunc.coalesce(M.id, 0) < 0] + time_filters
    else:
        # Include the agent's own personal play in their totals so the
        # admin-overview cards reconcile with the top-box (no delta).
        scope_filters = [or_(*scope_preds), and_(M.role != 'Name Entry', M.role.isnot(None), M.role != '')] + time_filters

    stats = M.query.with_entities(
        sqlfunc.count(sqlfunc.distinct(M.player_id)),
        sqlfunc.sum(M.rake),
        sqlfunc.sum(M.pnl),
        sqlfunc.sum(M.hands),
    ).filter(*scope_filters).first()
    player_count = stats[0] or 0
    total_rake = round(float(stats[1] or 0), 2)
    total_pnl = round(float(stats[2] or 0), 2)
    total_hands = int(stats[3] or 0)

    # Transfer adjustments — only applied for the unfiltered (all-time) view,
    # since transfers are not dated per upload.
    if not use_archive and not upload_ids and scope_preds:
        pids = [r[0] for r in M.query.with_entities(
            sqlfunc.distinct(M.player_id)
        ).filter(or_(*scope_preds)).all()]
        # Also count transfers whose counterparty is one of THIS card's own
        # identity ids (the manager's SA/agent ids), not just its players.
        # A manager who personally receives/pays a settlement has no play row
        # of their own, so without this the adjustment would land in no card
        # at all — the card wouldn't move and it would break reconciliation
        # with the top box. Ids are deduped, so an id that is also a player
        # here is still counted once.
        pids = list(set(pids)
                    | set(_scope_ctx.get('all_ids') or [])
                    | set(_scope_ctx.get('known_agent_ids') or []))
        if pids:
            xfer = get_transfer_adjustments(pids)
            total_pnl = round(total_pnl + sum(xfer.values()), 2)
            # Air-box gifts credit the receiving player's PnL (same mechanism,
            # a NEW table). Flows to wherever that player is counted.
            gifts = get_airbox_gift_adjustments(pids)
            total_pnl = round(total_pnl + sum(gifts.values()), 2)

    # Air-box manager charge — this manager's custom share of current-expenses
    # pays their box DOWN TOWARD ZERO (reduce magnitude) as a real adjustment,
    # so every view of their box reflects it. Keyed by the manager's own id,
    # current-cycle only (charges are not dated per upload).
    if not use_archive and not upload_ids:
        _ab = get_airbox_manager_charge(player_id)
        if _ab:
            _box = total_pnl + total_rake
            total_pnl = round(total_pnl + (_ab if _box < 0 else -_ab), 2)

    return {
        'total_rake': total_rake, 'total_pnl': total_pnl,
        'total_hands': total_hands, 'player_count': player_count,
    }


def get_agent_scope_predicate(sa_id, M=None):
    """Return a SQLAlchemy OR-predicate expressing which DailyPlayerStats
    rows fall into `sa_id`'s scope.

    Same logic as get_agent_totals (current-scope ∪ managed-clubs ∪
    override) with identical carve-outs for other cards' managed clubs.
    Returns None if the scope is empty (so callers can short-circuit).

    Useful anywhere we need "only this agent's share of a player's rows":
    the player-detail page, per-scope exports, etc.
    """
    from app.models import (DailyPlayerStats, SAHierarchy, SARakeConfig,
                             PlayerAssignment)
    from sqlalchemy import or_, and_, not_
    if M is None:
        M = DailyPlayerStats

    uid = sa_id
    known_ids = {uid}

    is_sa = M.query.filter(M.sa_id == uid).first() is not None
    is_ag = M.query.filter(M.agent_id == uid).first() is not None
    if not is_sa and not is_ag:
        own_row = M.query.filter(M.player_id == uid).first()
        if own_row:
            role_lower = (own_row.role or '').lower()
            if 'super' in role_lower or role_lower in ('sa',):
                if own_row.sa_id and own_row.sa_id != '-':
                    known_ids.add(own_row.sa_id)
            elif 'agent' in role_lower:
                if own_row.agent_id and own_row.agent_id != '-':
                    known_ids.add(own_row.agent_id)
    known_ids.discard(''); known_ids.discard('-')

    # Full depth, not just direct children — a sub-SA can have sub-SAs of
    # its own, and those used to fall out of the parent's roll-up.
    child_sa_ids = []
    for kid in list(known_ids):
        child_sa_ids.extend(get_sa_descendants(kid))
    all_ids = list(set(list(known_ids) + child_sa_ids))

    rake_cfgs = [c for c in get_managed_clubs_all_cfgs() if c.sa_id == uid]
    managed_club_names = []
    managed_club_names_exclusive = []
    managed_club_names_shared = []
    if rake_cfgs:
        clubs_data, _ = get_members_hierarchy()
        cid_to_name = {c['club_id']: c['name'] for c in clubs_data}
        overview_clubs = _overview_club_names(M, cid_to_name)
        for c in rake_cfgs:
            nm = cid_to_name.get(c.managed_club_id) or c.managed_club_id
            managed_club_names.append(nm)
            if nm in overview_clubs:
                managed_club_names_shared.append(nm)
            else:
                managed_club_names_exclusive.append(nm)

    known_agent_ids_rows = M.query.with_entities(M.agent_id).filter(
        M.sa_id.in_(all_ids),
        M.agent_id.isnot(None), M.agent_id != '', M.agent_id != '-',
    ).distinct().all()
    known_agent_ids = {r[0] for r in known_agent_ids_rows if r[0]}
    override_target_set = set(all_ids) | known_agent_ids
    override_in_pids = []
    override_any_pids = []   # players carrying ANY explicit manual override
    for ov in get_all_player_assignments():
        ov_sa = ov.assigned_sa_id or ''
        ov_ag = ov.assigned_agent_id or ''
        if not (ov_sa or ov_ag):
            continue
        override_any_pids.append(ov.player_id)
        if (ov_sa and ov_sa in override_target_set) or (ov_ag and ov_ag in override_target_set):
            override_in_pids.append(ov.player_id)

    current_scope_pids = get_players_with_current_scope(all_ids, M=M)

    other_managed_names = set()
    clubs_data_all, _ = get_members_hierarchy()
    cid_to_name_all = {c['club_id']: c['name'] for c in clubs_data_all}
    for c in get_managed_clubs_all_cfgs():
        if c.sa_id == uid:
            continue
        nm = cid_to_name_all.get(c.managed_club_id) or c.managed_club_id
        other_managed_names.add(nm)
    try:
        from app.routes.admin import OVERVIEW_CLUBS
        for _, cid in OVERVIEW_CLUBS:
            nm = cid_to_name_all.get(cid)
            if not nm and M.query.filter(M.club == cid).first():
                nm = cid
            if nm:
                other_managed_names.add(nm)
    except Exception:
        pass

    scope_preds = []
    # PER-DAY attribution for genuinely split players, WITHOUT losing the
    # rows where PPPoker drops the sa/agent entirely (~16% of rake sits in
    # rows with no attribution — those must NOT vanish from the cards).
    #   • A row that carries an explicit sa/agent belongs to THAT agent's box
    #     (per-day): a player who moved mid-cycle shows up in each agent's
    #     card for the days he was actually under them.
    #   • A row with NO attribution is recovered to the player's CURRENT sa
    #     (unchanged from before), so those rows still land in exactly one box.
    # For any player whose rows all sit under a single sa this is identical to
    # the old current-scope behaviour; it only splits players that genuinely
    # have rows under more than one sa. delta=0 is preserved — every row lands
    # in exactly one box (its explicit sa, or the current sa when unattributed).
    _hier_pr = list(set(all_ids) | set(known_agent_ids))
    _no_attr = and_(
        or_(M.sa_id.is_(None), M.sa_id == '', M.sa_id == '-'),
        or_(M.agent_id.is_(None), M.agent_id == '', M.agent_id == '-'),
    )
    _row_ours = or_(
        or_(M.sa_id.in_(_hier_pr), M.agent_id.in_(_hier_pr)),
        and_(M.player_id.in_(list(current_scope_pids)), _no_attr),
    )
    # A manual override is authoritative: a player attached to an SA/agent via
    # PlayerAssignment is placed by that override ALONE (added below through
    # override_in_pids, to whichever box it targets). Exclude every overridden
    # player from the raw-hierarchy / current-scope predicate so he is not ALSO
    # claimed by the box his uploaded sa_id/agent_id happens to name. Without
    # this, relocating an already-attributed player double-counts him (old box
    # via his raw rows + new box via the override). override_in_pids re-adds the
    # ones that belong to THIS box, so each row still lands in exactly one box.
    if override_any_pids:
        _row_ours = and_(_row_ours, not_(M.player_id.in_(override_any_pids)))
    if other_managed_names:
        scope_preds.append(and_(_row_ours, not_(M.club.in_(list(other_managed_names)))))
    else:
        scope_preds.append(_row_ours)
    if managed_club_names_exclusive:
        scope_preds.append(M.club.in_(managed_club_names_exclusive))
    if managed_club_names_shared:
        _hier_list = list(set(all_ids) | set(known_agent_ids))
        scope_preds.append(and_(
            M.club.in_(managed_club_names_shared),
            or_(M.sa_id.in_(_hier_list), M.agent_id.in_(_hier_list)),
        ))
    if override_in_pids:
        if other_managed_names:
            scope_preds.append(and_(
                M.player_id.in_(override_in_pids),
                not_(M.club.in_(list(other_managed_names))),
            ))
        else:
            scope_preds.append(M.player_id.in_(override_in_pids))

    if not scope_preds:
        return None
    return or_(*scope_preds)


def build_club_scope_pred(club_name, M):
    """The canonical "which rows belong to this CLUB's card" predicate.

    The twin of `build_agent_scope_preds`. Extend HERE, never in a copy —
    the health page's reconciliation scan reads it too, so the page and the
    card can never disagree about which rows the club owns.

      • rows in the club, MINUS
          - rows whose sa/agent sits in a managing SA's hierarchy (that SA's
            card takes them on a shared club),
          - players claimed out of the club into an agent box
            (`HouseClubClaim`),
      • PLUS players adopted by the club (`PlayerAssignment.assigned_club`),
        for their rows in clubs no card owns.
    """
    from sqlalchemy import and_, or_
    clubs_data, _ = get_members_hierarchy()
    cid_to_name_all = {c['club_id']: c['name'] for c in clubs_data}
    hier_exclude = set()
    for sa_id in _sas_managing_club(club_name, cid_to_name_all):
        hier_exclude |= _sa_hierarchy_ids(sa_id, M=M)
    carve = []
    if hier_exclude:
        _h = list(hier_exclude)
        carve = [~M.sa_id.in_(_h), ~M.agent_id.in_(_h)]
    _claimed = claimed_pids_in_club(club_name, M=M)
    if _claimed:
        carve.append(~M.player_id.in_(list(_claimed)))

    pred = and_(M.club == club_name, *carve) if carve else (M.club == club_name)
    _adopt = club_adoption_pred(club_name, M)
    if _adopt is not None:
        pred = or_(pred, _adopt)
    return pred


def get_club_totals(club_id, upload_ids=None, archive_period_id=None,
                    archive_upload_ids=None, archive_buckets=None):
    """Calculate total rake/pnl/hands/players for a club — filtered by
    DailyPlayerStats.club == <club_name> (not by sa_id/agent_id like agents).

    Returns dict with:
      total_rake   — gross rake generated in the club
      net_rake     — rake kept by us after RakeConfig percent (falls back to 0 if no config)
      rake_pct     — the configured keep-percent (0 if no RakeConfig exists)
      total_pnl    — cumulative P&L of club players
      total_hands  — total hands
      player_count — distinct players with activity
      club_name    — resolved club name (empty string if club_id not found)

    Optional filters identical in shape to get_agent_totals(). When the date
    range spans multiple archive periods, pass `archive_buckets` so each
    period gets its own `period_id == X AND upload_id IN [...]` clause —
    the legacy single-period pair silently produces wrong sums across cycles."""
    from app.models import DailyPlayerStats, ArchivedPlayerStats, RakeConfig
    from sqlalchemy import func as sqlfunc, and_, or_

    if archive_buckets:
        use_archive = True
    else:
        use_archive = bool(archive_period_id and archive_upload_ids)
        if use_archive:
            archive_buckets = [{'period_id': archive_period_id,
                                'upload_ids': list(archive_upload_ids)}]

    # Cross-source: range covers both active and archive. Split, recurse, sum.
    if use_archive and upload_ids:
        t_active = get_club_totals(club_id, upload_ids=upload_ids)
        t_archive = get_club_totals(club_id, archive_buckets=archive_buckets)
        if not t_active.get('club_name') and not t_archive.get('club_name'):
            return t_active  # both empty → return one
        out = dict(t_active if t_active.get('club_name') else t_archive)
        out['total_rake'] = round(t_active['total_rake'] + t_archive['total_rake'], 2)
        out['total_pnl'] = round(t_active['total_pnl'] + t_archive['total_pnl'], 2)
        out['total_hands'] = t_active['total_hands'] + t_archive['total_hands']
        out['player_count'] = max(t_active['player_count'], t_archive['player_count'])
        # net_rake recomputed from combined gross rake
        out['net_rake'] = round(out['total_rake'] * out.get('rake_pct', 0) / 100, 2)
        return out
    StatsModel = ArchivedPlayerStats if use_archive else DailyPlayerStats
    if use_archive:
        _clauses = [and_(StatsModel.period_id == b['period_id'],
                         StatsModel.upload_id.in_(b['upload_ids']))
                    for b in archive_buckets]
        scope_filters = [_clauses[0] if len(_clauses) == 1 else or_(*_clauses)]
    else:
        scope_filters = []
        if upload_ids:
            scope_filters.append(DailyPlayerStats.upload_id.in_(upload_ids))

    # Resolve club name from the hierarchy (same source used elsewhere).
    # Fallback: if the argument doesn't match any club_id, treat it as a
    # direct club name — supports tracking clubs that aren't registered in
    # the Excel hierarchy (e.g. 4PlaySPC).
    clubs_data, _ = get_members_hierarchy()
    club_name = ''
    for c in clubs_data:
        if c['club_id'] == club_id:
            club_name = c['name']
            break
    if not club_name and StatsModel.query.filter(StatsModel.club == club_id).first():
        club_name = club_id

    if not club_name:
        return {'total_rake': 0.0, 'net_rake': 0.0, 'rake_pct': 0,
                'mtt_rake': 0.0, 'rake_mtt_pct': None, 'ring_rake': 0.0,
                'total_pnl': 0.0, 'total_hands': 0, 'player_count': 0,
                'club_name': ''}

    _club_pred = build_club_scope_pred(club_name, StatsModel)

    stats = StatsModel.query.with_entities(
        sqlfunc.count(sqlfunc.distinct(StatsModel.player_id)),
        sqlfunc.sum(StatsModel.rake),
        sqlfunc.sum(StatsModel.pnl),
        sqlfunc.sum(StatsModel.hands),
        # Tournament rake, for a club carrying its own tournament rate.
        sqlfunc.sum(StatsModel.mtt_rake),
    ).filter(_club_pred,
             and_(StatsModel.role != 'Name Entry', StatsModel.role.isnot(None), StatsModel.role != ''),
             *scope_filters).first()

    player_count = stats[0] or 0
    total_rake = round(float(stats[1] or 0), 2)
    total_pnl = round(float(stats[2] or 0), 2)
    total_hands = int(stats[3] or 0)

    # Air-box charge — a club can be an air-box participant too. Its custom
    # share pays its box TOWARD ZERO (real adjustment), current-cycle only.
    if not use_archive and not upload_ids:
        _ab = get_airbox_manager_charge(club_id)
        if _ab:
            _box = total_pnl + total_rake
            total_pnl = round(total_pnl + (_ab if _box < 0 else -_ab), 2)

    # Net rake = club's configured keep-percent. No config → 0% kept (neutral).
    club_rc = RakeConfig.query.filter_by(entity_type='club', entity_id=club_id).first()
    rake_pct = club_rc.rake_percent if club_rc else 0
    # A club may carry a separate tournament rate; NULL = one rate on all,
    # which is what every club did before this was configurable.
    rake_mtt_pct = getattr(club_rc, 'mtt_rake_percent', None)
    total_mtt = round(min(float(stats[4] or 0), max(total_rake, 0.0)), 2)
    net_rake = club_rake_amount(total_rake, total_mtt, rake_pct, rake_mtt_pct)

    return {
        'total_rake': total_rake, 'net_rake': net_rake, 'rake_pct': rake_pct,
        'mtt_rake': total_mtt, 'rake_mtt_pct': rake_mtt_pct,
        'ring_rake': round(total_rake - total_mtt, 2),
        'total_pnl': total_pnl, 'total_hands': total_hands,
        'player_count': player_count, 'club_name': club_name,
    }


def club_rake_amount(rake, mtt, pct, mtt_pct):
    """Club rake x the owner's percentage, honouring a tournament rate.

    Same arithmetic as `_agent_rake_amount` in app/routes/main.py -- kept as
    its own copy because routes.main imports THIS module, so importing back
    would be circular. mtt_pct None = one rate on everything (the behaviour
    every club had before a tournament % could be set).
    """
    rake = float(rake or 0)
    if mtt_pct is None:
        return round(rake * float(pct or 0) / 100.0, 2)
    m = max(0.0, min(float(mtt or 0), max(rake, 0.0)))
    return round((rake - m) * float(pct or 0) / 100.0
                 + m * float(mtt_pct) / 100.0, 2)


def get_player_overrides(player_ids=None):
    """Return a dict {player_id: {'sa_id': str, 'agent_id': str}} for manual
    assignments stored in PlayerAssignment. Empty strings in the returned
    dict mean "no override for that field" — only non-empty fields should
    replace the source value."""
    # Per-request cache only the no-args case (the dashboards' usage). When
    # a specific player_ids subset is passed, skip the cache so we don't
    # accidentally serve a partial dict to a later caller asking for "all".
    if player_ids is None:
        return _request_cached('player_overrides_all', _get_player_overrides_uncached)
    return _get_player_overrides_uncached(player_ids)


def _get_player_overrides_uncached(player_ids=None):
    from app.models import PlayerAssignment
    query = PlayerAssignment.query
    if player_ids:
        query = query.filter(PlayerAssignment.player_id.in_(list(player_ids)))
    out = {}
    for row in query.all():
        out[row.player_id] = {
            'sa_id': row.assigned_sa_id or '',
            'agent_id': row.assigned_agent_id or '',
        }
    return out


def apply_player_overrides(rows, sa_key='sa_id', agent_key='agent_id',
                           pid_key='player_id', overrides=None):
    """Mutate `rows` in-place so each row's sa_id/agent_id reflects any
    admin override stored in PlayerAssignment.

    Works on a list of dicts (mutated) or a list of tuples (returned as a
    new list of dicts — callers using tuples should switch).

    Also sets `row['overridden'] = True` when the row was touched, so
    templates can render a badge.

    Pass `overrides=` to share one lookup across many calls within one
    request; otherwise it's fetched once per call."""
    if overrides is None:
        pids = [r.get(pid_key) if isinstance(r, dict) else r[0] for r in rows]
        overrides = get_player_overrides(pids)
    if not overrides:
        return rows
    for r in rows:
        if not isinstance(r, dict):
            continue
        pid = r.get(pid_key)
        ov = overrides.get(pid)
        if not ov:
            continue
        touched = False
        if ov.get('sa_id'):
            r[sa_key] = ov['sa_id']
            touched = True
        if ov.get('agent_id'):
            r[agent_key] = ov['agent_id']
            touched = True
        if touched:
            r['overridden'] = True
    return rows


def augment_child_sas_with_overrides(child_sas, M=None, period_ids=None):
    """Add players whose CURRENT ownership (honoring manual PlayerAssignment
    overrides) is a child SA, but whose raw sa_id/agent_id point elsewhere so
    the raw `sa_id == child` queries never find them.

    Background: a regular agent (or player) relocated under a child SA via a
    manual override shows correctly on that child SA's OWN dashboard — both the
    agent dashboard and /admin/agent-view/<child> resolve membership through
    `build_agent_scope_preds` / `get_players_with_current_scope`, which apply
    overrides. But when the SAME child SA is rendered as a nested card under
    its PARENT (the agent-view child_sas section), membership is built purely
    from raw `sa_id`/`agent_id`, so an overridden-in player is missing there.
    The main dashboard's child_sas path already handles this via current-scope;
    this helper brings agent-view's nested cards to parity.

    Mutates `child_sas` in place. Each missing player is placed under its
    override's agent card (created if absent) when the override names an agent,
    otherwise in the child SA's direct list. Card/box totals are NOT touched —
    the caller recomputes them from the (now complete) member lists afterwards.
    """
    from app.models import DailyPlayerStats
    from sqlalchemy import func as sqlfunc
    if M is None:
        M = DailyPlayerStats
    overrides = get_player_overrides()
    for cs in child_sas:
        cs_sa = cs.get('sa_id')
        if not cs_sa:
            continue
        # Current-ownership scope for this child SA and everything under it,
        # honoring overrides (same breadth the child's own dashboard uses).
        scope_ids = [cs_sa] + get_sa_descendants(cs_sa)
        current_pids = get_players_with_current_scope(
            scope_ids, M=M, period_ids=period_ids)
        shown = {m['player_id'] for m in cs.get('direct', [])}
        for ag in cs.get('agents', {}).values():
            for m in ag.get('members', []):
                shown.add(m['player_id'])
        scope_set = set(scope_ids)
        # Only add players RELOCATED into this scope by an explicit override.
        # A player naturally in scope (raw sa_id) is already handled by the
        # caller's raw queries; restricting to overrides keeps this change
        # from altering any other SA's existing rendering.
        missing = set()
        for pid in current_pids - shown - {cs_sa}:
            ov = overrides.get(pid)
            if ov and ((ov.get('sa_id') in scope_set) or
                       (ov.get('agent_id') in scope_set)):
                missing.add(pid)
        if not missing:
            continue
        cumul = get_cumulative_stats(list(missing))
        nick_ids = list(missing) + [cs_sa]
        for pid in missing:
            ov = overrides.get(pid) or {}
            if ov.get('agent_id'):
                nick_ids.append(ov['agent_id'])
        nicks = dict(M.query.with_entities(
            M.player_id, sqlfunc.max(M.nickname)
        ).filter(M.player_id.in_(nick_ids)).group_by(M.player_id).all())
        for pid in missing:
            c = cumul.get(pid) or {}
            row = {
                'player_id': pid,
                'nickname': nicks.get(pid) or c.get('nickname') or pid,
                'role': 'Player',
                'pnl': round(float(c.get('pnl', 0) or 0), 2),
                'rake': round(float(c.get('rake', 0) or 0), 2),
                'hands': int(c.get('hands', 0) or 0),
            }
            ov = overrides.get(pid) or {}
            ov_ag = ov.get('agent_id') or ''
            if ov_ag and ov_ag not in ('', '-') and ov_ag != cs_sa:
                agents = cs.setdefault('agents', {})
                card = agents.get(ov_ag)
                if card is None:
                    card = {'id': ov_ag, 'nick': nicks.get(ov_ag, ov_ag),
                            'members': [], 'total_pnl': 0,
                            'total_rake': 0, 'total_hands': 0}
                    agents[ov_ag] = card
                card['members'].append(row)
            else:
                cs.setdefault('direct', []).append(row)
    return child_sas


def get_transfer_adjustments(player_ids):
    """Returns dict of player_id → adjustment amount for PnL.
    A transfer moves balance from sender to receiver: sender (from) sent money
    → PnL goes down (−out); receiver (to) got money → PnL goes up (+inc)."""
    from app.models import MoneyTransfer, db
    from sqlalchemy import func
    if not player_ids:
        return {}
    pids = list(player_ids)
    t_out = dict(db.session.query(
        MoneyTransfer.from_player_id, func.sum(MoneyTransfer.amount)
    ).filter(MoneyTransfer.from_player_id.in_(pids)
    ).group_by(MoneyTransfer.from_player_id).all())
    t_in = dict(db.session.query(
        MoneyTransfer.to_player_id, func.sum(MoneyTransfer.amount)
    ).filter(MoneyTransfer.to_player_id.in_(pids)
    ).group_by(MoneyTransfer.to_player_id).all())
    adjustments = {}
    for pid in set(list(t_out.keys()) + list(t_in.keys())):
        inc = float(t_in.get(pid, 0))
        out = float(t_out.get(pid, 0))
        adj = round(inc - out, 2)
        if adj != 0:
            adjustments[pid] = adj
    return adjustments


def apply_transfer_adjustment(pnl, player_id, adjustments):
    """Apply transfer adjustment to a raw PnL value."""
    return round(pnl + adjustments.get(player_id, 0), 2)


def get_airbox_manager_charge(manager_player_id):
    """Total air-box current-expense a manager has been charged (sum of their
    AirBoxCharge rows). The caller applies it TOWARD ZERO on the box."""
    from app.models import AirBoxCharge, db
    from sqlalchemy import func
    if not manager_player_id:
        return 0.0
    v = db.session.query(func.sum(AirBoxCharge.amount)).filter(
        AirBoxCharge.manager_player_id == str(manager_player_id)).scalar()
    return round(float(v or 0), 2)


def get_airbox_gift_adjustments(player_ids):
    """Returns dict player_id → total air-box gifts received (PnL credit)."""
    from app.models import AirBoxGift, db
    from sqlalchemy import func
    if not player_ids:
        return {}
    rows = db.session.query(
        AirBoxGift.player_id, func.sum(AirBoxGift.amount)
    ).filter(AirBoxGift.player_id.in_(list(player_ids))
    ).group_by(AirBoxGift.player_id).all()
    return {pid: round(float(v or 0), 2) for pid, v in rows if v}


def get_airbox_pool_balance():
    """Running air-box balance = sum of all charges − sum of all gifts."""
    from app.models import AirBoxCharge, AirBoxGift, db
    from sqlalchemy import func
    charged = db.session.query(func.sum(AirBoxCharge.amount)).scalar() or 0
    gifted = db.session.query(func.sum(AirBoxGift.amount)).scalar() or 0
    return round(float(charged) - float(gifted), 2)


def get_player_crosses(player_ids):
    """Returns {player_id: [(from_club, to_club, amount), ...]} for cross
    balances (הצלבות) — see PlayerCross. Keeps the per-club dimension: a cross
    shifts `amount` from the winning club (from_club) to the losing club
    (to_club). Read by the dashboard's per-club aggregations; never touches the
    global wallet balance."""
    from app.models import PlayerCross
    if not player_ids:
        return {}
    out = {}
    for c in PlayerCross.query.filter(
            PlayerCross.player_id.in_(list(player_ids))).all():
        out.setdefault(c.player_id, []).append(
            (c.from_club, c.to_club, round(float(c.amount or 0), 2)))
    return out


def cross_delta_for_clubs(cross_list, club_set):
    """Net cross adjustment for a player given the clubs present in a view:
    +amount when the to_club (−side) is in view, −amount when the from_club
    (+side) is in view. `club_set` may be a single club name or a set."""
    if isinstance(club_set, str):
        club_set = {club_set}
    d = 0.0
    for from_club, to_club, amount in (cross_list or []):
        if to_club in club_set:
            d += amount
        if from_club in club_set:
            d -= amount
    return round(d, 2)


def get_player_club_pnl(player_id):
    """Cumulative P&L for ONE player broken down by club (all uploads):
    [{'club': ..., 'pnl': ...}, ...] sorted high→low. Powers the admin
    balance UI — both the auto-detect (highest + club vs lowest − club) and the
    manual club pickers. Excludes Name Entry / empty-role rows."""
    from app.models import DailyPlayerStats
    from sqlalchemy import func, and_
    rows = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.club,
        func.sum(DailyPlayerStats.pnl),
    ).filter(
        DailyPlayerStats.player_id == player_id,
        DailyPlayerStats.club.isnot(None),
        DailyPlayerStats.club != '',
        and_(DailyPlayerStats.role != 'Name Entry',
             DailyPlayerStats.role.isnot(None),
             DailyPlayerStats.role != ''),
    ).group_by(DailyPlayerStats.club).all()
    result = [{'club': club, 'pnl': round(float(pnl or 0), 2)}
              for club, pnl in rows]
    result.sort(key=lambda r: r['pnl'], reverse=True)
    return result


def get_player_balance(player_id):
    """Returns current balance: cumulative P&L − money sent + money received.
    A transfer moves balance from sender (from) to receiver (to): the sender's
    balance goes down by the amount, the receiver's goes up."""
    from app.models import MoneyTransfer
    from sqlalchemy import func

    # Cumulative P&L from all uploads
    stats = get_cumulative_stats([player_id])
    pnl = stats.get(player_id, {}).get('pnl', 0)

    # Transfers
    incoming = MoneyTransfer.query.with_entities(
        func.coalesce(func.sum(MoneyTransfer.amount), 0)
    ).filter_by(to_player_id=player_id).scalar()

    outgoing = MoneyTransfer.query.with_entities(
        func.coalesce(func.sum(MoneyTransfer.amount), 0)
    ).filter_by(from_player_id=player_id).scalar()

    return round(pnl + float(incoming) - float(outgoing), 2)


def get_all_balances(player_ids=None):
    """Returns dict of player_id → balance for all or specific players."""
    from app.models import MoneyTransfer
    from sqlalchemy import func

    # Cumulative P&Ls from all uploads
    pnl_map = {pid: s['pnl'] for pid, s in get_cumulative_stats(player_ids).items()}

    # Get all transfer sums
    transfers_in = dict(MoneyTransfer.query.with_entities(
        MoneyTransfer.to_player_id, func.sum(MoneyTransfer.amount)
    ).group_by(MoneyTransfer.to_player_id).all())

    transfers_out = dict(MoneyTransfer.query.with_entities(
        MoneyTransfer.from_player_id, func.sum(MoneyTransfer.amount)
    ).group_by(MoneyTransfer.from_player_id).all())

    all_ids = set(pnl_map.keys()) | set(transfers_in.keys()) | set(transfers_out.keys())
    if player_ids:
        all_ids &= set(player_ids)

    balances = {}
    for pid in all_ids:
        pnl = pnl_map.get(pid, 0)
        inc = float(transfers_in.get(pid, 0))
        out = float(transfers_out.get(pid, 0))
        balances[pid] = round(pnl + inc - out, 2)

    return balances


def get_all_players_db():
    """All distinct players from the DB (DailyPlayerStats), not just the current
    Excel 'Union Member Statistics' sheet. Used by the transfer forms so money
    can be moved to/from anyone with history or a balance — including players
    absent from the latest upload (the Excel-vs-DB gap)."""
    from app.models import DailyPlayerStats
    from sqlalchemy import func
    rows = DailyPlayerStats.query.with_entities(
        DailyPlayerStats.player_id,
        func.max(DailyPlayerStats.nickname),
        func.max(DailyPlayerStats.club),
    ).filter(
        DailyPlayerStats.player_id.isnot(None),
        DailyPlayerStats.player_id != '',
        DailyPlayerStats.player_id != '-',
    ).group_by(DailyPlayerStats.player_id).all()
    return [{'player_id': pid, 'nickname': (nk or pid), 'club': (cl or '')}
            for pid, nk, cl in rows]


def resolve_transfer(payer_pid, payer_name, recv_pid, recv_name, amount):
    """Validate a transfer and return how to store it, from the user's
    payer (משלם) / receiver (מקבל) choice.

    One smart rule that never lets anyone end up in minus:
      • payer in PLUS  → gives money away: payer's balance drops, receiver's
        rises. Max = payer's balance.
      • payer in MINUS → settles his debt against a creditor: payer's debt
        shrinks toward 0, the creditor's credit shrinks. Receiver must be in
        plus. Max = min(|payer debt|, receiver credit).

    The payer is ALWAYS stored as from_player_id and the receiver as
    to_player_id (so every screen reads "payer → receiver" correctly). The
    direction of the balance move is carried by the SIGN of the stored amount:
    get_player_balance is `pnl + incoming − outgoing`, so a positive amount
    sends balance from payer to receiver (the plus/"give" case) and a negative
    amount settles a debt (payer's balance rises, receiver's drops).

    Returns (ok, from_pid, from_name, to_pid, to_name, store_amount, error).
    """
    payer_bal = get_player_balance(payer_pid)
    recv_bal = get_player_balance(recv_pid)
    if payer_bal > 0:
        if amount > payer_bal:
            return (False, None, None, None, None, 0,
                    f'חריגה! מקסימום להעברה: {payer_bal:.2f} (היתרה של {payer_name}).')
        # Give: payer's balance drops, receiver's rises → positive amount.
        return (True, payer_pid, payer_name, recv_pid, recv_name, amount, '')
    elif payer_bal < 0:
        if recv_bal > 0:
            # Settle against a creditor: capped by min(debt, credit).
            cap = round(min(abs(payer_bal), recv_bal), 2)
            cap_msg = (f'חוב {payer_name}: {abs(payer_bal):.2f}, '
                       f'זכות {recv_name}: {recv_bal:.2f}')
        else:
            # Receiver is NOT in plus: DEBT TRANSFER — part of the payer's debt
            # moves to the receiver, who goes into / deeper into minus. Used e.g.
            # when a manager takes over a player's debt. Capped by the payer's
            # own debt so the payer can't overshoot into plus.
            cap = round(abs(payer_bal), 2)
            cap_msg = f'חוב {payer_name}: {abs(payer_bal):.2f}'
        if amount > cap:
            return (False, None, None, None, None, 0,
                    f'חריגה! מקסימום: {cap:.2f} ({cap_msg}).')
        # Payer's debt shrinks (balance rises); the receiver's balance drops by
        # the same amount → negative stored amount carries that direction.
        return (True, payer_pid, payer_name, recv_pid, recv_name, -amount, '')
    else:
        return (False, None, None, None, None, 0,
                f'{payer_name} ביתרה 0 — אין מה להעביר.')


def _num(val):
    try:
        f = float(val)
        return round(f, 2)
    except (ValueError, TypeError):
        return 0
