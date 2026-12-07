import zipfile
import xml.etree.ElementTree as ET
import json
import datetime
import re
import io
import os
import ctypes
from ctypes import wintypes

EXCEL_FILE = 'Campionat_Alevins_2026.xlsx'
HTML_FILE = 'Torneig_FCB_2026_Directe.html'

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

GROUP_META = {
    'A': ('#FF7043', '08:45h - 10:45h · Ciutat Esportiva (Handbol, Bàsquet, Futsal)'),
    'B': ('#66BB6A', '09:00h - 11:00h · Ciutat Esportiva (Handbol, Bàsquet, Futsal)'),
    'C': ('#42A5F5', '11:15h - 13:15h · Ciutat Esportiva (Handbol, Bàsquet, Futsal)'),
    'D': ('#AB47BC', '11:30h - 13:30h · Ciutat Esportiva (Handbol, Bàsquet, Futsal)'),
    'E': ('#26C6DA', '10:45h - 12:00h (St. Joan Despí) · 13:40h - 14:15h (Ciutat Esportiva)'),
    'F': ('#FFA726', '12:15h - 13:30h (St. Joan Despí) · 14:15h - 14:50h (Ciutat Esportiva)'),
}

def col_letter(ref):
    return ''.join(c for c in ref if c.isalpha())

def parse_int_or_none(val):
    if val is None:
        return None
    s = str(val).strip()
    if s == '':
        return None
    try:
        return int(float(s))
    except ValueError:
        return None

def read_file_bytes_shared(fname):
    """Llegeix el fitxer Excel encara que estigui obert i bloquejat per Microsoft Excel a Windows."""
    if os.name == 'nt':
        GENERIC_READ = 0x80000000
        FILE_SHARE_ALL = 0x00000001 | 0x00000002 | 0x00000004
        OPEN_EXISTING = 3
        FILE_ATTRIBUTE_NORMAL = 0x80
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel32.CreateFileW.restype = wintypes.HANDLE
        h = kernel32.CreateFileW(
            os.path.abspath(fname), GENERIC_READ, FILE_SHARE_ALL,
            None, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, None
        )
        if h not in (None, -1, wintypes.HANDLE(-1).value):
            try:
                buf = ctypes.create_string_buffer(65536)
                read = wintypes.DWORD(0)
                chunks = []
                while kernel32.ReadFile(h, buf, 65536, ctypes.byref(read), None) and read.value > 0:
                    chunks.append(buf.raw[:read.value])
                return b''.join(chunks)
            finally:
                kernel32.CloseHandle(h)
    with open(fname, 'rb') as f:
        return f.read()

def parse_xlsx(fname):
    data = read_file_bytes_shared(fname)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        ss = []
        if 'xl/sharedStrings.xml' in z.namelist():
            ss_xml = ET.fromstring(z.read('xl/sharedStrings.xml'))
            ss = [''.join(si.itertext()) for si in ss_xml.findall('.//m:si', NS)]
        wb_xml = ET.fromstring(z.read('xl/workbook.xml'))
        rels_xml = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rels = {r.attrib['Id']: r.attrib['Target'] for r in rels_xml}
        out = {}
        for s in wb_xml.findall('.//m:sheet', NS):
            name = s.attrib.get('name').strip()
            rid = s.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            target = 'xl/' + rels[rid].lstrip('/')
            sheet_xml = ET.fromstring(z.read(target))
            rows = {}
            for row in sheet_xml.findall('.//m:row', NS):
                r_num = int(row.attrib.get('r'))
                r_dict = {}
                for c in row.findall('m:c', NS):
                    ref = c.attrib.get('r')
                    col = col_letter(ref)
                    t = c.attrib.get('t')
                    v = c.find('m:v', NS)
                    f = c.find('m:f', NS)
                    val = None
                    if t == 'inlineStr':
                        is_el = c.find('m:is', NS)
                        val = ''.join(is_el.itertext()) if is_el is not None else ''
                    elif v is not None and v.text is not None:
                        val = ss[int(v.text)] if t == 's' else v.text
                    formula = f.text if (f is not None and f.text) else None
                    if val is not None or formula is not None:
                        r_dict[col] = {
                            'v': val.strip() if isinstance(val, str) else val,
                            'f': formula
                        }
                if r_dict:
                    rows[r_num] = r_dict
            out[name] = rows
        return out

def cell_val(sheet, r, col, default=''):
    c = sheet.get(r, {}).get(col)
    if not c or c['v'] is None:
        return default
    return c['v']

def resolve_equip_ref(raw_equips, cell_obj):
    if not cell_obj:
        return ''
    if cell_obj.get('v'):
        return str(cell_obj['v']).strip()
    f = cell_obj.get('f') or ''
    m = re.match(r"EQUIPS!\$?([A-F])\$?(\d+)", f.lstrip('='))
    if m:
        return cell_val(raw_equips, int(m.group(2)), m.group(1), '')
    return ''

def compute_standings(teams, matches):
    stats = {
        t: {'team': t, 'pj': 0, 'pg': 0, 'pe': 0, 'pp': 0, 'gf': 0, 'gc': 0, 'dg': 0, 'pts': 0, '_idx': idx}
        for idx, t in enumerate(teams)
    }
    for m in matches:
        gh, ga = m['gh'], m['ga']
        h, a = m['home'], m['away']
        if gh is not None and ga is not None and h in stats and a in stats:
            stats[h]['pj'] += 1
            stats[a]['pj'] += 1
            stats[h]['gf'] += gh
            stats[h]['gc'] += ga
            stats[a]['gf'] += ga
            stats[a]['gc'] += gh
            if gh > ga:
                stats[h]['pg'] += 1
                stats[h]['pts'] += 2
                stats[a]['pp'] += 1
            elif ga > gh:
                stats[a]['pg'] += 1
                stats[a]['pts'] += 2
                stats[h]['pp'] += 1
            else:
                stats[h]['pe'] += 1
                stats[a]['pe'] += 1
                stats[h]['pts'] += 1
                stats[a]['pts'] += 1
    rows = []
    for t in teams:
        s = stats[t]
        s['dg'] = s['gf'] - s['gc']
        rows.append(s)
    rows.sort(key=lambda x: (-x['pts'], -x['dg'], -x['gf'], x['_idx']))
    for i, s in enumerate(rows, 1):
        s['pos'] = i
        del s['_idx']
    return rows

def extract_tournament_data(raw):
    s_eq = raw.get('EQUIPS', {})
    s_res = raw.get('ENTRADA RESULTATS', {})

    # 1. Read 6 Groups (A..F) and 36 teams
    group_letters = ['A', 'B', 'C', 'D', 'E', 'F']
    groups_map = {}
    all_teams = []
    for idx, g_let in enumerate(group_letters):
        col = chr(65 + idx)
        raw_title = cell_val(s_eq, 2, col, f'GRUP {g_let}')
        # Pretty display title
        parts = raw_title.split('-', 1)
        display_name = f"Grup {g_let} · {parts[1].strip().title()}" if len(parts) == 2 else raw_title
        teams = []
        for r in range(3, 9):
            t = cell_val(s_eq, r, col, '')
            if t:
                teams.append(t)
                all_teams.append(t)
        color, info = GROUP_META.get(g_let, ('#42A5F5', ''))
        groups_map[f'Grup {g_let}'] = {
            'id': f'Grup {g_let}',
            'letter': g_let,
            'name': display_name,
            'info': info,
            'color': color,
            'teams': teams,
            'matches': [],
            'standings': []
        }

    # 2. Read 90 morning matches from ENTRADA RESULTATS
    all_morning_matches = []
    played_morning = 0
    for r in range(3, 93):
        if r not in s_res:
            continue
        row = s_res[r]
        num = parse_int_or_none(cell_val(s_res, r, 'A')) or (r - 2)
        hora = cell_val(s_res, r, 'B', '')
        pista = cell_val(s_res, r, 'C', '')
        grup_id = cell_val(s_res, r, 'D', '')
        home = resolve_equip_ref(s_eq, row.get('E'))
        away = resolve_equip_ref(s_eq, row.get('H'))
        gh = parse_int_or_none(cell_val(s_res, r, 'F', None))
        ga = parse_int_or_none(cell_val(s_res, r, 'G', None))
        if gh is not None and ga is not None:
            played_morning += 1
        g_obj = groups_map.get(grup_id)
        m_obj = {
            'num': num,
            'time': hora,
            'court': pista,
            'group_short': grup_id,
            'group': g_obj['name'] if g_obj else grup_id,
            'home': home,
            'away': away,
            'gh': gh,
            'ga': ga
        }
        all_morning_matches.append(m_obj)
        if g_obj:
            g_obj['matches'].append(m_obj)

    # 3. Compute standings for each of the 6 groups
    groups_list = []
    for g_let in group_letters:
        g_obj = groups_map[f'Grup {g_let}']
        g_obj['standings'] = compute_standings(g_obj['teams'], g_obj['matches'])
        groups_list.append(g_obj)

    # 4. Compute 36-team General Ranking (1..6 = 1rs, 7..12 = 2ns, 13..18 = 3rs, 19..24 = 4ts, 25..30 = 5ns, 31..36 = 6ns)
    ranking_36 = []
    for pos in range(1, 7):
        tier = []
        for g_idx, g_obj in enumerate(groups_list):
            if pos - 1 < len(g_obj['standings']):
                st = dict(g_obj['standings'][pos - 1])
                st['group_short'] = g_obj['id']
                st['group_idx'] = g_idx
                tier.append(st)
        tier.sort(key=lambda x: (-x['pts'], -x['dg'], -x['gf'], x['group_idx']))
        ranking_36.extend(tier)

    team_cup_map = {}
    for idx, r_item in enumerate(ranking_36, 1):
        r_item['rank'] = idx
        if idx <= 14:
            r_item['cup'] = 'Copa Ludovic Fabregas'
        elif idx <= 30:
            r_item['cup'] = 'Copa Blaž Janc'
        else:
            r_item['cup'] = "Copa Timothey N'Guessan"
        team_cup_map[r_item['team']] = r_item['cup']
        del r_item['group_idx']

    for g_obj in groups_list:
        for s in g_obj['standings']:
            s['cup'] = team_cup_map.get(s['team'], '')

    groups_started = played_morning > 0
    # Helper to resolve seed label vs actual team
    def seed_team(rank_1based, placeholder):
        if groups_started and 1 <= rank_1based <= len(ranking_36):
            return ranking_36[rank_1based - 1]['team']
        return placeholder

    def sixth_team(g_let):
        g_obj = groups_map[f'Grup {g_let}']
        if groups_started and len(g_obj['standings']) >= 6:
            return g_obj['standings'][5]['team']
        return f'6è Grup {g_let}'

    # 5. Parse Knockout Cup scores & resolve bracket winners/losers
    def read_cup_scores(sheet_name):
        sh = raw.get(sheet_name, {})
        scores = {}
        for r, row in sh.items():
            if r < 3:
                continue
            code = cell_val(sh, r, 'B', '')
            if code:
                scores[code] = (
                    parse_int_or_none(cell_val(sh, r, 'F', None)),
                    parse_int_or_none(cell_val(sh, r, 'G', None))
                )
        return scores

    def build_ko_matches(cup_name, sheet_name, match_specs):
        scores = read_cup_scores(sheet_name)
        winners = {}
        losers = {}
        out_matches = []
        for ronda, code, hora, pista, src_h, src_a in match_specs:
            home = src_h(winners, losers) if callable(src_h) else src_h
            away = src_a(winners, losers) if callable(src_a) else src_a
            gh, ga = scores.get(code, (None, None))
            winner = ''
            loser = ''
            if gh is not None and ga is not None:
                if gh > ga:
                    winner, loser = home, away
                elif ga > gh:
                    winner, loser = away, home
            winners[code] = winner or f'Guanyador {code}'
            losers[code] = loser or f'Perdedor {code}'
            out_matches.append({
                'cup': cup_name,
                'round': ronda,
                'code': code,
                'time': hora,
                'court': pista,
                'home': home,
                'away': away,
                'gh': gh,
                'ga': ga,
                'winner': winner
            })
        return out_matches

    # COPA LUDOVIC FABREGAS (14 equips: Rànquing 1..14)
    lf_specs = [
        ('Vuitens de final', 'V1 LF', '16:30', 'Pista Futsal',  seed_team(3,  '3r Rànquing (1r)'), seed_team(14, '14è Rànquing (2n 3r)')),
        ('Vuitens de final', 'V2 LF', '16:45', 'Pista Handbol', seed_team(4,  '4t Rànquing (1r)'), seed_team(13, '13è Rànquing (1r 3r)')),
        ('Vuitens de final', 'V3 LF', '16:45', 'Pista Bàsquet', seed_team(5,  '5è Rànquing (1r)'), seed_team(12, '12è Rànquing (2n)')),
        ('Vuitens de final', 'V4 LF', '16:45', 'Pista Futsal',  seed_team(8,  '8è Rànquing (2n)'), seed_team(9,  '9è Rànquing (2n)')),
        ('Vuitens de final', 'V5 LF', '17:00', 'Pista Handbol', seed_team(6,  '6è Rànquing (1r)'), seed_team(11, '11è Rànquing (2n)')),
        ('Vuitens de final', 'V6 LF', '17:00', 'Pista Bàsquet', seed_team(7,  '7è Rànquing (2n)'), seed_team(10, '10è Rànquing (2n)')),
        ('Quarts de final',  'Q1 LF', '17:30', 'Pista Bàsquet', seed_team(1,  '1r Rànquing (Exempt)'), lambda w, l: w['V4 LF']),
        ('Quarts de final',  'Q2 LF', '17:30', 'Pista Futsal',  seed_team(2,  '2n Rànquing (Exempt)'), lambda w, l: w['V6 LF']),
        ('Quarts de final',  'Q3 LF', '17:45', 'Pista Handbol', lambda w, l: w['V1 LF'], lambda w, l: w['V5 LF']),
        ('Quarts de final',  'Q4 LF', '17:45', 'Pista Bàsquet', lambda w, l: w['V2 LF'], lambda w, l: w['V3 LF']),
        ('Semifinal',        'SF1 LF','18:15', 'Pista Handbol', lambda w, l: w['Q1 LF'], lambda w, l: w['Q3 LF']),
        ('Semifinal',        'SF2 LF','18:15', 'Pista Bàsquet', lambda w, l: w['Q2 LF'], lambda w, l: w['Q4 LF']),
        ('3r i 4t lloc',     '3r/4t LF','18:45','Pista Futsal', lambda w, l: l['SF1 LF'], lambda w, l: l['SF2 LF']),
        ('FINAL',            'FINAL LF','18:45','Pista Bàsquet',lambda w, l: w['SF1 LF'], lambda w, l: w['SF2 LF']),
    ]
    copa_ludovic = build_ko_matches('Copa Ludovic Fabregas', 'COPA LUDOVIC FABREGAS', lf_specs)

    # COPA BLAŽ JANC (16 equips: Rànquing 15..30)
    bj_specs = [
        ('Vuitens de final', 'V1 BJ', '16:00', 'Pista Handbol', seed_team(15, '1r Copa BJ (#15)'), seed_team(30, '16è Copa BJ (#30)')),
        ('Vuitens de final', 'V2 BJ', '16:00', 'Pista Bàsquet', seed_team(22, '8è Copa BJ (#22)'), seed_team(23, '9è Copa BJ (#23)')),
        ('Vuitens de final', 'V3 BJ', '16:00', 'Pista Futsal',  seed_team(19, '5è Copa BJ (#19)'), seed_team(26, '12è Copa BJ (#26)')),
        ('Vuitens de final', 'V4 BJ', '16:15', 'Pista Handbol', seed_team(18, '4t Copa BJ (#18)'), seed_team(27, '13è Copa BJ (#27)')),
        ('Vuitens de final', 'V5 BJ', '16:15', 'Pista Bàsquet', seed_team(17, '3r Copa BJ (#17)'), seed_team(28, '14è Copa BJ (#28)')),
        ('Vuitens de final', 'V6 BJ', '16:15', 'Pista Futsal',  seed_team(20, '6è Copa BJ (#20)'), seed_team(25, '11è Copa BJ (#25)')),
        ('Vuitens de final', 'V7 BJ', '16:30', 'Pista Handbol', seed_team(21, '7è Copa BJ (#21)'), seed_team(24, '10è Copa BJ (#24)')),
        ('Vuitens de final', 'V8 BJ', '16:30', 'Pista Bàsquet', seed_team(16, '2n Copa BJ (#16)'), seed_team(29, '15è Copa BJ (#29)')),
        ('Quarts de final',  'Q1 BJ', '17:15', 'Pista Handbol', lambda w, l: w['V1 BJ'], lambda w, l: w['V2 BJ']),
        ('Quarts de final',  'Q2 BJ', '17:15', 'Pista Bàsquet', lambda w, l: w['V3 BJ'], lambda w, l: w['V4 BJ']),
        ('Quarts de final',  'Q3 BJ', '17:15', 'Pista Futsal',  lambda w, l: w['V5 BJ'], lambda w, l: w['V6 BJ']),
        ('Quarts de final',  'Q4 BJ', '17:30', 'Pista Handbol', lambda w, l: w['V7 BJ'], lambda w, l: w['V8 BJ']),
        ('Semifinal',        'SF1 BJ','18:00', 'Pista Handbol', lambda w, l: w['Q1 BJ'], lambda w, l: w['Q2 BJ']),
        ('Semifinal',        'SF2 BJ','18:00', 'Pista Bàsquet', lambda w, l: w['Q3 BJ'], lambda w, l: w['Q4 BJ']),
        ('FINAL',            'FINAL BJ','18:45','Pista Handbol',lambda w, l: w['SF1 BJ'], lambda w, l: w['SF2 BJ']),
    ]
    copa_blaz = build_ko_matches('Copa Blaž Janc', 'COPA BLAŽ JANC', bj_specs)

    # COPA TIMOTHEY N'GUESSAN (6 Sisens: 2 Triangulars + Final)
    ng_scores = read_cup_scores("COPA TIMOTHEY N'GUESSAN")
    t1_teams = [sixth_team('A'), sixth_team('B'), sixth_team('C')]
    t2_teams = [sixth_team('D'), sixth_team('E'), sixth_team('F')]

    def make_ng_match(fase, code, hora, home, away):
        gh, ga = ng_scores.get(code, (None, None))
        w = ''
        if gh is not None and ga is not None:
            w = home if gh > ga else (away if ga > gh else 'Empat')
        return {
            'cup': "Copa Timothey N'Guessan",
            'round': fase,
            'code': code,
            'time': hora,
            'court': 'Pista Sant Joan Despí',
            'home': home,
            'away': away,
            'gh': gh,
            'ga': ga,
            'winner': w
        }

    ng_t1_matches = [
        make_ng_match('Triangular 1 (A-B-C)', 'T1-1', '16:30', t1_teams[0], t1_teams[1]),
        make_ng_match('Triangular 1 (A-B-C)', 'T1-2', '16:45', t1_teams[0], t1_teams[2]),
        make_ng_match('Triangular 1 (A-B-C)', 'T1-3', '17:00', t1_teams[1], t1_teams[2]),
    ]
    ng_t2_matches = [
        make_ng_match('Triangular 2 (D-E-F)', 'T2-1', '17:15', t2_teams[0], t2_teams[2]),
        make_ng_match('Triangular 2 (D-E-F)', 'T2-2', '17:30', t2_teams[0], t2_teams[1]),
        make_ng_match('Triangular 2 (D-E-F)', 'T2-3', '17:45', t2_teams[1], t2_teams[2]),
    ]
    ng_t1_standings = compute_standings(t1_teams, ng_t1_matches)
    ng_t2_standings = compute_standings(t2_teams, ng_t2_matches)
    t1_played = any(m['gh'] is not None and m['ga'] is not None for m in ng_t1_matches)
    t2_played = any(m['gh'] is not None and m['ga'] is not None for m in ng_t2_matches)
    ng_final_h = ng_t1_standings[0]['team'] if t1_played else '1r Triangular 1 (A-B-C)'
    ng_final_a = ng_t2_standings[0]['team'] if t2_played else '1r Triangular 2 (D-E-F)'
    ng_final = make_ng_match('FINAL', 'FINAL NG', '18:00', ng_final_h, ng_final_a)

    copa_nguessan = {
        't1_matches': ng_t1_matches,
        't1_standings': ng_t1_standings,
        't2_matches': ng_t2_matches,
        't2_standings': ng_t2_standings,
        'final': ng_final,
        'all_matches': ng_t1_matches + ng_t2_matches + [ng_final]
    }

    # Combine all scheduled matches (morning + afternoon) for full chronological 4-court timetable
    full_schedule = []
    for m in all_morning_matches:
        full_schedule.append({**m, 'phase': 'Fase de Grups', 'badge': m['group_short']})
    for m in copa_ludovic + copa_blaz + copa_nguessan['all_matches']:
        full_schedule.append({**m, 'phase': m['cup'], 'badge': f"{m['code']} · {m['round']}"})
    full_schedule.sort(key=lambda x: (x['time'], ['Pista Handbol', 'Pista Bàsquet', 'Pista Futsal', 'Pista Sant Joan Despí'].index(x['court']) if x['court'] in ['Pista Handbol', 'Pista Bàsquet', 'Pista Futsal', 'Pista Sant Joan Despí'] else 9))

    return {
        'updated_at': datetime.datetime.now().strftime('%d/%m/%Y · %H:%M'),
        'excel_source': EXCEL_FILE,
        'played_morning': played_morning,
        'total_morning': len(all_morning_matches),
        'groups_started': groups_started,
        'groups': groups_list,
        'ranking_36': ranking_36,
        'copa_ludovic': copa_ludovic,
        'copa_blaz': copa_blaz,
        'copa_nguessan': copa_nguessan,
        'full_schedule': full_schedule,
        'teams': sorted(all_teams)
    }

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="ca">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Torneig de Nadal Handbol Aleví 2026 · FC Barcelona</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap" rel="stylesheet">
  <style>
    :root {
      --fcb-blue: #004D98;
      --fcb-navy: #0a0e27;
      --fcb-dark: #111633;
      --fcb-card: #181f42;
      --fcb-card-hover: #1f2854;
      --fcb-red: #A50044;
      --fcb-gold: #EDBB00;
      --text-main: #f8fafc;
      --text-muted: #94a3b8;
      --border: rgba(255, 255, 255, 0.1);
      --green: #10b981;
    }

    * { box-sizing: border-box; margin: 0; padding: 0; }

    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: var(--fcb-navy);
      background-image:
        radial-gradient(circle at 10% 0%, rgba(165, 0, 68, 0.30) 0%, transparent 45%),
        radial-gradient(circle at 90% 0%, rgba(0, 77, 152, 0.38) 0%, transparent 50%);
      color: var(--text-main);
      min-height: 100vh;
      padding-bottom: 60px;
    }

    .stripes {
      height: 6px;
      background: repeating-linear-gradient(90deg, var(--fcb-blue) 0px, var(--fcb-blue) 40px, var(--fcb-red) 40px, var(--fcb-red) 80px);
      position: sticky; top: 0; z-index: 100;
    }

    header {
      background: linear-gradient(135deg, rgba(17, 22, 51, 0.96) 0%, rgba(10, 14, 39, 0.96) 100%);
      border-bottom: 1px solid var(--border);
      padding: 16px 20px;
      position: sticky; top: 6px; z-index: 90;
      backdrop-filter: blur(12px);
    }

    .header-inner {
      max-width: 1260px; margin: 0 auto;
      display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px;
    }

    .brand { display: flex; align-items: center; gap: 14px; }

    .crest {
      width: 48px; height: 48px; border-radius: 12px;
      background: linear-gradient(135deg, var(--fcb-blue) 50%, var(--fcb-red) 50%);
      border: 2px solid var(--fcb-gold);
      display: flex; align-items: center; justify-content: center;
      font-weight: 900; font-size: 15px; color: var(--fcb-gold);
      box-shadow: 0 4px 15px rgba(237, 187, 0, 0.25); flex-shrink: 0;
    }

    .brand-title h1 {
      font-size: 1.2rem; font-weight: 900; letter-spacing: -0.02em; text-transform: uppercase;
      display: flex; align-items: center; gap: 8px; flex-wrap: wrap;
    }
    .brand-title h1 span.gold { color: var(--fcb-gold); }

    .brand-subtitle {
      font-size: 0.78rem; color: var(--text-muted); margin-top: 3px;
      display: flex; align-items: center; gap: 10px; flex-wrap: wrap;
    }

    .live-pill {
      display: inline-flex; align-items: center; gap: 6px;
      background: rgba(16, 185, 129, 0.15); border: 1px solid rgba(16, 185, 129, 0.4);
      color: #34d399; padding: 2px 10px; border-radius: 999px;
      font-size: 0.7rem; font-weight: 700; text-transform: uppercase;
    }
    .live-dot { width: 7px; height: 7px; background: #10b981; border-radius: 50%; animation: pulse 1.8s infinite; }
    @keyframes pulse { 0%{transform:scale(.95);opacity:1} 50%{transform:scale(1.35);opacity:.5} 100%{transform:scale(.95);opacity:1} }

    .header-actions { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }

    .team-selector {
      min-width: 240px; background: var(--fcb-card); color: var(--text-main);
      border: 1.5px solid var(--fcb-gold); padding: 9px 14px; border-radius: 10px;
      font-size: 0.86rem; font-weight: 600; cursor: pointer; outline: none;
    }
    .team-selector option { background: var(--fcb-dark); color: var(--text-main); }

    .btn-action {
      background: rgba(255, 255, 255, 0.08); border: 1px solid var(--border); color: var(--text-main);
      padding: 9px 12px; border-radius: 10px; font-size: 0.8rem; font-weight: 600;
      cursor: pointer; display: inline-flex; align-items: center; gap: 6px; transition: all 0.2s;
    }
    .btn-action:hover { background: rgba(237, 187, 0, 0.15); border-color: var(--fcb-gold); color: var(--fcb-gold); }
    .btn-action.active { background: var(--fcb-gold); color: var(--fcb-navy); border-color: var(--fcb-gold); }

    .period-bar {
      max-width: 1260px; margin: 14px auto 0; padding: 0 16px;
      display: grid; grid-template-columns: 1fr 1fr; gap: 10px;
    }
    .period-btn {
      background: var(--fcb-card); border: 1.5px solid var(--border); color: var(--text-muted);
      padding: 13px 16px; border-radius: 14px; font-size: 0.94rem; font-weight: 800;
      cursor: pointer; transition: all 0.2s; display: flex; flex-direction: column;
      align-items: center; justify-content: center; gap: 3px; text-align: center;
    }
    .period-btn small { font-size: 0.72rem; font-weight: 600; opacity: 0.8; }
    .period-btn:hover { color: var(--text-main); background: var(--fcb-card-hover); }
    .period-btn.active {
      background: linear-gradient(135deg, var(--fcb-blue), var(--fcb-red));
      color: #fff; border-color: var(--fcb-gold);
      box-shadow: 0 6px 20px rgba(165, 0, 68, 0.4);
    }
    .period-btn.active small { color: var(--fcb-gold); opacity: 1; }

    .nav-tabs {
      max-width: 1260px; margin: 10px auto 0; padding: 0 16px;
      display: flex; gap: 8px; overflow-x: auto; scrollbar-width: none;
    }
    .nav-tabs::-webkit-scrollbar { display: none; }

    .tab-btn {
      background: rgba(24, 31, 66, 0.85); border: 1px solid var(--border); color: var(--text-muted);
      padding: 9px 15px; border-radius: 10px; font-size: 0.83rem; font-weight: 700;
      cursor: pointer; white-space: nowrap; transition: all 0.2s;
      display: flex; align-items: center; gap: 7px;
    }
    .tab-btn:hover { color: var(--text-main); background: var(--fcb-card-hover); }
    .tab-btn.active {
      background: var(--fcb-gold); color: var(--fcb-navy); border-color: var(--fcb-gold);
      box-shadow: 0 3px 12px rgba(237, 187, 0, 0.3);
    }

    .container { max-width: 1260px; margin: 18px auto; padding: 0 16px; }

    /* My Team Banner */
    .my-team-banner {
      background: linear-gradient(135deg, rgba(0, 77, 152, 0.45) 0%, rgba(165, 0, 68, 0.45) 100%);
      border: 2px solid var(--fcb-gold); border-radius: 16px; padding: 20px; margin-bottom: 22px;
      box-shadow: 0 10px 30px rgba(0, 0, 0, 0.35);
    }
    .my-team-header {
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap;
      gap: 12px; margin-bottom: 14px; padding-bottom: 12px; border-bottom: 1px solid var(--border);
    }
    .my-team-title { font-size: 1.3rem; font-weight: 900; color: var(--fcb-gold); display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
    .stats-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(115px, 1fr)); gap: 10px; margin-bottom: 16px; }
    .stat-box { background: rgba(10, 14, 39, 0.65); border: 1px solid var(--border); border-radius: 12px; padding: 10px; text-align: center; }
    .stat-box .lbl { font-size: 0.7rem; color: var(--text-muted); text-transform: uppercase; font-weight: 600; }
    .stat-box .val { font-size: 1.2rem; font-weight: 800; color: var(--text-main); margin-top: 3px; }
    .stat-box .val.gold { color: var(--fcb-gold); }

    /* Filters */
    .filter-bar { display: flex; gap: 8px; margin-bottom: 16px; flex-wrap: wrap; align-items: center; }
    .chip {
      background: rgba(255,255,255,0.06); border: 1px solid var(--border); color: var(--text-muted);
      padding: 7px 14px; border-radius: 999px; font-size: 0.79rem; font-weight: 600;
      cursor: pointer; transition: all 0.15s;
    }
    .chip.active, .chip:hover { background: var(--fcb-gold); color: var(--fcb-navy); border-color: var(--fcb-gold); font-weight: 700; }

    /* Cards & Grids */
    .groups-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(360px, 1fr)); gap: 18px; }
    @media (max-width: 420px) { .groups-grid { grid-template-columns: 1fr; } }

    .card {
      background: var(--fcb-card); border: 1px solid var(--border); border-radius: 16px;
      overflow: hidden; box-shadow: 0 8px 24px rgba(0, 0, 0, 0.25);
    }
    .card-header {
      padding: 13px 16px; background: rgba(255, 255, 255, 0.03); border-bottom: 1px solid var(--border);
      display: flex; justify-content: space-between; align-items: center; gap: 10px;
    }
    .card-header h3 { font-size: 0.98rem; font-weight: 800; display: flex; align-items: center; gap: 8px; }
    .group-dot { width: 10px; height: 10px; border-radius: 50%; display: inline-block; flex-shrink: 0; }
    .card-sub { font-size: 0.74rem; color: var(--text-muted); padding: 6px 16px; background: rgba(0, 0, 0, 0.2); border-bottom: 1px solid var(--border); }

    /* Standings table */
    .table-wrap { overflow-x: auto; }
    table.standings { width: 100%; border-collapse: collapse; font-size: 0.83rem; }
    table.standings th {
      text-align: center; padding: 9px 5px; font-size: 0.7rem; text-transform: uppercase;
      color: var(--text-muted); border-bottom: 1px solid var(--border); font-weight: 700;
    }
    table.standings th.team-col, table.standings td.team-col { text-align: left; padding-left: 12px; }
    table.standings td { text-align: center; padding: 9px 5px; border-bottom: 1px solid rgba(255,255,255,0.05); font-variant-numeric: tabular-nums; }
    table.standings tr:last-child td { border-bottom: none; }
    table.standings tr.highlight-team { background: rgba(237, 187, 0, 0.2) !important; font-weight: 700; }
    table.standings tr:hover { background: rgba(255,255,255,0.04); cursor: pointer; }

    .pos-badge {
      display: inline-flex; align-items: center; justify-content: center;
      width: 22px; height: 22px; border-radius: 6px; font-weight: 800; font-size: 0.74rem;
    }
    .pos-ludovic { background: rgba(237, 187, 0, 0.22); color: var(--fcb-gold); border: 1px solid rgba(237, 187, 0, 0.55); }
    .pos-blaz { background: rgba(59, 130, 246, 0.22); color: #60a5fa; border: 1px solid rgba(59, 130, 246, 0.45); }
    .pos-nguessan { background: rgba(148, 163, 184, 0.2); color: #cbd5e1; border: 1px solid rgba(148, 163, 184, 0.4); }
    .pts-cell { font-weight: 900; color: var(--fcb-gold); font-size: 0.94rem; }

    .cup-tag { font-size: 0.64rem; padding: 2px 6px; border-radius: 4px; font-weight: 700; margin-left: 5px; display: inline-block; vertical-align: middle; }
    .cup-tag.ludovic { background: rgba(237, 187, 0, 0.16); color: var(--fcb-gold); }
    .cup-tag.blaz { background: rgba(59, 130, 246, 0.16); color: #93c5fd; }
    .cup-tag.nguessan { background: rgba(148, 163, 184, 0.16); color: #cbd5e1; }
    .exempt-tag { font-size: 0.63rem; padding: 2px 6px; border-radius: 4px; font-weight: 800; margin-left: 5px; background: rgba(16, 185, 129, 0.2); color: #34d399; border: 1px solid rgba(16, 185, 129, 0.45); display: inline-block; vertical-align: middle; }
    .cup-divider-row td { text-align: left !important; padding: 10px 14px !important; font-weight: 800; font-size: 0.8rem; text-transform: uppercase; letter-spacing: 0.04em; cursor: default !important; }
    .cup-divider-row.ludovic td { background: linear-gradient(90deg, rgba(165, 0, 68, 0.55), rgba(237, 187, 0, 0.22)); color: var(--fcb-gold); border-top: 2px solid var(--fcb-gold); }
    .cup-divider-row.blaz td { background: linear-gradient(90deg, rgba(0, 77, 152, 0.6), rgba(59, 130, 246, 0.2)); color: #93c5fd; border-top: 2px solid #60a5fa; }
    .cup-divider-row.nguessan td { background: linear-gradient(90deg, rgba(51, 65, 85, 0.7), rgba(148, 163, 184, 0.18)); color: #e2e8f0; border-top: 2px solid #94a3b8; }

    /* Match items */
    .matches-list { display: flex; flex-direction: column; gap: 8px; padding: 12px; }
    .match-item {
      background: rgba(10, 14, 39, 0.58); border: 1px solid var(--border); border-radius: 10px;
      padding: 10px 12px; display: grid; grid-template-columns: 1fr auto 1fr; align-items: center; gap: 10px;
      transition: all 0.15s;
    }
    .match-item:hover { border-color: rgba(237, 187, 0, 0.4); background: rgba(10, 14, 39, 0.85); }
    .match-item.highlight-team { border-color: var(--fcb-gold); background: rgba(237, 187, 0, 0.14); }
    .match-meta {
      grid-column: 1 / -1; display: flex; justify-content: space-between; align-items: center;
      font-size: 0.7rem; color: var(--text-muted); border-bottom: 1px solid rgba(255,255,255,0.06);
      padding-bottom: 5px; margin-bottom: 2px; gap: 8px; flex-wrap: wrap;
    }
    .court-badge { background: rgba(255, 255, 255, 0.08); padding: 2px 8px; border-radius: 5px; font-weight: 600; color: #e2e8f0; }
    .team-home { text-align: right; font-weight: 600; font-size: 0.84rem; line-height: 1.25; }
    .team-away { text-align: left; font-weight: 600; font-size: 0.84rem; line-height: 1.25; }
    .winner-name { color: var(--fcb-gold); font-weight: 800; }
    .score-pill {
      background: var(--fcb-card); border: 1px solid rgba(255, 255, 255, 0.15);
      padding: 5px 11px; border-radius: 8px; font-weight: 900; font-size: 0.92rem;
      min-width: 64px; text-align: center; font-variant-numeric: tabular-nums;
    }
    .score-pill.played { background: linear-gradient(135deg, rgba(0, 77, 152, 0.55), rgba(165, 0, 68, 0.55)); border-color: rgba(237, 187, 0, 0.45); }

    /* Time slot groups (Horari i 4 Pistes) */
    .timeslot-card {
      background: var(--fcb-card); border: 1px solid var(--border); border-radius: 14px;
      margin-bottom: 14px; overflow: hidden;
    }
    .timeslot-header {
      background: rgba(0, 77, 152, 0.25); padding: 10px 16px; border-bottom: 1px solid var(--border);
      display: flex; align-items: center; justify-content: space-between; font-weight: 800; font-size: 0.92rem;
    }
    .timeslot-grid {
      display: grid; grid-template-columns: repeat(auto-fit, minmax(270px, 1fr));
      gap: 10px; padding: 12px;
    }

    /* Brackets */
    .bracket-section { margin-bottom: 30px; }
    .cup-banner {
      padding: 16px 20px; border-radius: 16px; margin-bottom: 16px;
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px;
    }
    .cup-banner.ludovic { background: linear-gradient(135deg, #A50044 0%, #5c0026 100%); border: 1px solid var(--fcb-gold); }
    .cup-banner.blaz { background: linear-gradient(135deg, #004D98 0%, #002b56 100%); border: 1px solid #60a5fa; }
    .cup-banner.nguessan { background: linear-gradient(135deg, #334155 0%, #1e293b 100%); border: 1px solid #cbd5e1; }
    .champion-box {
      background: rgba(0, 0, 0, 0.35); border: 1px solid var(--fcb-gold);
      padding: 8px 16px; border-radius: 12px; display: flex; align-items: center; gap: 10px;
    }
    .bracket-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(265px, 1fr)); gap: 14px; }
    .round-col { background: var(--fcb-card); border: 1px solid var(--border); border-radius: 14px; padding: 13px; }
    .round-title {
      font-size: 0.8rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--fcb-gold);
      font-weight: 800; margin-bottom: 10px; padding-bottom: 7px; border-bottom: 1px solid var(--border);
      display: flex; justify-content: space-between;
    }

    .legend-bar {
      display: flex; gap: 14px; flex-wrap: wrap; font-size: 0.77rem; color: var(--text-muted);
      margin-bottom: 16px; padding: 10px 14px; background: rgba(255,255,255,0.03);
      border-radius: 10px; border: 1px solid var(--border); align-items: center;
    }

    .info-banner {
      background: rgba(0, 77, 152, 0.2); border: 1px solid rgba(96, 165, 250, 0.35);
      border-radius: 12px; padding: 12px 16px; margin-bottom: 16px; font-size: 0.83rem; color: #dbeafe;
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;
    }

    footer {
      text-align: center; font-size: 0.77rem; color: var(--text-muted);
      margin-top: 40px; padding: 20px; border-top: 1px solid var(--border);
    }

    /* Botó flotant "Tornar amunt" */
    #scroll-top-btn {
      position: fixed; right: 16px; bottom: 20px; z-index: 150;
      width: 44px; height: 44px; border-radius: 50%;
      background: linear-gradient(135deg, var(--fcb-blue), var(--fcb-red));
      border: 2px solid var(--fcb-gold); color: var(--fcb-gold);
      font-size: 1.2rem; font-weight: 900; cursor: pointer;
      box-shadow: 0 6px 20px rgba(0, 0, 0, 0.5);
      display: none; align-items: center; justify-content: center;
    }
    #scroll-top-btn.show { display: flex; }

    /* ============================================================
       OPTIMITZACIÓ EXCLUSIVA PER A MÒBILS (sense tocar ordinador)
       ============================================================ */
    @media (max-width: 768px) {
      header { position: static; padding: 10px 12px; }
      .header-inner { gap: 8px; }
      .brand { gap: 10px; width: 100%; }
      .crest { width: 36px; height: 36px; border-radius: 9px; font-size: 12px; }
      .brand-title h1 { font-size: 0.98rem; gap: 5px; }
      .brand-subtitle { font-size: 0.7rem; gap: 6px; margin-top: 2px; }
      .venue-text { display: none; }
      #tv-mode-btn { display: none !important; }
      .header-actions { width: 100%; display: grid; grid-template-columns: 1fr auto; gap: 6px; }
      .team-selector { min-width: 0; width: 100%; padding: 8px 10px; font-size: 0.82rem; }
      .btn-action { padding: 8px 10px; font-size: 0.75rem; white-space: nowrap; }

      .period-bar { margin-top: 10px; padding: 0 10px; gap: 8px; }
      .period-btn { padding: 9px 8px; border-radius: 11px; font-size: 0.82rem; gap: 2px; }
      .period-btn small { font-size: 0.65rem; }

      .nav-tabs { margin-top: 8px; padding: 0 10px; gap: 6px; }
      .tab-btn { padding: 7px 11px; font-size: 0.78rem; border-radius: 9px; }

      .container { margin: 12px auto; padding: 0 10px; }
      .filter-bar { gap: 6px; margin-bottom: 12px; }
      .chip { padding: 6px 10px; font-size: 0.73rem; }

      .timeslot-header { padding: 8px 12px; font-size: 0.84rem; }
      .timeslot-grid { grid-template-columns: 1fr; padding: 8px; gap: 7px; }
      .matches-list { padding: 8px; gap: 7px; }
      .match-item { padding: 8px 9px; gap: 7px; }
      .team-home, .team-away { font-size: 0.79rem; }
      .score-pill { min-width: 52px; padding: 4px 8px; font-size: 0.85rem; }
      .match-meta { font-size: 0.67rem; padding-bottom: 4px; }

      .my-team-banner { padding: 14px; margin-bottom: 14px; }
      .my-team-title { font-size: 1.05rem; }
      .stats-row { grid-template-columns: repeat(2, 1fr); gap: 7px; }
      .stat-box { padding: 8px; }
      .stat-box .val { font-size: 1rem; }

      .cup-banner { padding: 12px 14px; }
      .cup-banner h2 { font-size: 1.05rem !important; }
      .champion-box { padding: 6px 12px; width: 100%; }
      .round-col { padding: 10px; }
      .legend-bar, .info-banner { font-size: 0.74rem; padding: 9px 11px; }
    }

    @media (max-width: 640px) {
      .hide-mobile { display: none !important; }
      table.standings { font-size: 0.78rem; }
      table.standings th, table.standings td { padding: 8px 4px; }
      table.standings th.team-col, table.standings td.team-col { padding-left: 8px; }
      .cup-tag { font-size: 0.6rem; padding: 2px 5px; margin-left: 3px; }
      .exempt-tag { font-size: 0.58rem; padding: 1px 4px; margin-left: 3px; }
      .cup-divider-row td { font-size: 0.72rem; padding: 8px 10px !important; }
    }
  </style>
</head>
<body>
  <div class="stripes"></div>

  <header>
    <div class="header-inner">
      <div class="brand">
        <div class="crest">FCB</div>
        <div class="brand-title">
          <h1>Torneig Nadal Handbol <span class="gold">Aleví 2026</span></h1>
          <div class="brand-subtitle">
            <span class="live-pill"><span class="live-dot"></span> <span id="progress-lbl">36 Equips · 6 Grups</span></span>
            <span class="venue-text">📍 Ciutat Esportiva Joan Gamper &amp; St. Joan Despí · 4 Pistes</span>
            <span id="last-updated-lbl"></span>
          </div>
        </div>
      </div>

      <div class="header-actions">
        <select id="team-select" class="team-selector" onchange="onTeamSelect(this.value)">
          <option value="">🔍 Busca el teu equip (36 equips)...</option>
        </select>
        <button class="btn-action" id="tv-mode-btn" onclick="toggleTVMode()">📺 Mode TV</button>
        <button class="btn-action active" id="autorefresh-btn" onclick="toggleAutoRefresh()" title="Actualitza la pàgina automàticament cada 60 segons">🔄 Auto 60s</button>
      </div>
    </div>
  </header>

  <!-- SELECTOR PRINCIPAL: MATÍ vs TARDA -->
  <div class="period-bar">
    <button class="period-btn active" id="period-mati" onclick="switchPeriod('mati')">
      <span>☀️ MATÍ · Fase de Grups</span>
      <small>08:45h – 14:50h · 90 partits · 6 Grups</small>
    </button>
    <button class="period-btn" id="period-tarda" onclick="switchPeriod('tarda')">
      <span>🏆 TARDA · Fase Final (3 Copes)</span>
      <small>16:00h – 19:00h · 36 partits · Eliminatòries</small>
    </button>
  </div>

  <!-- SUB-PESTANYES DEL MATÍ -->
  <nav class="nav-tabs" id="subtabs-mati">
    <button class="tab-btn active" data-tab="horari-mati" onclick="switchTab('horari-mati')">🕒 Horari i 4 Pistes (Matí)</button>
    <button class="tab-btn" data-tab="classificacio" onclick="switchTab('classificacio')">📊 Classificacions (6 Grups)</button>
    <button class="tab-btn" data-tab="ranquing" onclick="switchTab('ranquing')">🥇 Rànquing General (36)</button>
    <button class="tab-btn" data-tab="partits" onclick="switchTab('partits')">🤾‍♂️ Partits per Grup</button>
  </nav>

  <!-- SUB-PESTANYES DE LA TARDA -->
  <nav class="nav-tabs" id="subtabs-tarda" style="display: none;">
    <button class="tab-btn active" data-tab="copa-ludovic" onclick="switchTab('copa-ludovic')">🥇 Copa Ludovic Fabregas (Or)</button>
    <button class="tab-btn" data-tab="copa-blaz" onclick="switchTab('copa-blaz')">🥈 Copa Blaž Janc (Plata)</button>
    <button class="tab-btn" data-tab="copa-nguessan" onclick="switchTab('copa-nguessan')">🥉 Copa Timothey N'Guessan (Bronze)</button>
    <button class="tab-btn" data-tab="copa-totes" onclick="switchTab('copa-totes')">🏆 Totes les 3 Copes</button>
    <button class="tab-btn" data-tab="horari-tarda" onclick="switchTab('horari-tarda')">🕒 Horari i 4 Pistes (Tarda)</button>
  </nav>

  <main class="container">
    <div id="my-team-container" style="display: none;"></div>

    <!-- MATÍ 1: HORARI I 4 PISTES (MATÍ) -->
    <section id="tab-horari-mati" class="tab-section">
      <div class="filter-bar" id="court-filter-bar-mati"></div>
      <div id="schedule-container-mati"></div>
    </section>

    <!-- MATÍ 2: CLASSIFICACIONS (6 GRUPS) -->
    <section id="tab-classificacio" class="tab-section" style="display: none;">
      <div class="legend-bar">
        <span><strong>Repartiment de les 3 Copes (tarda):</strong></span>
        <span><span class="cup-tag ludovic">Copa Ludovic Fabregas (Or · 14)</span> 6 Primers + 6 Segons + 2 Millors Tercers</span>
        <span><span class="cup-tag blaz">Copa Blaž Janc (Plata · 16)</span> 4 Pitjors Tercers + 6 Quarts + 6 Cinquens</span>
        <span><span class="cup-tag nguessan">Copa Timothey N'Guessan (Bronze · 6)</span> 6 Sisens (St. Joan Despí)</span>
      </div>
      <div id="standings-grid" class="groups-grid"></div>
    </section>

    <!-- MATÍ 3: RÀNQUING GENERAL (36 EQUIPS) -->
    <section id="tab-ranquing" class="tab-section" style="display: none;">
      <div class="info-banner">
        <span>📋 <strong>Com s'ordena el Rànquing General?</strong> Primer tots els <strong>1rs de grup</strong> (#1–#6), després els <strong>2ns</strong> (#7–#12), <strong>3rs</strong> (#13–#18), <strong>4ts</strong> (#19–#24), <strong>5ns</strong> (#25–#30) i <strong>6ns</strong> (#31–#36), desempatant per <strong>Punts ➔ Diferència de Gols ➔ Gols a Favor</strong>.</span>
      </div>
      <div class="filter-bar" id="ranking-filter-bar"></div>
      <div id="ranking-container"></div>
    </section>

    <!-- MATÍ 4: PARTITS PER GRUP -->
    <section id="tab-partits" class="tab-section" style="display: none;">
      <div class="filter-bar" id="matches-filter-bar"></div>
      <div id="matches-container" class="groups-grid"></div>
    </section>

    <!-- TARDA 1..4: COPES (INDIVIDUAL O TOTES) -->
    <section id="tab-copes" class="tab-section" style="display: none;">
      <div id="copes-container"></div>
    </section>

    <!-- TARDA 5: HORARI I 4 PISTES (TARDA) -->
    <section id="tab-horari-tarda" class="tab-section" style="display: none;">
      <div class="filter-bar" id="court-filter-bar-tarda"></div>
      <div id="schedule-container-tarda"></div>
    </section>
  </main>

  <button id="scroll-top-btn" onclick="window.scrollTo({top:0,behavior:'smooth'})" title="Tornar a dalt">↑</button>

  <footer>
    FC Barcelona · Secció d'Handbol Formatiu · Torneig de Nadal Aleví 2026 (36 Equips · 6 Grups · 3 Copes) · Sincronitzat amb <strong>Campionat_Alevins_2026.xlsx</strong>
  </footer>

  <script>
    const DATA = __JSON_DATA_PLACEHOLDER__;

    let selectedTeam = '';
    let selectedCourtMati = 'ALL';
    let selectedStatusMati = 'ALL';
    let selectedCourtTarda = 'ALL';
    let selectedStatusTarda = 'ALL';
    let selectedGroupFilter = 'ALL';
    let selectedRankingFilter = 'ALL';
    let selectedCupView = 'LUDOVIC';
    let currentPeriod = 'mati';
    let currentMatiTab = 'horari-mati';
    let currentTardaTab = 'copa-ludovic';
    let tvInterval = null;
    let autoRefreshTimer = null;

    function init() {
      document.getElementById('last-updated-lbl').textContent = '🔄 Actualitzat: ' + DATA.updated_at;
      document.getElementById('progress-lbl').textContent =
        DATA.played_morning > 0
          ? `En Directe · ${DATA.played_morning}/${DATA.total_morning} grups`
          : `Torneig 2026 · 36 Equips`;

      populateTeamSelector();
      renderCourtFilters('mati');
      renderCourtFilters('tarda');
      renderSchedule('mati');
      renderSchedule('tarda');
      renderStandings();
      renderRankingFilters();
      renderRanking();
      renderCopes();
      renderMatchesFilter();
      renderMatches();
      startAutoRefresh();
    }

    function startAutoRefresh() {
      if (autoRefreshTimer) clearInterval(autoRefreshTimer);
      autoRefreshTimer = setInterval(() => {
        if (!document.hidden && !selectedTeam) {
          location.reload();
        }
      }, 60000);
    }

    function toggleAutoRefresh() {
      const btn = document.getElementById('autorefresh-btn');
      if (autoRefreshTimer) {
        clearInterval(autoRefreshTimer);
        autoRefreshTimer = null;
        btn.classList.remove('active');
        btn.textContent = '⏸️ Auto parat';
      } else {
        startAutoRefresh();
        btn.classList.add('active');
        btn.textContent = '🔄 Auto 60s';
      }
    }

    function populateTeamSelector() {
      const sel = document.getElementById('team-select');
      DATA.teams.forEach(t => {
        const opt = document.createElement('option');
        opt.value = t;
        opt.textContent = t;
        sel.appendChild(opt);
      });
    }

    function onTeamSelect(team) {
      selectedTeam = team;
      document.getElementById('team-select').value = team;
      renderMyTeamBanner();
      renderSchedule('mati');
      renderSchedule('tarda');
      renderStandings();
      renderRanking();
      renderCopes();
      renderMatches();
      if (team) window.scrollTo({ top: 0, behavior: 'smooth' });
    }

    function cupTagClass(cupName) {
      if (!cupName) return 'nguessan';
      if (cupName.includes('Ludovic')) return 'ludovic';
      if (cupName.includes('Blaž') || cupName.includes('Blaz')) return 'blaz';
      return 'nguessan';
    }

    function shortCupName(cupName) {
      if (!cupName) return '';
      if (cupName.includes('Ludovic')) return 'C. Ludovic (Or)';
      if (cupName.includes('Blaž') || cupName.includes('Blaz')) return 'C. Blaž Janc (Plata)';
      return "C. N'Guessan (Bronze)";
    }

    function renderMyTeamBanner() {
      const container = document.getElementById('my-team-container');
      if (!selectedTeam) {
        container.style.display = 'none';
        container.innerHTML = '';
        return;
      }

      let teamStanding = null, teamGroup = null;
      DATA.groups.forEach(g => {
        g.standings.forEach(s => {
          if (s.team === selectedTeam) { teamStanding = s; teamGroup = g; }
        });
      });

      const teamMatches = DATA.full_schedule.filter(m => m.home === selectedTeam || m.away === selectedTeam);

      container.style.display = 'block';
      container.innerHTML = `
        <div class="my-team-banner">
          <div class="my-team-header">
            <div>
              <div style="font-size:0.74rem; text-transform:uppercase; color:#cbd5e1; font-weight:700;">SEGUIMENT EN DIRECTE DE L'EQUIP</div>
              <div class="my-team-title">
                🤾‍♂️ ${selectedTeam}
                ${DATA.groups_started && teamStanding ? `<span class="cup-tag ${cupTagClass(teamStanding.cup)}">${teamStanding.cup}</span>` : ''}
              </div>
            </div>
            <button class="btn-action" onclick="onTeamSelect('')">✕ Veure tots els equips</button>
          </div>
          ${teamStanding ? `
          <div class="stats-row">
            <div class="stat-box"><div class="lbl">Grup</div><div class="val" style="font-size:0.95rem;">${teamGroup.name}</div></div>
            <div class="stat-box"><div class="lbl">Posició</div><div class="val gold">${DATA.groups_started ? teamStanding.pos + 'è' : '—'}</div></div>
            <div class="stat-box"><div class="lbl">Punts</div><div class="val gold">${teamStanding.pts} pts</div></div>
            <div class="stat-box"><div class="lbl">Balanç (G-E-P)</div><div class="val">${teamStanding.pg}-${teamStanding.pe}-${teamStanding.pp}</div></div>
            <div class="stat-box"><div class="lbl">Gols (GF / GC)</div><div class="val">${teamStanding.gf} / ${teamStanding.gc} (${teamStanding.dg > 0 ? '+'+teamStanding.dg : teamStanding.dg})</div></div>
          </div>` : ''}
          <div style="font-size:0.82rem; font-weight:800; text-transform:uppercase; color:var(--fcb-gold); margin-bottom:10px;">
            📅 Horari i pistes de ${selectedTeam} (${teamMatches.length} partits)
          </div>
          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(300px, 1fr)); gap:10px;">
            ${teamMatches.map(m => renderMatchRow(m, true)).join('')}
          </div>
        </div>
      `;
    }

    function renderMatchRow(m, showBadge = true) {
      const played = m.gh !== null && m.ga !== null;
      const homeWon = played && m.gh > m.ga;
      const awayWon = played && m.ga > m.gh;
      const isSelected = selectedTeam && (m.home === selectedTeam || m.away === selectedTeam);
      const label = m.badge || m.group_short || (m.round ? `${m.code} · ${m.round}` : '');

      return `
        <div class="match-item ${isSelected ? 'highlight-team' : ''}">
          <div class="match-meta">
            <span>🕒 <strong>${m.time}h</strong>${showBadge && label ? ' · ' + label : ''}</span>
            <span class="court-badge">📍 ${m.court}</span>
          </div>
          <div class="team-home ${homeWon ? 'winner-name' : ''}">${m.home}</div>
          <div class="score-pill ${played ? 'played' : ''}">${played ? `${m.gh} - ${m.ga}` : 'vs'}</div>
          <div class="team-away ${awayWon ? 'winner-name' : ''}">${m.away}</div>
        </div>
      `;
    }

    function renderCourtFilters(period) {
      const bar = document.getElementById('court-filter-bar-' + period);
      const activeCourt = period === 'mati' ? selectedCourtMati : selectedCourtTarda;
      const activeStatus = period === 'mati' ? selectedStatusMati : selectedStatusTarda;
      const courts = ['ALL', 'Pista Handbol', 'Pista Bàsquet', 'Pista Futsal', 'Pista Sant Joan Despí'];
      const statuses = [
        { id: 'ALL', label: 'Tots' },
        { id: 'PENDING', label: '⏳ Pendents' },
        { id: 'PLAYED', label: '✅ Jugats' }
      ];
      bar.innerHTML =
        courts.map(c => `
          <button class="chip ${activeCourt === c ? 'active' : ''}" onclick="setCourtFilter('${period}','${c}')">
            ${c === 'ALL' ? '🏟️ Les 4 Pistes' : '📍 ' + c}
          </button>
        `).join('') +
        '<span style="width:1px;height:20px;background:var(--border);margin:0 4px;"></span>' +
        statuses.map(st => `
          <button class="chip ${activeStatus === st.id ? 'active' : ''}" onclick="setStatusFilter('${period}','${st.id}')">
            ${st.label}
          </button>
        `).join('');
    }

    function setCourtFilter(period, c) {
      if (period === 'mati') selectedCourtMati = c; else selectedCourtTarda = c;
      renderCourtFilters(period);
      renderSchedule(period);
    }
    function setStatusFilter(period, s) {
      if (period === 'mati') selectedStatusMati = s; else selectedStatusTarda = s;
      renderCourtFilters(period);
      renderSchedule(period);
    }

    function renderSchedule(period) {
      const container = document.getElementById('schedule-container-' + period);
      const activeCourt = period === 'mati' ? selectedCourtMati : selectedCourtTarda;
      const activeStatus = period === 'mati' ? selectedStatusMati : selectedStatusTarda;

      let list = DATA.full_schedule.filter(m => {
        const isMorning = m.phase === 'Fase de Grups';
        if (period === 'mati' && !isMorning) return false;
        if (period === 'tarda' && isMorning) return false;
        if (activeCourt !== 'ALL' && m.court !== activeCourt) return false;
        const played = m.gh !== null && m.ga !== null;
        if (activeStatus === 'PENDING' && played) return false;
        if (activeStatus === 'PLAYED' && !played) return false;
        return true;
      });

      if (list.length === 0) {
        container.innerHTML = '<div class="card" style="padding:28px;text-align:center;color:var(--text-muted);">No hi ha cap partit amb aquest filtre ara mateix.</div>';
        return;
      }

      const byTime = {};
      const times = [];
      list.forEach(m => {
        if (!byTime[m.time]) { byTime[m.time] = []; times.push(m.time); }
        byTime[m.time].push(m);
      });

      let html = '';
      times.forEach(t => {
        const slotMatches = byTime[t];
        const phaseLbl = period === 'mati' ? 'Fase de Grups (Matí)' : 'Fase Final · Eliminatòries (Tarda)';
        html += `
          <div class="timeslot-card">
            <div class="timeslot-header">
              <span>🕒 ${t}h</span>
              <span style="font-size:0.75rem;color:var(--text-muted);font-weight:600;">${phaseLbl} · ${slotMatches.length} ${slotMatches.length === 1 ? 'pista' : 'pistes'}</span>
            </div>
            <div class="timeslot-grid">
              ${slotMatches.map(m => renderMatchRow(m, true)).join('')}
            </div>
          </div>
        `;
      });

      if (period === 'mati') {
        html += `
          <div class="info-banner" style="background:rgba(237,187,0,0.14);border-color:rgba(237,187,0,0.45);color:#fef08a;">
            <span>🍽️ <strong>14:50h – 15:30h:</strong> Descans i dinar dels equips</span>
            <span>📸 <strong>15:30h – 16:00h:</strong> Foto conjunta + Sorteig Samarreta Oficial 1r Equip (Pista Handbol)</span>
          </div>
        `;
      } else {
        html += `
          <div class="info-banner" style="background:rgba(237,187,0,0.14);border-color:rgba(237,187,0,0.45);color:#fef08a;">
            <span>🏅 <strong>19:00h:</strong> Entrega de Premis i Cloenda del Torneig de Nadal FCB 2026 (Pista Handbol)</span>
          </div>
        `;
      }
      container.innerHTML = html;
    }

    function renderStandings() {
      const grid = document.getElementById('standings-grid');
      grid.innerHTML = DATA.groups.map(g => {
        const rows = g.standings.map(s => {
          const cClass = cupTagClass(s.cup);
          const posClass = cClass === 'ludovic' ? 'pos-ludovic' : (cClass === 'blaz' ? 'pos-blaz' : 'pos-nguessan');
          const isSelected = s.team === selectedTeam;
          return `
            <tr class="${isSelected ? 'highlight-team' : ''}" onclick="onTeamSelect('${s.team.replace(/'/g, "\\'")}')">
              <td><span class="pos-badge ${posClass}">${s.pos}</span></td>
              <td class="team-col">
                <strong>${s.team}</strong>
                ${DATA.groups_started ? `<span class="cup-tag ${cClass}">${shortCupName(s.cup)}</span>` : ''}
              </td>
              <td>${s.pj}</td><td class="hide-mobile">${s.pg}</td><td class="hide-mobile">${s.pe}</td><td class="hide-mobile">${s.pp}</td>
              <td class="hide-mobile">${s.gf}:${s.gc}</td><td>${s.dg > 0 ? '+'+s.dg : s.dg}</td>
              <td class="pts-cell">${s.pts}</td>
            </tr>
          `;
        }).join('');

        return `
          <div class="card">
            <div class="card-header">
              <h3><span class="group-dot" style="background:${g.color}"></span> ${g.name}</h3>
              <span style="font-size:0.74rem; color:var(--text-muted);">6 equips</span>
            </div>
            <div class="card-sub">🕒 ${g.info}</div>
            <div class="table-wrap">
              <table class="standings">
                <thead>
                  <tr><th>#</th><th class="team-col">Equip</th><th>PJ</th><th class="hide-mobile">G</th><th class="hide-mobile">E</th><th class="hide-mobile">P</th><th class="hide-mobile">Gols</th><th>DG</th><th>PTS</th></tr>
                </thead>
                <tbody>${rows}</tbody>
              </table>
            </div>
          </div>
        `;
      }).join('');
    }

    function renderCopes() {
      const container = document.getElementById('copes-container');

      function buildKO(title, subtitle, matches, cssClass) {
        const roundsOrder = [];
        const byRound = {};
        matches.forEach(m => {
          if (!byRound[m.round]) { byRound[m.round] = []; roundsOrder.push(m.round); }
          byRound[m.round].push(m);
        });
        const finalMatch = matches.find(m => m.round.toUpperCase() === 'FINAL');
        const champion = finalMatch && finalMatch.winner ? finalMatch.winner : 'Per decidir (18:45h)';

        return `
          <div class="bracket-section">
            <div class="cup-banner ${cssClass}">
              <div>
                <h2 style="font-size:1.3rem; font-weight:900; text-transform:uppercase;">🏆 ${title}</h2>
                <div style="font-size:0.81rem; opacity:0.9; margin-top:2px;">${subtitle}</div>
              </div>
              <div class="champion-box">
                <span style="font-size:1.35rem;">🥇</span>
                <div>
                  <div style="font-size:0.66rem; text-transform:uppercase; color:var(--fcb-gold); font-weight:700;">Campió</div>
                  <div style="font-size:0.96rem; font-weight:900;">${champion}</div>
                </div>
              </div>
            </div>
            <div class="bracket-grid">
              ${roundsOrder.map(rName => `
                <div class="round-col">
                  <div class="round-title"><span>${rName}</span><span>${byRound[rName].length}</span></div>
                  <div style="display:flex; flex-direction:column; gap:10px;">
                    ${byRound[rName].map(m => renderMatchRow(m, true)).join('')}
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        `;
      }

      function buildMiniTable(title, standings) {
        return `
          <div class="card" style="margin-top:10px;">
            <div class="card-header" style="padding:10px 14px;"><h3 style="font-size:0.84rem;">${title}</h3></div>
            <div class="table-wrap">
              <table class="standings">
                <thead><tr><th>#</th><th class="team-col">Equip</th><th>PJ</th><th>DG</th><th>PTS</th></tr></thead>
                <tbody>
                  ${standings.map(s => `
                    <tr>
                      <td><span class="pos-badge ${s.pos === 1 ? 'pos-ludovic' : 'pos-nguessan'}">${s.pos}</span></td>
                      <td class="team-col"><strong>${s.team}</strong></td>
                      <td>${s.pj}</td><td>${s.dg > 0 ? '+'+s.dg : s.dg}</td><td class="pts-cell">${s.pts}</td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          </div>
        `;
      }

      const ng = DATA.copa_nguessan;
      const ngChamp = ng.final && ng.final.winner ? ng.final.winner : 'Per decidir (18:00h)';
      const nguessanHtml = `
        <div class="bracket-section">
          <div class="cup-banner nguessan">
            <div>
              <h2 style="font-size:1.3rem; font-weight:900; text-transform:uppercase;">🏆 Copa Timothey N'Guessan (Bronze)</h2>
              <div style="font-size:0.81rem; opacity:0.9; margin-top:2px;">6 Equips (els 6 Sisens de Grup) · 2 Triangulars + Final · Pista Sant Joan Despí (16:30h – 18:15h)</div>
            </div>
            <div class="champion-box">
              <span style="font-size:1.35rem;">🥉</span>
              <div>
                <div style="font-size:0.66rem; text-transform:uppercase; color:var(--fcb-gold); font-weight:700;">Campió</div>
                <div style="font-size:0.96rem; font-weight:900;">${ngChamp}</div>
              </div>
            </div>
          </div>
          <div class="bracket-grid">
            <div class="round-col">
              <div class="round-title"><span>Triangular 1 (6ns A-B-C)</span><span>3 partits</span></div>
              <div style="display:flex; flex-direction:column; gap:10px;">
                ${ng.t1_matches.map(m => renderMatchRow(m, true)).join('')}
              </div>
              ${buildMiniTable('Classificació Triangular 1', ng.t1_standings)}
            </div>
            <div class="round-col">
              <div class="round-title"><span>Triangular 2 (6ns D-E-F)</span><span>3 partits</span></div>
              <div style="display:flex; flex-direction:column; gap:10px;">
                ${ng.t2_matches.map(m => renderMatchRow(m, true)).join('')}
              </div>
              ${buildMiniTable('Classificació Triangular 2', ng.t2_standings)}
            </div>
            <div class="round-col">
              <div class="round-title"><span>Final Copa N'Guessan</span><span>18:00h</span></div>
              ${renderMatchRow(ng.final, true)}
            </div>
          </div>
        </div>
      `;

      const ludovicHtml = buildKO(
        'Copa Ludovic Fabregas (Or)',
        '14 Equips · 6 Primers + 6 Segons + 2 Millors Tercers (Els 2 millors 1rs passen directes a Quarts)',
        DATA.copa_ludovic,
        'ludovic'
      );
      const blazHtml = buildKO(
        'Copa Blaž Janc (Plata)',
        '16 Equips · 4 Pitjors Tercers + 6 Quarts + 6 Cinquens de Grup',
        DATA.copa_blaz,
        'blaz'
      );

      if (selectedCupView === 'LUDOVIC') container.innerHTML = ludovicHtml;
      else if (selectedCupView === 'BLAZ') container.innerHTML = blazHtml;
      else if (selectedCupView === 'NGUESSAN') container.innerHTML = nguessanHtml;
      else container.innerHTML = ludovicHtml + blazHtml + nguessanHtml;
    }

    function renderRankingFilters() {
      const bar = document.getElementById('ranking-filter-bar');
      const filters = [
        { id: 'ALL', label: '🏟️ Tots els 36 equips' },
        { id: 'LUDOVIC', label: '🥇 Copa Ludovic Fabregas (#1–#14)' },
        { id: 'BLAZ', label: '🥈 Copa Blaž Janc (#15–#30)' },
        { id: 'NGUESSAN', label: "🥉 Copa Timothey N'Guessan (#31–#36)" },
        { id: 'THIRDS', label: '🔥 Lluita pels 3rs (#13–#18)' }
      ];
      bar.innerHTML = filters.map(f => `
        <button class="chip ${selectedRankingFilter === f.id ? 'active' : ''}" onclick="setRankingFilter('${f.id}')">${f.label}</button>
      `).join('');
    }

    function setRankingFilter(fId) {
      selectedRankingFilter = fId;
      renderRankingFilters();
      renderRanking();
    }

    function posOrdinal(p) {
      return p === 1 ? '1r' : (p === 2 ? '2n' : (p === 3 ? '3r' : (p === 4 ? '4t' : p + 'è')));
    }

    function renderRanking() {
      const container = document.getElementById('ranking-container');
      let list = DATA.ranking_36.filter(r => {
        if (selectedRankingFilter === 'LUDOVIC') return r.rank <= 14;
        if (selectedRankingFilter === 'BLAZ') return r.rank >= 15 && r.rank <= 30;
        if (selectedRankingFilter === 'NGUESSAN') return r.rank >= 31;
        if (selectedRankingFilter === 'THIRDS') return r.pos === 3;
        return true;
      });

      let rowsHtml = '';
      let lastCup = '';
      list.forEach(r => {
        const cClass = cupTagClass(r.cup);
        const posClass = cClass === 'ludovic' ? 'pos-ludovic' : (cClass === 'blaz' ? 'pos-blaz' : 'pos-nguessan');
        if (r.cup !== lastCup) {
          lastCup = r.cup;
          let bannerTxt = '';
          if (cClass === 'ludovic') bannerTxt = '🥇 COPA LUDOVIC FABREGAS (OR · 14 Equips: 6 Primers + 6 Segons + 2 Millors Tercers)';
          else if (cClass === 'blaz') bannerTxt = '🥈 COPA BLAŽ JANC (PLATA · 16 Equips: 4 Pitjors Tercers + 6 Quarts + 6 Cinquens)';
          else bannerTxt = "🥉 COPA TIMOTHEY N'GUESSAN (BRONZE · 6 Equips: 6 Sisens · Pista Sant Joan Despí)";
          rowsHtml += `<tr class="cup-divider-row ${cClass}"><td colspan="11">${bannerTxt}</td></tr>`;
        }
        const isSelected = r.team === selectedTeam;
        const exemptBadge = r.rank <= 2 ? '<span class="exempt-tag">⭐ Exempt Vuitens (Directe a Quarts)</span>' : '';
        const thirdBadge = (r.pos === 3 && r.rank <= 14) ? '<span class="exempt-tag" style="background:rgba(237,187,0,0.2);color:var(--fcb-gold);border-color:rgba(237,187,0,0.5);">Millor 3r ➔ Or</span>' : '';
        rowsHtml += `
          <tr class="${isSelected ? 'highlight-team' : ''}" onclick="onTeamSelect('${r.team.replace(/'/g, "\\'")}')">
            <td><span class="pos-badge ${posClass}">${r.rank}</span></td>
            <td class="team-col">
              <strong>${r.team}</strong>
              ${exemptBadge}${thirdBadge}
            </td>
            <td><span class="court-badge">${r.group_short}</span></td>
            <td class="hide-mobile"><strong>${posOrdinal(r.pos)}</strong></td>
            <td><span class="cup-tag ${cClass}">${shortCupName(r.cup)}</span></td>
            <td class="hide-mobile">${r.pj}</td>
            <td class="hide-mobile">${r.pg}</td>
            <td class="hide-mobile">${r.pe}</td>
            <td class="hide-mobile">${r.pp}</td>
            <td class="hide-mobile">${r.gf}:${r.gc} (${r.dg > 0 ? '+'+r.dg : r.dg})</td>
            <td class="pts-cell">${r.pts}</td>
          </tr>
        `;
      });

      container.innerHTML = `
        <div class="card">
          <div class="card-header">
            <h3>🥇 Rànquing General · Classificació per a les 3 Copes</h3>
            <span style="font-size:0.75rem;color:var(--text-muted);">${list.length} equips mostrats · Toca un equip per veure els seus partits</span>
          </div>
          <div class="table-wrap">
            <table class="standings">
              <thead>
                <tr>
                  <th>#</th>
                  <th class="team-col">Equip</th>
                  <th>Grup</th>
                  <th class="hide-mobile">Pos. Grup</th>
                  <th>Copa Tarda</th>
                  <th class="hide-mobile">PJ</th>
                  <th class="hide-mobile">G</th>
                  <th class="hide-mobile">E</th>
                  <th class="hide-mobile">P</th>
                  <th class="hide-mobile">Gols (DG)</th>
                  <th>PTS</th>
                </tr>
              </thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
        </div>
      `;
    }

    function renderMatchesFilter() {
      const bar = document.getElementById('matches-filter-bar');
      const filters = [
        { id: 'ALL', label: 'Tots els Grups (90 partits)' },
        ...DATA.groups.map(g => ({ id: g.id, label: g.name }))
      ];
      bar.innerHTML = filters.map(f => `
        <button class="chip ${selectedGroupFilter === f.id ? 'active' : ''}" onclick="setGroupFilter('${f.id}')">${f.label}</button>
      `).join('');
    }

    function setGroupFilter(fId) { selectedGroupFilter = fId; renderMatchesFilter(); renderMatches(); }

    function renderMatches() {
      const container = document.getElementById('matches-container');
      const groupsToShow = selectedGroupFilter === 'ALL'
        ? DATA.groups
        : DATA.groups.filter(g => g.id === selectedGroupFilter);

      container.innerHTML = groupsToShow.map(g => `
        <div class="card">
          <div class="card-header">
            <h3><span class="group-dot" style="background:${g.color}"></span> ${g.name}</h3>
            <span style="font-size:0.74rem; color:var(--text-muted);">${g.matches.length} partits</span>
          </div>
          <div class="card-sub">🕒 ${g.info}</div>
          <div class="matches-list">${g.matches.map(m => renderMatchRow(m, false)).join('')}</div>
        </div>
      `).join('');
    }

    function switchPeriod(period) {
      currentPeriod = period;
      document.getElementById('period-mati').classList.toggle('active', period === 'mati');
      document.getElementById('period-tarda').classList.toggle('active', period === 'tarda');
      document.getElementById('subtabs-mati').style.display = period === 'mati' ? 'flex' : 'none';
      document.getElementById('subtabs-tarda').style.display = period === 'tarda' ? 'flex' : 'none';
      switchTab(period === 'mati' ? currentMatiTab : currentTardaTab);
    }

    function switchTab(tabId) {
      const tardaTabs = ['copa-ludovic', 'copa-blaz', 'copa-nguessan', 'copa-totes', 'horari-tarda'];
      const isTarda = tardaTabs.includes(tabId);
      if (isTarda) currentTardaTab = tabId; else currentMatiTab = tabId;

      if ((isTarda && currentPeriod !== 'tarda') || (!isTarda && currentPeriod !== 'mati')) {
        currentPeriod = isTarda ? 'tarda' : 'mati';
        document.getElementById('period-mati').classList.toggle('active', !isTarda);
        document.getElementById('period-tarda').classList.toggle('active', isTarda);
        document.getElementById('subtabs-mati').style.display = isTarda ? 'none' : 'flex';
        document.getElementById('subtabs-tarda').style.display = isTarda ? 'flex' : 'none';
      }

      document.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === tabId));

      let sectionId = 'tab-' + tabId;
      if (tabId === 'copa-ludovic') { selectedCupView = 'LUDOVIC'; sectionId = 'tab-copes'; renderCopes(); }
      else if (tabId === 'copa-blaz') { selectedCupView = 'BLAZ'; sectionId = 'tab-copes'; renderCopes(); }
      else if (tabId === 'copa-nguessan') { selectedCupView = 'NGUESSAN'; sectionId = 'tab-copes'; renderCopes(); }
      else if (tabId === 'copa-totes') { selectedCupView = 'ALL'; sectionId = 'tab-copes'; renderCopes(); }

      document.querySelectorAll('.tab-section').forEach(s => {
        s.style.display = s.id === sectionId ? 'block' : 'none';
      });
    }

    function toggleTVMode() {
      const btn = document.getElementById('tv-mode-btn');
      if (tvInterval) {
        clearInterval(tvInterval); tvInterval = null;
        btn.classList.remove('active'); btn.textContent = '📺 Mode TV';
      } else {
        btn.classList.add('active'); btn.textContent = '⏹️ Aturar TV';
        const tabs = ['horari-mati', 'classificacio', 'ranquing', 'copa-ludovic', 'copa-blaz', 'copa-nguessan', 'horari-tarda'];
        let i = 0;
        tvInterval = setInterval(() => { i = (i + 1) % tabs.length; switchTab(tabs[i]); }, 10000);
      }
    }

    window.addEventListener('scroll', () => {
      const btn = document.getElementById('scroll-top-btn');
      if (btn) btn.classList.toggle('show', window.scrollY > 280);
    }, { passive: true });

    init();
  </script>
</body>
</html>
"""

def build_html():
    raw_data = parse_xlsx(EXCEL_FILE)
    tournament_data = extract_tournament_data(raw_data)
    json_str = json.dumps(tournament_data, ensure_ascii=False)
    html_content = HTML_TEMPLATE.replace('__JSON_DATA_PLACEHOLDER__', json_str)
    with open(HTML_FILE, 'w', encoding='utf-8') as f:
        f.write(html_content)
    with open('index.html', 'w', encoding='utf-8') as f:
        f.write(html_content)
    print(f"OK! Generats '{HTML_FILE}' i 'index.html' ({len(tournament_data['teams'])} equips, {tournament_data['total_morning']} partits grups, 3 Copes).")

if __name__ == '__main__':
    build_html()
