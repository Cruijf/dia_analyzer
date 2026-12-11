# -*- coding: utf-8 -*-
"""2026.12.9 동력차승무원 근무기준 합의(잠정) 점검
 1항  자소속(승무사업소 소재지)에 23~05시 도착·출발하는 야간 승무사업 → 연속 휴양(휴게+승계, 준비·정리 제외) 5시간 이상
 2항  종료 정리 15분(입고정리 20분) — 승무율 계산식 end_fix 로 반영(excel_rate_analyzer.dia_vars)
 + 조합 자료(자소속 휴양 5시간 미만 / 종료 시 입고정리 목록) 대조
"""
import collections, datetime, re
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import excel_rate_analyzer as an

REST = ('휴게', '승계')
STANDBY = ('비상', '휴게', '승계')          # 다이아 끝에 붙는 대기 — '종료 시' 판단에서 제외
CLEAN = ('정리', '편승정리', '입고정리')


def spans(d):
    """행 → (행, 시작분, 끝분) — 자정을 넘기면 1440을 더해 이어지게"""
    out, prev = [], None
    for x in d['rows']:
        s, e = x['s'], x['e']
        if s is None or e is None: continue
        if prev is not None:
            while s < prev - 600: s += 1440
        while e < s: e += 1440
        out.append((x, s, e)); prev = e
    return out


def home_suggest(dias):
    """소속별 소재지 역 추정: 다이아가 시작하는 역(첫 역)과 끝나는 역(마지막 역) 중 많이 나오는 역"""
    by = collections.defaultdict(collections.Counter)
    for d in dias:
        rows = [x for x in d['rows'] if x['from'] or x['to']]
        if not rows: continue
        c = by[d['office']]
        c[rows[0]['from'] or rows[0]['to']] += 1; c[rows[-1]['to'] or rows[-1]['from']] += 1
    out = {}
    for o in dict.fromkeys(d['office'] for d in dias):
        c = by[o]
        out[o] = [k for k, v in c.most_common(3) if v >= max(c.values()) * 0.3] if c else []
    return out


def is_shunter(d):
    """입환기 다이아: 입환이 있고, 운전 구간이 모두 단행·회송(영문 접두 열차번호)뿐 — 실제 열차(숫자 열차번호) 운전 없음
    (2018 동력차승무원 근무기준: 야간 휴양 규정에서 입환기 제외)"""
    rows = d['rows']
    if not any(x['cat'] == '입환' for x in rows): return False
    return not any(x['cat'] == '운전' and re.fullmatch(r'\d+', str(x['train'] or '').strip()) for x in rows)


def _in(t, w0, w1):
    m = t % 1440
    return (w0 <= m < w1) if w0 < w1 else (m >= w0 or m < w1)


def night_rest(d, homes, w0=23 * 60, w1=5 * 60, need=300, trig=('운전',), excl_shunt=True):
    """→ None(대상 아님) 또는 dict(status, rest, s, e, trains, note)"""
    homes = set(homes); sp = spans(d)
    hits = [x for x, s, e in sp if x['cat'] in trig and ((x['to'] in homes and _in(e, w0, w1)) or (x['from'] in homes and _in(s, w0, w1)))]
    if not hits: return None
    if excl_shunt and is_shunter(d):
        return {'status': '제외', 'rest': None, 's': None, 'e': None, 'trains': ' '.join(dict.fromkeys(str(x['train']) for x in hits if x['train'])),
                'note': '입환기 다이아(입환·단행/회송만 운전) — 2018 근무기준에 따라 제외'}
    blocks, i = [], 0
    while i < len(sp):
        if sp[i][0]['cat'] not in REST: i += 1; continue
        j = i
        while j + 1 < len(sp) and sp[j + 1][0]['cat'] in REST and sp[j + 1][1] == sp[j][2]: j += 1
        st = next((y['to'] for y, _a, _b in reversed(sp[:i]) if y['to']), None)
        if st is None: st = next((y['from'] for y, _a, _b in sp[j + 1:] if y['from']), None)
        s0, e0 = sp[i][1], sp[j][2]
        more = any(y['cat'] not in STANDBY + CLEAN for y, _a, _b in sp[j + 1:])   # 휴양 뒤 근무가 없으면(대기만 남음) 사업 종료로 봄
        if more and st in homes and any(_in(t, w0, w1) for t in range(s0, e0, 5)): blocks.append((e0 - s0, s0, e0))
        i = j + 1
    trains = ' '.join(dict.fromkeys(str(x['train']) for x in hits if x['train']))
    if not blocks:
        return {'status': '해당없음', 'rest': None, 's': None, 'e': None, 'trains': trains, 'note': '야간 시간대에 자소속 휴양 구간 없음(사업 시작·종료)'}
    r, s0, e0 = max(blocks)
    return {'status': '미달' if r < need else '양호', 'rest': r, 's': s0 % 1440, 'e': e0 % 1440, 'trains': trains, 'note': ''}


def end_clean(d):
    """다이아 끝(대기 제외)의 정리 종류: '입고정리' / '정리' / '편승정리' / None"""
    rows = [x for x in d['rows'] if x.get('dur')]
    while rows and rows[-1]['cat'] in STANDBY: rows.pop()
    return rows[-1]['cat'] if rows and rows[-1]['cat'] in CLEAN else None


def run(dias, homes, w0=23 * 60, w1=5 * 60, need=300, excl_shunt=True):
    night, endc = [], []
    for d in dias:
        r = night_rest(d, homes.get(d['office'], []), w0, w1, need, excl_shunt=excl_shunt)
        if r: night.append({'office': d['office'], 'id': str(d['id']), 'crew': d['crew'], 'days': an.days_text(d.get('days')), **r})
        c = end_clean(d)
        if c: endc.append({'office': d['office'], 'id': str(d['id']), 'crew': d['crew'], 'days': an.days_text(d.get('days')), 'cat': c})
    return night, endc


# ---------------- 조합 자료 대조 ----------------
def read_union(path):
    """조합 양식(구분·사업소·운용일·승무사업[·휴양시간]) → {'night': {(사업소,다이아): 분}, 'end': {(사업소,다이아)}}"""
    wb = openpyxl.load_workbook(path, data_only=True); out = {'night': {}, 'end': {}}
    for ws in wb.worksheets:
        kind = 'night' if ('야간' in ws.title or '휴양' in ws.title) else ('end' if '입고' in ws.title else None)
        if kind is None:
            t = str(ws.cell(1, 1).value or '')
            kind = 'night' if '휴양' in t else ('end' if '입고' in t else None)
        if kind is None: continue
        hdr, cols = None, {}
        for r in range(1, min(ws.max_row, 10) + 1):
            vals = [str(ws.cell(r, c).value or '').strip() for c in range(1, ws.max_column + 1)]
            if '사업소' in vals and any('승무사업' == v or '다이아' in v for v in vals):
                hdr = r; cols = {v: i + 1 for i, v in enumerate(vals)}; break
        if not hdr: continue
        co = cols['사업소']; cd = cols.get('승무사업') or next(i for v, i in cols.items() if '다이아' in v)
        cr = next((i for v, i in cols.items() if '휴양' in v), None); cy = cols.get('운용일')
        cur = None
        for r in range(hdr + 1, ws.max_row + 1):
            o = ws.cell(r, co).value
            if o not in (None, ''): cur = str(o).strip()
            dv = ws.cell(r, cd).value
            if dv in (None, '', '-') or not cur or cur == '없음': continue
            k = (cur, str(dv).strip())
            if kind == 'night':
                v = ws.cell(r, cr).value if cr else None
                m = v.hour * 60 + v.minute if isinstance(v, (datetime.time, datetime.datetime)) else (round(v * 1440) if isinstance(v, (int, float)) else None)
                out['night'][k] = m
            else: out['end'][k] = str(ws.cell(r, cy).value or '') if cy else ''
    return out


def compare(dias, night, endc, U):
    have = {(d['office'], str(d['id'])) for d in dias}; offices = set(d['office'] for d in dias)
    pn = {(r['office'], r['id']): r['rest'] for r in night if r['status'] == '미달'}
    pe = {(r['office'], r['id']) for r in endc if r['cat'] == '입고정리'}
    allr = {(r['office'], r['id']): r for r in night}

    def one(uset, pset, label):
        rows = []
        for o in sorted(offices):
            u = {k for k in uset if k[0] == o}; p = {k for k in pset if k[0] == o}
            if not u and not p: continue
            miss = sorted(k[1] for k in u - have)
            rows.append({'office': o, 'union': len(u), 'prog': len(p), 'both': len(u & p),
                         'u_only': [{'id': k[1], 'why': _why(k, allr, label)} for k in sorted((u & have) - p)],
                         'p_only': [k[1] for k in sorted(p - u)], 'missing': miss})
        return rows
    others = sorted({k[0] for k in list(U['night']) + list(U['end'])} - offices)
    diffs = [{'office': k[0], 'id': k[1], 'union': v, 'prog': pn[k]} for k, v in U['night'].items() if k in pn and v is not None and v != pn[k]]
    return {'night': one(set(U['night']), set(pn), 'night'), 'end': one(set(U['end']), pe, 'end'), 'others': others, 'diffs': diffs}


def _why(k, allr, label):
    if label != 'night': return ''
    r = allr.get(k)
    if r and r['status'] == '제외': return r['note']
    if not r: return '프로그램 기준 대상 아님(자소속 23~05시 운전 도착·출발 없음 — 소재지 역 설정 확인)'
    if r['status'] == '양호': return f"프로그램 휴양 {an.fmt(r['rest'])} (5시간 이상)"
    return r['note']


# ---------------- 엑셀 저장(조합 양식) ----------------
def export(path, night, endc, kind_of=None):
    wb = openpyxl.Workbook(); hf = PatternFill('solid', fgColor='2F5496'); hfont = Font(bold=True, color='FFFFFF')
    red = Font(bold=True, color='C00000'); ctr = Alignment(horizontal='center', vertical='center')

    def sheet(ws, title, heads, rows, widths):
        ws.cell(1, 1, title).font = Font(bold=True, size=13)
        for j, h in enumerate(heads, 1):
            c = ws.cell(2, j, h); c.fill, c.font, c.alignment = hf, hfont, ctr
        for i, r in enumerate(rows, 3):
            for j, v in enumerate(r, 1): ws.cell(i, j, v).alignment = ctr
        for j, w in enumerate(widths, 1): ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
        ws.freeze_panes = 'A3'
    ws = wb.active; ws.title = '자소속 야간승무사업'
    bad = sorted([r for r in night if r['status'] == '미달'], key=lambda r: (r['office'], r['rest']))
    sheet(ws, '1. 자소속 야간 승무사업 휴양시간 5시간 미만 사업(23시~05시)', ['사업소', '승무구분', '운용일', '승무사업', '휴양시간(휴게+승계)', '휴양 시작', '휴양 끝', '해당 열차'],
          [[r['office'], r['crew'], r['days'], r['id'], an.fmt(r['rest']), an.fmt(r['s']), an.fmt(r['e']), r['trains']] for r in bad], [14, 10, 16, 12, 18, 10, 10, 24])
    for i in range(3, 3 + len(bad)): ws.cell(i, 5).font = red
    ws = wb.create_sheet('야간승무사업 전체')
    sheet(ws, '자소속 야간 승무사업 전체 (판정 포함)', ['사업소', '승무구분', '운용일', '승무사업', '판정', '휴양시간', '휴양 시작', '휴양 끝', '해당 열차', '비고'],
          [[r['office'], r['crew'], r['days'], r['id'], r['status'], an.fmt(r['rest']) if r['rest'] is not None else '-', an.fmt(r['s']) if r['s'] is not None else '-',
            an.fmt(r['e']) if r['e'] is not None else '-', r['trains'], r['note']] for r in night], [14, 10, 16, 12, 10, 10, 10, 10, 24, 40])
    ws = wb.create_sheet('자소속 종료 시 입고정리')
    sheet(ws, '2. 자소속 입고정리 종료 승무사업', ['사업소', '승무구분', '운용일', '승무사업'],
          [[r['office'], r['crew'], r['days'], r['id']] for r in endc if r['cat'] == '입고정리'], [14, 10, 16, 12])
    wb.save(path)
