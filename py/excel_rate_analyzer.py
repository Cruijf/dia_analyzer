# -*- coding: utf-8 -*-
"""[웹용] 승무다이아 엑셀 → 요소별 시간 분류 → 사용자 계산식(승무율 등) 분석 핵심 로직
PC 프로그램(v1.11.0)의 excel_rate_analyzer.py 에서 화면(tkinter) 부분만 빼고 계산·엑셀 내보내기 코드를 그대로 옮긴 파일.
※ PC용 원본 파일로 바꿔 넣어도 동작합니다(웹에서는 tkinter 를 빈 모듈로 대신 채움).
"""
from copy import copy
import ast, collections, datetime, json, os, re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment
import math

# ---------------- 기본 설정 ----------------
BASE_CATS = ['출고준비', '출고운전', '출발감시', '운전', '야간', '입환', '감시', '정리', '휴게', '승계',
             '준비', '편승준비', '편승', '편승정리', '입고운전', '입고정리', '비상', '도보']
DERIVED = ['야간']
SPECIALS = ['구속시간', '사업시간', '출고횟수']
DEFAULT_TIERS = {'cuts': [50, 90], 'counts': [1, 2, 3]}
CREW_ORDER = ['1인승', '2인승', '혼합승']
COMBO = '2인승+혼합승'; COMBO_CREWS = ('2인승', '혼합승')


def in_group(d, lab):
    return lab == '전체' or (d['crew'] in COMBO_CREWS if lab == COMBO else d['crew'] == lab)


def crew_labels(crews):
    return list(crews) + ([COMBO] if any(c in COMBO_CREWS for c in crews) else [])


DEFAULT_FORMULAS = [
    {'name': '승무율', 'expr': '(운전+입환+감시*0.5+편승*0.5)/사업시간*100',
     'limit': '1인승=50,혼합승=55,2인승=55'},
    {'name': '구속율', 'expr': '구속시간/사업시간*100', 'limit': '115'},
]
BOUND_MIN, BOUND_MAX, BOUND_CAUTION, SOLO_DRIVE_MAX = 8 * 60, 18 * 60, 16 * 60, 7 * 60


def _sortkey(s):
    mm = re.match(r'^(-?)(\d+):(\d\d)$', s)
    if mm: return (0, (-1 if mm[1] else 1) * (int(mm[2]) * 60 + int(mm[3])))
    try: return (0, float(s))
    except ValueError: return (1, s)


def fmt(m):
    return f"{int(m) // 60}:{int(m) % 60:02d}"


def to_min(v):
    if isinstance(v, (datetime.time, datetime.datetime)):
        return v.hour * 60 + v.minute
    if isinstance(v, str) and re.match(r'^\d{1,2}:\d{2}', v.strip()):
        h, m = v.strip().split(':')[:2]
        return int(h) * 60 + int(m[:2])
    return None


# ---------------- 엑셀 파싱 ----------------
REST_CATS = ('휴게', '승계')


def calc_night(rows, cats):
    """행별 야간(22:00~익일 06:00) 겹침 + 출퇴근 절대시각 + 야간 연속휴식."""
    night = {c: 0 for c in cats}; night['공백'] = 0; pieces = []; info = {'tail': 0, 'head': 0}
    spans, t, prev_e = [], None, None
    for x in rows:
        a = x['s'] if t is None else t + (x['s'] - prev_e) % 1440
        if t is not None and a > t: spans.append(('공백', t, a, {}))
        b = a + x['dur']; spans.append((x['cat'], a, b, x)); t, prev_e = b, x['e']
    for cat, a, b, x in spans:
        for k in (-1, 0, 1):
            lo, hi = max(a, k * 1440 + 1320), min(b, k * 1440 + 1800)
            if hi > lo:
                night[cat] += hi - lo
                if k == -1: info['head'] += hi - lo
                else: info['tail'] += hi - lo
                pieces.append({'no': x.get('no', ''), 'cat': cat, 'train': x.get('train', '-'), 'from': x.get('from', '-'),
                               'to': x.get('to', '-'), 's': lo % 1440, 'e': hi % 1440 if hi % 1440 else 1440, 'min': hi - lo})

    def best_rest(cset):
        blocks = []
        for cat, a, b, _ in spans:
            if cat in cset:
                if blocks and blocks[-1][1] == a: blocks[-1][1] = b
                else: blocks.append([a, b])
        best = (0, 0)
        for bs, be in blocks:
            nn = sum(max(0, min(be, k * 1440 + 1800) - max(bs, k * 1440 + 1320)) for k in (-1, 0, 1))
            if (nn, be - bs) > best: best = (nn, be - bs)
        return best[0], best[1] if best[0] else 0
    rn, rf = best_rest(REST_CATS); en, ef = best_rest(REST_CATS + ('비상',))
    info.update({'a0': spans[0][1], 'a1': t, 'rest_night': rn, 'rest_full': rf, 'rest_night_e': en, 'rest_full_e': ef})
    return night, pieces, info


FLAT_COLS = {'id': '다이아번호', 'cat': '구분', 's': '출발시각', 'e': '도착시각'}


def _find_flat_header(rows):
    for i, r in enumerate(rows[:10]):
        h = {str(v).strip(): j for j, v in enumerate(r) if v is not None}
        if all(c in h for c in FLAT_COLS.values()): return i, h
    return None


def parse_workbook(path, log=print):
    """① 블록 형식 / ② 평면 형식 자동 인식"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    dias, extra, dup, fmts = {}, [], 0, {'블록': 0, '평면': 0}

    def add(dia, no, cat, train, frm, to, s_, e_):
        if cat not in BASE_CATS and cat not in extra: extra.append(cat)
        dia['rows'].append({'no': no, 'cat': cat, 'train': train, 'from': frm, 'to': to, 's': s_, 'e': e_, 'dur': (e_ - s_) % 1440})
    for ws in wb.worksheets:
        if ws.title.startswith('야간'): continue
        all_rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        flat = _find_flat_header(all_rows)
        if flat:
            hi, h = flat; fmts['평면'] += 1; dc_name = next((c for c in DAY_HDR if c in h), None)
            g = lambda r, name: r[h[name]] if name in h and h[name] < len(r) else None
            cur_key = None; skipping = False
            for r in all_rows[hi + 1:]:
                did = g(r, '다이아번호'); cat = g(r, '구분'); s_, e_ = to_min(g(r, '출발시각')), to_min(g(r, '도착시각'))
                if did is None or not isinstance(cat, str) or s_ is None or e_ is None: continue
                did = str(did).strip(); key = (ws.title, did)
                if key != cur_key:
                    skipping = key in dias
                    dup += skipping; cur_key = key
                if skipping: continue
                if key not in dias:
                    cw = g(r, '승무구분')
                    dias[key] = {'office': ws.title, 'id': did, 'crew': str(cw).strip() if cw else '', 'rows': [], 'days': None,
                                 'pattern': '', 'term': '', 'site': {}}
                dk = dias[key]
                if dk.get('days') is None and dc_name: dk['days'] = parse_days(g(r, dc_name))
                if not dk['pattern'] and g(r, '운용유형'): dk['pattern'] = str(g(r, '운용유형')).strip()
                if not dk['term'] and g(r, '시행기간'): dk['term'] = str(g(r, '시행기간')).strip()
                for hn in h:
                    if hn.startswith('사이트_') and hn[4:] not in dk['site'] and g(r, hn) not in (None, ''): dk['site'][hn[4:]] = g(r, hn)
                add(dias[key], g(r, 'No'), cat.strip(), g(r, '열차번호'), g(r, '출발역'), g(r, '도착역'), s_, e_)
            continue
        fmts['블록'] += 1
        crew = cur = None
        for r in all_rows:
            r = r + (None,) * (7 - len(r))
            a, b, c = r[0], r[1], r[2]
            if a is None and b is None:
                continue
            if isinstance(a, int) and isinstance(b, str) and c is None:
                crew = b.strip(); continue
            if isinstance(a, str) and b is None and c is None and a != 'No':
                key = (ws.title, a.strip())
                if key in dias:
                    dup += 1; cur = {'rows': []}
                else:
                    dias[key] = {'office': ws.title, 'id': a.strip(), 'crew': crew or '', 'rows': [], 'days': None, 'pattern': '', 'term': '', 'site': {}}
                    cur = dias[key]
                continue
            if a == 'No' or cur is None or not isinstance(b, str):
                continue
            s_, e_ = to_min(r[4]), to_min(r[6])
            if s_ is None or e_ is None:
                continue
            add(cur, a, b.strip(), r[2], r[3], r[5], s_, e_)
    wb.close()
    return finalize_dias(dias, extra, log, f"시트 형식 블록 {fmts['블록']}·평면 {fmts['평면']}" + (f" / 중복 다이아 {dup}건은 첫 번째만 사용" if dup else ""))


def finalize_dias(dias, extra, log=print, info=''):
    cats = BASE_CATS + [c for c in extra if c not in BASE_CATS]
    out = []
    for d in dias.values():
        if not d['rows']:
            continue
        m = {c: 0 for c in cats}
        for x in d['rows']:
            m[x['cat']] += x['dur']
        m['야간'] = sum(max(0, min(x['s'] + x['dur'], k * 1440 + 1800) - max(x['s'], k * 1440 + 1320))
                      for x in d['rows'] if x['cat'] != '휴게' for k in (-1, 0))
        d['mins'] = m
        d['night'], d['night_rows'], inf = calc_night(d['rows'], cats)
        d.update({'a0': inf['a0'], 'a1': inf['a1'], 'n_tail': inf['tail'], 'n_head': inf['head'],
                  'rest_night': inf['rest_night'], 'rest_full': inf['rest_full'],
                  'rest_night_e': inf['rest_night_e'], 'rest_full_e': inf['rest_full_e']})
        st = [x['cat'] for x in d['rows'] if x['cat'] not in ('출고준비', '준비', '편승준비')]
        en = [x['cat'] for x in d['rows'] if x['cat'] not in ('정리', '편승정리', '입고정리')]
        d['stype'], d['etype'] = (st[0] if st else ''), (en[-1] if en else '')
        d['start'], d['end'] = d['rows'][0]['s'], d['rows'][-1]['e']
        d['bound'] = d['a1'] - d['a0']
        d['biz'] = d['bound'] - m.get('휴게', 0)
        notes = []
        if not (BOUND_MIN <= d['bound'] <= BOUND_MAX): notes.append('구속범위초과')
        elif d['bound'] > BOUND_CAUTION: notes.append('구속16h↑주의')
        if '1인' in d['crew'] and m['운전'] > SOLO_DRIVE_MAX: notes.append('1인승운전7h↑')
        if any(d['rows'][i]['e'] != d['rows'][i + 1]['s'] for i in range(len(d['rows']) - 1)):
            notes.append('시간불연속')
        d['notes'] = ' '.join(notes)
        out.append(d)
    log(f"{len(out)}개 다이아 / {info + ' / ' if info else ''}새 구분 {[c for c in extra if c not in BASE_CATS] or '없음'}")
    return out, cats


# ---------------- 계산식 ----------------
OK_NODES = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Constant, ast.Name, ast.Load, ast.Call,
            ast.Add, ast.Sub, ast.Mult, ast.Div, ast.USub, ast.UAdd, ast.Pow)
FUNCS = {'min': min, 'max': max, 'abs': abs}
_TREES = {}
_CODE = {}


def compile_expr(expr, names):
    key = (expr.strip(), frozenset(names)); tree = _TREES.get(key)
    if tree is None: tree = _TREES[key] = _compile_expr(expr, names)
    return tree


def _compile_expr(expr, names):
    tree = ast.parse(expr.strip(), mode='eval')
    for n in ast.walk(tree):
        if not isinstance(n, OK_NODES):
            raise ValueError(f"허용되지 않는 구문: {type(n).__name__}")
        if isinstance(n, ast.Name) and n.id not in names and n.id not in FUNCS:
            raise ValueError(f"알 수 없는 항목: {n.id}")
        if isinstance(n, ast.Call) and not (isinstance(n.func, ast.Name) and n.func.id in FUNCS):
            raise ValueError("min/max/abs만 사용 가능")
    return tree


def eval_expr(tree, vars_):
    ent = _CODE.get(id(tree))
    if ent is None or ent[0] is not tree: ent = _CODE[id(tree)] = (tree, compile(tree, '<f>', 'eval'))
    try:
        return eval(ent[1], {'__builtins__': {}}, {**FUNCS, **vars_})
    except ZeroDivisionError:
        return None


def to_excel(node, ref):
    if isinstance(node, ast.Expression): return to_excel(node.body, ref)
    if isinstance(node, ast.Constant): return repr(node.value)
    if isinstance(node, ast.Name): return ref[node.id]
    if isinstance(node, ast.UnaryOp): return ('-' if isinstance(node.op, ast.USub) else '') + to_excel(node.operand, ref)
    if isinstance(node, ast.BinOp):
        op = {ast.Add: '+', ast.Sub: '-', ast.Mult: '*', ast.Div: '/', ast.Pow: '^'}[type(node.op)]
        return f"({to_excel(node.left, ref)}{op}{to_excel(node.right, ref)})"
    if isinstance(node, ast.Call):
        return f"{node.func.id.upper()}({','.join(to_excel(a, ref) for a in node.args)})"
    raise ValueError


def parse_limit(text):
    t = (text or '').strip()
    if not t: return None
    try: return float(t)
    except ValueError: pass
    d = {}
    for p in t.split(','):
        p = p.strip()
        if not p: continue
        if '=' not in p: raise ValueError(f"기준 형식 오류: '{p}'  (예: 115  또는  1인승=50,혼합승=55)")
        k, v = p.split('=', 1)
        try: d[k.strip()] = float(v)
        except ValueError: raise ValueError(f"기준 값이 숫자가 아닙니다: '{p}'")
    return d or None


def limit_for(spec, crew):
    return spec.get(crew) if isinstance(spec, dict) else spec


def dep_count(prep, tiers=None):
    t = tiers or DEFAULT_TIERS
    if prep <= 0: return 0
    for cut, cnt in zip(t['cuts'], t['counts']):
        if prep <= cut: return cnt
    return t['counts'][-1]


def end_clean_row(d):
    """다이아 끝(비상·휴게·승계 대기 제외)의 정리 행 — 없으면 None"""
    rows = [x for x in d['rows'] if x.get('dur')]
    while rows and rows[-1]['cat'] in ('비상', '휴게', '승계'): rows.pop()
    return rows[-1] if rows and rows[-1]['cat'] in ('정리', '편승정리', '입고정리') else None


def dia_vars(d, fixed=None, tiers=None, end_fix=None):
    m, bound = dict(d['mins']), d['bound']
    for c, v in (fixed or {}).items():
        if c not in DERIVED and m.get(c, 0) > 0:
            bound += v - m[c]; m[c] = v
    if end_fix:                                   # 종료 시 정리시간만 바꿈 (예: 정리 15분, 입고정리 20분)
        x = end_clean_row(d)
        if x is not None and x['cat'] in end_fix:
            dv = end_fix[x['cat']] - x['dur']; m[x['cat']] = m.get(x['cat'], 0) + dv; bound += dv
    return {**m, '구속시간': bound, '사업시간': bound - m.get('휴게', 0), '출고횟수': dep_count(m.get('출고준비', 0), tiers)}


# ---------------- 엑셀 내보내기 ('근무시간정리' 양식) ----------------
HDR_FILL, HDR_FONT = PatternFill('solid', fgColor='2F5496'), Font(bold=True, color='FFFFFF')
GRP_FILL, GRP_FONT = PatternFill('solid', fgColor='BDD7EE'), Font(bold=True, color='1F4E78')
SUM_FILL, AVG_FILL = PatternFill('solid', fgColor='E2EFDA'), PatternFill('solid', fgColor='DDEBF7')
OVER_FILL, OVER_FONT = PatternFill('solid', fgColor='F4CCCC'), Font(bold=True, color='C00000')
OFF_FILL, ALL_FILL = PatternFill('solid', fgColor='FFF2CC'), PatternFill('solid', fgColor='FFE699')
_T = Side(style='thin', color='BBBBBB')
BORDER = Border(left=_T, right=_T, top=_T, bottom=_T)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
BOLD = Font(bold=True)


def hm(m, pad=False):
    m = int(round(m))
    return f"{m // 60:02d}:{m % 60:02d}" if pad else f"{m // 60}:{m % 60:02d}"


def safe_sheet(name, used):
    n = re.sub(r'[\[\]:*?/\\]', '', name)[:31]; base, k = n, 2
    while n in used:
        n = base[:28] + f'_{k}'; k += 1
    used.add(n); return n


def split_ratio(tree):
    b = tree.body
    isnum = lambda n: isinstance(n, ast.Constant) and isinstance(n.value, (int, float))
    if isinstance(b, ast.BinOp) and isinstance(b.op, ast.Div): return b.left, b.right, 1
    if isinstance(b, ast.BinOp) and isinstance(b.op, ast.Mult):
        for x, y in ((b.left, b.right), (b.right, b.left)):
            if isnum(y) and isinstance(x, ast.BinOp) and isinstance(x.op, ast.Div): return x.left, x.right, y.value
    return None


class Model:
    def __init__(s, dias, cats, formulas):
        s.dias, s.cats, s.F = dias, cats, formulas
        names = set(cats) | set(SPECIALS)
        s.trees = [compile_expr(f['expr'], names) for f in formulas]
        s.specs = [parse_limit(f['limit']) for f in formulas]
        s.fixed = [f.get('fixed') for f in formulas]
        s.tiers = [f.get('tiers') for f in formulas]
        s.endfix = [f.get('end_fix') for f in formulas]
        s.splits = [split_ratio(t) for t in s.trees]
        s._code = [None if sp is None else (compile(ast.Expression(body=sp[0]), '<A>', 'eval'),
                                           compile(ast.Expression(body=sp[1]), '<B>', 'eval'), sp[2]) for sp in s.splits]
        s._dv = {}
        s.alts = [k for k in range(1, len(formulas)) if s.specs[k] is None or s.specs[k] == s.specs[0]]
        s.offices = list(dict.fromkeys(d['office'] for d in dias))
        cr = list(dict.fromkeys(d['crew'] for d in dias))
        s.crews = [c for c in CREW_ORDER if c in cr] + [c for c in cr if c not in CREW_ORDER]
        for d in dias:
            d['vals'] = [eval_expr(t, s._vars(d, i)) for i, t in enumerate(s.trees)]

    def sel(s, office=None, crew=None):
        return [d for d in s.dias if (office is None or d['office'] == office) and (crew is None or d['crew'] == crew)]

    def lim(s, i, crew): return limit_for(s.specs[i], crew)

    def d_over(s, d, i):
        v, l = d['vals'][i], s.lim(i, d['crew'])
        return v is not None and l is not None and v > l

    def _vars(s, d, i):
        k = (id(d), i); v = s._dv.get(k)
        if v is None: v = s._dv[k] = dia_vars(d, s.fixed[i], s.tiers[i], s.endfix[i])
        return v

    def agg(s, grp, i):
        return s.wagg(grp, i)

    def wagg(s, grp, i, weights=None):
        ws_ = weights or [1] * len(grp)
        if s._code[i]:
            ca, cb, scale = s._code[i]; num = den = 0.0; sc = {'__builtins__': {}}
            for d, w in zip(grp, ws_):
                v = {**FUNCS, **s._vars(d, i)}
                try: x = eval(ca, sc, v); y = eval(cb, sc, v)
                except ZeroDivisionError: continue
                num += w * x; den += w * y
            return (num / den * scale if den else None), num / 60, den / 60
        vs = [s._vars(d, i) for d in grp]
        sv = {k: sum(w * v[k] for w, v in zip(ws_, vs)) for k in list(s.cats) + SPECIALS}
        return eval_expr(s.trees[i], sv), None, None

    def g_limit(s, grp, i, label=None):
        """그룹 판정 기준. 다이아별 판정은 하지 않는다.
        · 승무구분별 기준(1인승=50 …): 한 승무구분 전체(1인승·2인승·혼합승 전체)만 판정
        · 단일 기준(구속율 115 등): 소속 전체(또는 불러온 자료 전체)만 판정"""
        sp = s.specs[i]
        if sp is None or not grp: return None
        if isinstance(sp, dict):
            cr = {d['crew'] for d in grp}
            return s.lim(i, next(iter(cr))) if len(cr) == 1 else None
        if label is not None: return sp if label == '전체' else None
        offs = {d['office'] for d in grp}
        return sp if len(grp) == sum(len(s.sel(o)) for o in offs) else None

    def g_over(s, grp, i):
        if isinstance(s.specs[i], dict):
            for c in {d['crew'] for d in grp}:
                r = s.agg([d for d in grp if d['crew'] == c], i)[0]; l = s.lim(i, c)
                if r is not None and l is not None and r > l: return True
            return False
        r = s.agg(grp, i)[0]; l = s.specs[i]
        return r is not None and l is not None and r > l

    def limtxt(s, i):
        sp = s.specs[i]
        if sp is None: return '기준 없음'
        if isinstance(sp, dict): return ' · '.join(f"{k} {v:g}%" for k, v in sp.items())
        return f"{sp:g}%"

    def ftext(s, i):
        f = s.F[i]; t = f"{f['expr']}   [기준 {s.limtxt(i)}]"
        if '출고횟수' in f['expr']:
            tt = f.get('tiers') or DEFAULT_TIERS
            t += "   [출고횟수: " + ', '.join(f"출고준비≤{c:g}분={n:g}회" for c, n in zip(tt['cuts'], tt['counts'])) + f", 그 외={tt['counts'][-1]:g}회]"
        if f.get('end_fix'): t += "   [종료 정리: " + ', '.join(f"{k} {v:g}분" for k, v in f['end_fix'].items()) + "]"
        if f.get('fixed'): t += "   [고정분: " + ', '.join(f"{k}={v:g}분" for k, v in f['fixed'].items()) + "]"
        return t


def _hdr(ws, row, heads):
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h); c.font, c.fill, c.alignment, c.border = HDR_FONT, HDR_FILL, CENTER, BORDER
    ws.row_dimensions[row].height = 30


def _title(ws, nc, t1, t2=None):
    ws['A1'] = t1; ws['A1'].font = Font(bold=True, size=13); ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
    if t2 is not None:
        ws['A2'] = t2; ws['A2'].font = Font(color='555555'); ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nc)


def _fillrow(ws, row, nc, fill, font=None):
    for j in range(1, nc + 1):
        c = ws.cell(row, j); c.fill = fill; c.border = BORDER
        if font: c.font = font


def _widths(ws, ws_list):
    for i, w in enumerate(ws_list, 1): ws.column_dimensions[get_column_letter(i)].width = w


def _r1(v): return v


def _mean(vals):
    v = [x for x in vals if x is not None]
    return sum(v) / len(v) if v else None


OVER_STYLE = (PatternFill('solid', fgColor='F4CCCC'), Font(bold=True, color='C00000'))


def _paint(cell, st, grey=False):
    if st == '초과': cell.fill, cell.font = OVER_STYLE


def _status_v(v, lim):
    if v is None or lim is None: return None
    return '초과' if v > lim else '정상'


def _nf(st):
    return '0.00'


def _mcell(ws, r, c1, c2, v, fill=None, font=None, nf=None, align=CENTER):
    ws.cell(r, c1, v)
    if c2 > c1: ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    for j in range(c1, c2 + 1):
        c = ws.cell(r, j); c.border = BORDER; c.alignment = align
        if fill: c.fill = fill
        if font: c.font = font
    if nf: ws.cell(r, c1).number_format = nf


def _lh(text, width_units, line=15):
    u = sum(2 if ord(ch) > 127 else 1 for ch in str(text)) * 1.15
    return max(20, line * max(1, math.ceil(u / max(width_units - 1, 1))) + 6)


def _limit_note(M):
    grp = {}
    for i, f in enumerate(M.F):
        if M.specs[i] is not None: grp.setdefault(M.limtxt(i), []).append(f['name'])
    parts = [f"{ns[0] if len(ns) == 1 else f'{ns[0]} 외 {len(ns) - 1}개'}: {lt}" for lt, ns in grp.items()]
    return ('기준 — ' + '   /   '.join(parts)) if parts else ''


def _style_protos(wb):
    p = getattr(wb, '_protos', None)
    if p is None:
        tmp = wb.create_sheet('__style__'); p = {}
        for k, (col, nf) in {'plain': (1, 'General'), 'time': (2, 'hh:mm'), 'pct': (3, '0.00')}.items():
            c = tmp.cell(1, col); c.alignment = Alignment(horizontal='center'); c.border = BORDER; c.number_format = nf
            p[k] = c._style
        wb._protos = p
    return p


def write_office(wb, M, office, name, src):
    ws = wb.create_sheet(name); grp = M.sel(office); L = get_column_letter; protos = _style_protos(wb)
    has_days = any(d.get('days') for d in grp)
    sh = 1 if has_days else 0
    heads = ['다이아번호', '승무구분'] + (['운행요일'] if has_days else []) + ['출근', '퇴근'] + M.cats + ['구속시간', '사업시간(계)'] + \
            [f['name'] + '(%)' for f in M.F] + ['시작유형', '종료유형', '비고']
    nc, nf, nC, c0 = len(heads), len(M.F), len(M.cats), 5 + sh
    cB, cZ, f0 = c0 + nC, c0 + nC + 1, c0 + nC + 2
    ci = {c: c0 + j for j, c in enumerate(M.cats)}
    _title(ws, nc, f"{office}  ({src})", '[구속시간=퇴근-출근, 사업시간=구속시간-휴게]  ' + ' / '.join(M.ftext(i) for i in range(nf)))
    groups = [('전체', grp)] + [(c, [d for d in grp if in_group(d, c)]) for c in crew_labels([c for c in M.crews if any(d['crew'] == c for d in grp)])]
    FW = 2

    def formula_header(r):
        for i, f in enumerate(M.F):
            _mcell(ws, r, 3 + FW * i, 2 + FW * (i + 1), f['name'], GRP_FILL, GRP_FONT)
        ws.row_dimensions[r].height = max(_lh(f['name'], 9 * FW) for f in M.F)

    def row_label(r, text):
        _mcell(ws, r, 1, 2, text, HDR_FILL, HDR_FONT); ws.row_dimensions[r].height = 22
    r = 4; ws.cell(r, 1, '■ 소속 요약 (전체 · 승무구분별)').font = GRP_FONT; r += 1
    formula_header(r); r += 1
    for lab, g in groups:
        row_label(r, f"{lab} ({len(g)}개)")
        for i in range(len(M.F)):
            ratio, _, _, lim, viol, _o = _ratio_cell(M, g, i, lab); st = _status_v(ratio, lim)
            _mcell(ws, r, 3 + FW * i, 2 + FW * (i + 1), ratio, SUM_FILL, nf='0.00')
            for j in range(3 + FW * i, 3 + FW * (i + 1)): _paint(ws.cell(r, j), st)
        r += 1
    if has_days:
        pk = getattr(M, 'peak_by', 'n'); unit = '개' if pk == 'n' else '회'
        W_all = WeekModel(M, office, '전체')
        WG = {lab: (W_all if lab == '전체' else WeekModel(M, office, lab, peak=W_all.peak)) for lab, _g in groups}
        pw = W_all.peak[0] if W_all.peak else None
        if pw is not None:
            ties = ('·'.join(DAYS[x] for x in W_all.peak) + ' 동수 → ') if len(W_all.peak) > 1 else ''
            ptitle = f"최다 운행 요일 기준 계산값 — 소속 전체 기준 {ties}{DAYS[pw]}요일 ({W_all.rows[pw][pk]}{unit}), 기준: {PEAK_LABEL[pk]}"
        else:
            ptitle = '최다 운행 요일 기준 계산값'
        for title, kind in (('가중 종합 (다이아마다 운행 요일 수 ÷ 7 가중치 반영)', 'w'), (ptitle, 'p')):
            if kind == 'p' and pw is None: continue
            r += 1; ws.cell(r, 1, '▶ ' + title).font = GRP_FONT; r += 1
            formula_header(r); r += 1
            for lab, _g in groups:
                W = WG[lab]
                if kind == 'w':
                    text = f"{lab} ({len(W.known)}개)"; g_, res = W.known, W.total
                else:
                    text = f"{lab} ({W.rows[pw][pk]}{unit})"; g_, res = W.rows[pw]['g'], W.rows[pw]['res']
                row_label(r, text); ws.row_dimensions[r].height = max(22, _lh(text, 24))
                for i in range(len(M.F)):
                    v = res[i][0] if W.known else None
                    _mcell(ws, r, 3 + FW * i, 2 + FW * (i + 1), v if v is not None else '-', SUM_FILL, nf='0.00')
                    if v is not None and W.over(g_, i, v):
                        for j in range(3 + FW * i, 3 + FW * (i + 1)): _paint(ws.cell(r, j), '초과')
                r += 1
    note = _limit_note(M)
    if note: ws.cell(r, 1, note).font = Font(color='595959', size=9)
    r += 2
    ws.cell(r, 1, '■ 다이아별 상세').font = GRP_FONT; r += 1
    h0 = r; _hdr(ws, h0, heads); r = h0 + 1
    ctr = Alignment(horizontal='center'); red = PatternFill('solid', start_color='F4CCCC', end_color='F4CCCC')
    for crew in M.crews:
        g = [d for d in grp if d['crew'] == crew]
        if not g: continue
        ws.cell(r, 1, f"[{crew}] ({len(g)}개)"); _fillrow(ws, r, nc, GRP_FILL, GRP_FONT); r += 1
        r1 = r
        for d in g:
            vals = {1: d['id'], 2: d['crew'], 3 + sh: d['a0'] / 1440, 4 + sh: (d['a1'] % 1440) / 1440, cB: d['bound'] / 1440,
                    nc - 2: d['stype'], nc - 1: d['etype'], nc: d['notes']}
            if has_days: vals[3] = days_text(d.get('days'))
            for c in M.cats: vals[ci[c]] = d['mins'][c] / 1440
            vals[cZ] = f"={L(cB)}{r}-{L(ci['휴게'])}{r}"
            for k in range(nf):
                fx = {c: v for c, v in (M.fixed[k] or {}).items() if c in ci and c not in DERIVED}
                ref = {c: f"({L(ci[c])}{r}*1440)" for c in M.cats}
                for c, v in fx.items(): ref[c] = f"IF({L(ci[c])}{r}>0,{v:g},0)"
                adj = ''.join(f"+IF({L(ci[c])}{r}>0,{v:g}-{L(ci[c])}{r}*1440,0)" for c, v in fx.items())
                ref['구속시간'] = f"({L(cB)}{r}*1440{adj})"; ref['사업시간'] = f"({L(cB)}{r}*1440{adj}-{ref['휴게']})"
                tt = M.tiers[k] or DEFAULT_TIERS
                nest = f"{tt['counts'][-1]:g}"
                for cut, cnt in reversed(list(zip(tt['cuts'], tt['counts']))): nest = f"IF({ref['출고준비']}<={cut:g},{cnt:g},{nest})"
                ref['출고횟수'] = f"IF({ref['출고준비']}<=0,0,{nest})"
                vals[f0 + k] = d['vals'][k] if M.endfix[k] else f'=IFERROR({to_excel(M.trees[k], ref)},"")'
            for j in range(1, nc + 1):
                c = ws.cell(r, j, vals.get(j))
                c._style = copy(protos['time'] if 3 + sh <= j <= cZ else (protos['pct'] if f0 <= j < f0 + nf else protos['plain']))
            r += 1
        r2 = r - 1
        r += 1
        for label, fill, fn in (('합계', SUM_FILL, 'SUM'), ('평균', AVG_FILL, 'AVERAGE')):
            ws.cell(r, 1, f"[{crew}] {label}"); _fillrow(ws, r, nc, fill, BOLD)
            for j in range(c0, cZ + 1):
                c = ws.cell(r, j, f"={fn}({L(j)}{r1}:{L(j)}{r2})"); c.number_format = '[h]:mm'
            if label == '평균':
                for k in range(nf):
                    c = ws.cell(r, f0 + k, f'=IFERROR(AVERAGE({L(f0 + k)}{r1}:{L(f0 + k)}{r2}),"")'); c.number_format = '0.00'
            for j in range(1, nc + 1): ws.cell(r, j).alignment = ctr
            r += 1
        r += 1
    _widths(ws, [12, 12] + ([16] if has_days else []) + [9, 9] + [9] * nC + [9, 11] + [12 if len(f['name']) <= 6 else 26 for f in M.F] + [10, 10, 18])
    detail_end = max(r - 2, h0 + 1)
    ws.freeze_panes = 'C1'; ws.auto_filter.ref = f"A{h0}:{L(nc)}{detail_end}"


def _ratio_cell(M, g, i, label=None):
    ratio, num, den = M.agg(g, i); lim = M.g_limit(g, i, label)
    over = bool(ratio is not None and lim is not None and ratio > lim)
    return ratio, num, den, lim, 0, over


def _limcell(M, i, lim):
    if lim is not None: return f"{lim:g}%"
    sp = M.specs[i]
    return '-' if sp is None else '구분별 ' + '/'.join(f"{v:g}" for v in sp.values()) + '%'


def _rows(M):
    out = []
    for o in M.offices + ['전체']:
        base = M.sel() if o == '전체' else M.sel(o)
        out.append((o, '전체', base))
        for c in M.crews:
            g = [d for d in base if d['crew'] == c]
            if g: out.append((o, c, g))
        gc = [d for d in base if d['crew'] in COMBO_CREWS]
        if gc: out.append((o, COMBO, gc))
    return out


def _style_row(ws, r, nc, o, label):
    if label == '전체':
        fill = ALL_FILL if o == '전체' else OFF_FILL
        for j in range(1, nc + 1): ws.cell(r, j).fill = fill; ws.cell(r, j).font = BOLD


def write_stat(wb, M, i, name):
    ws = wb.create_sheet(name); f = M.F[i]
    heads = ['소속', '구분', '다이아 수', '분자 합(h)', '분모 합(h)', f['name'] + '(%)']
    _title(ws, 6, f"[{f['name']}] 소속별 · 승무구분별 집계", M.ftext(i)); _hdr(ws, 4, heads); r = 5
    for o, label, g in _rows(M):
        ratio, num, den, lim, viol, over = _ratio_cell(M, g, i, label)
        row = [o, label, len(g), _r1(num) if num is not None else '-', _r1(den) if den is not None else '-', _r1(ratio)]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.alignment = Alignment(horizontal='center'); c.border = BORDER
        _style_row(ws, r, 6, o, label)
        _paint(ws.cell(r, 6), _status_v(ratio, lim))
        r += 1
    _widths(ws, [16, 10, 10, 12, 12, 14]); ws.freeze_panes = 'C5'; ws.auto_filter.ref = f"A4:F{r - 1}"


def write_total(wb, M):
    ws = wb.create_sheet('전체_통계요약'); nF = len(M.F); nC = len(M.cats)
    heads = ['소속', '구분', '다이아 수', '사업시간합계(h)'] + [c + '합계' for c in M.cats] + \
            [x for f in M.F for x in (f['name'] + ' 종합(%)', f['name'] + ' 평균(%)')]
    nc = len(heads)
    _title(ws, nc, '소속별 통계 (불러온 모든 사업소 기준)',
           '종합 = 그룹 전체의 (분자 합/분모 합)×100 (기준 초과 시 빨간색) / 평균 = 다이아별 계산값의 산술평균')
    hdr = 4; _hdr(ws, hdr, heads); r = hdr + 1
    for o, label, g in _rows(M):
        row = [o, label, len(g), sum(d['biz'] for d in g) / 60] + [hm(sum(d['mins'][c] for d in g)) for c in M.cats]
        for i in range(nF): row += [_r1(M.agg(g, i)[0]), _mean([d['vals'][i] for d in g])]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.alignment = Alignment(horizontal='center'); c.border = BORDER
        _style_row(ws, r, nc, o, label)
        for i in range(nF):
            rc = _ratio_cell(M, g, i, label); _paint(ws.cell(r, 5 + nC + 2 * i), _status_v(rc[0], rc[3]))
        r += 1
    _widths(ws, [16, 10] + [13] * (nc - 2)); ws.row_dimensions[hdr].height = 45
    ws.freeze_panes = f"C{hdr + 1}"; ws.auto_filter.ref = f"A{hdr}:{get_column_letter(nc)}{r - 1}"


def compare_data(M):
    idx = [0] + M.alts; n = len(idx)
    rows = []
    for o, label, g in _rows(M):
        rs = [M.agg(g, i)[0] for i in idx]
        if rs[0] is None: continue
        diffs = [None if rs[k] is None else rs[k] - rs[0] for k in range(1, n)]
        rows.append((o, label, {'rs': rs, 'diffs': diffs}))
    cand = [(x['diffs'][k], o, c, M.F[idx[k + 1]]['name']) for o, c, x in rows if o != '전체' and c != '전체'
            for k in range(n - 1) if x['diffs'][k] is not None]
    lines = []
    if cand:
        hi, lo = max(cand), min(cand)
        lines = [f"최대 상승: {hi[1]} · {hi[2]} · {hi[3]} ({hi[0]:+.2f}%p)" if hi[0] > 0 else "최대 상승: 없음",
                 f"최대 하락: {lo[1]} · {lo[2]} · {lo[3]} ({lo[0]:+.2f}%p)" if lo[0] < 0 else "최대 하락: 없음"]
    return rows, lines


def write_compare(wb, M, data):
    rows, lines = data; idx = [0] + M.alts; n = len(idx)
    ws = wb.create_sheet('기준대비_비교'); b = M.F[0]['name']
    heads = ['소속', '구분', f'기준 {b}(%)'] + [M.F[idx[k]]['name'] for k in range(1, n)]; nc = len(heads)
    _title(ws, nc, f'기본 {b} 대비 계산식별 차이(%p) - 소속별 · 승무구분별',
           '표의 숫자 = 이 계산식(%) - 기본 계산식(%) (퍼센트포인트 차이, 양수=상승·음수=하락) / 셀 메모에 실제 비율, 증감율(%)')
    ws['A3'] = '  |  '.join(lines[:2]); ws['A3'].font = BOLD; ws['A3'].fill = SUM_FILL
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=nc)
    _hdr(ws, 5, heads); r = 6; red = Side(style='medium', color='C00000')
    for o, label, x in rows:
        for j, v in enumerate([o, label, x['rs'][0]] + list(x['diffs']), 1):
            c = ws.cell(r, j, v); c.alignment = Alignment(horizontal='center'); c.border = BORDER
        _style_row(ws, r, nc, o, label)
        for k in range(n - 1):
            cell = ws.cell(r, 4 + k)
            if x['diffs'][k] is not None:
                pct = (x['rs'][k + 1] - x['rs'][0]) / x['rs'][0] * 100 if x['rs'][0] else 0
                cell.comment = Comment(f"실제 {x['rs'][k + 1]:.2f}% (기준 대비 {pct:+.2f}%)", 'analyzer')
        r += 1
    _widths(ws, [16, 10, 16] + [23] * (n - 1)); ws.freeze_panes = 'C6'; ws.auto_filter.ref = f"A5:{get_column_letter(nc)}{r - 1}"


def write_list(wb, M):
    ws = wb.create_sheet('소속별_다이아목록'); _title(ws, 4, '사업소 · 승무구분별 다이아번호 목록')
    _hdr(ws, 3, ['사업소', '승무구분', '다이아 수', '다이아번호 목록']); r = 4
    for o in M.offices:
        for c in M.crews:
            g = M.sel(o, c)
            if g:
                for j, v in enumerate([o, c, len(g), ', '.join(d['id'] for d in g)], 1):
                    cell = ws.cell(r, j, v); cell.border = BORDER
                    if j < 4: cell.alignment = Alignment(horizontal='center')
                r += 1
    _widths(ws, [22, 14, 10, 90]); ws.freeze_panes = 'A4'; ws.auto_filter.ref = f"A3:D{r - 1}"


def _hdelta(x):
    if x is None: return '-'
    m = int(round(abs(x) * 60)); return ('△' if x < 0 and m else '') + f"{m // 60}:{m % 60:02d}"


def write_summary(wb, M, src, data):
    ws = wb.active; ws.title = '요약'; nF = len(M.F); N = len(M.dias)
    nc = max(8, 3 + 2 * nF)
    _title(ws, nc, f'요약 대시보드 - {src}', f'사업소 {len(M.offices)}개  ·  다이아 {N}개')

    def sec(r, t): ws.cell(r, 1, t).font = GRP_FONT

    def put(r, vals, fills=(), fill=SUM_FILL, bold=False):
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v); c.alignment = Alignment(horizontal='center'); c.border = BORDER; c.fill = fill
            if bold: c.font = BOLD
        for j in fills: ws.cell(r, j).fill, ws.cell(r, j).font = OVER_FILL, OVER_FONT
    sec(4, '계산식별 현황 (전체 사업소 종합)')
    _hdr(ws, 5, ['계산식', '전체 종합(%)', '기준(%)', '판정']); r = 6
    for i, f in enumerate(M.F):
        ratio, _, _, lim, viol, over = _ratio_cell(M, M.dias, i, '전체')
        st = _status_v(ratio, lim)
        put(r, [f['name'], _r1(ratio), _limcell(M, i, lim).replace('%', ''),
                st if st else ('승무구분별 판정' if isinstance(M.specs[i], dict) else '-')])
        _paint(ws.cell(r, 2), st); _paint(ws.cell(r, 4), st); ws.row_dimensions[r].height = _lh(f['name'], 26); r += 1
    r += 1; sec(r, '소속 × 구분 매트릭스  ·  빨강 = 기준 초과'); r += 1
    r += 1
    mcols = ['전체'] + crew_labels(M.crews)
    for i, f in enumerate(M.F):
        ws.cell(r, 1, f"{f['name']} 종합(%)   기준: {M.limtxt(i)}").font = BOLD; r += 1
        _hdr(ws, r, ['소속'] + mcols); r += 1
        for o in M.offices + ['전체']:
            base = M.sel() if o == '전체' else M.sel(o)
            a_ = ws.cell(r, 1, o); a_.alignment = CENTER; a_.border = BORDER
            if o == '전체': a_.font, a_.fill = BOLD, ALL_FILL
            for cj, lab in enumerate(mcols, 2):
                g = [d for d in base if in_group(d, lab)]
                c = ws.cell(r, cj); c.alignment = CENTER; c.border = BORDER
                if g:
                    ratio, _, _, lim, viol, _o = _ratio_cell(M, g, i, lab); st = _status_v(ratio, lim)
                    c.value = ratio; c.number_format = _nf(st); _paint(c, st)
            r += 1
        r += 1
    sec(r, '소속별 종합 현황 (전체 · 승무구분별)'); r += 1
    _hdr(ws, r, ['소속', '구분', '다이아 수'] + [f['name'] + ' 종합(%)' for f in M.F]); r += 1
    for o, label, g in _rows(M):
        vals, fills, sts = [o, label, len(g)], [], []
        for i in range(nF):
            ratio, _, _, lim, viol, over = _ratio_cell(M, g, i, label)
            vals += [_r1(ratio)]
            sts.append((4 + i, _status_v(ratio, lim)))
        put(r, vals, fills, SUM_FILL if label != '전체' else (ALL_FILL if o == '전체' else OFF_FILL), label == '전체')
        for j in fills: ws.cell(r, j).fill = OVER_FILL; ws.cell(r, j).font = OVER_FONT
        for j, st in sts: _paint(ws.cell(r, j), st)
        r += 1
    if any(d.get('days') for d in M.dias):
        r += 1; sec(r, '요일 반영 결과  ·  가중 종합(운행 요일 수÷7) / 최다 운행 요일 값  ·  빨강 = 기준 초과'); r += 1
        _hdr(ws, r, ['소속', '구분', '최다 운행 요일'] + [x for f in M.F for x in (f['name'] + ' 가중(%)', f['name'] + ' 최다요일(%)')])
        ws.row_dimensions[r].height = 42; r += 1
        for office in ['전체'] + M.offices:
            for lab, W in week_groups(M, office, '전체'):
                if not W.known: continue
                pw = W.peak[0] if W.peak else None
                vals = [office, lab, f"{DAYS[pw]}요일 ({W.rows[pw]['n']}개)" if pw is not None else '-']
                for i in range(nF):
                    vals += [W.total[i][0], W.rows[pw]['res'][i][0] if pw is not None else None]
                put(r, vals, (), ALL_FILL if office == '전체' else SUM_FILL, office == '전체' and lab == '전체')
                for i in range(nF):
                    for k, (g, v) in enumerate(((W.known, W.total[i][0]), (W.rows[pw]['g'] if pw is not None else [], vals[4 + 2 * i]))):
                        c = ws.cell(r, 4 + 2 * i + k); c.number_format = '0.00'
                        if g and W.over(g, i, v): _paint(c, '초과')
                r += 1
    if M.alts:
        r += 1; sec(r, f"{M.F[0]['name']} 대비 변경 계산식 비교 (근무시간 증감 = 변경 승무율을 현행 수준으로 유지하기 위해 필요한 근무시간 증감)"); r += 1
        _hdr(ws, r, ['구분', '소속', f"현행 {M.F[0]['name']}(%)"] + [x for k in M.alts for x in (f"{M.F[k]['name']}(%)", '근무시간 증감')])
        ws.row_dimensions[r].height = 42; r += 1

        def delta(g, k):
            r0 = M.agg(g, 0)[0]; _, n1, d1 = M.agg(g, k)
            return None if not r0 or n1 is None or d1 is None else n1 / (r0 / 100) - d1
        for c in M.crews:
            offs = [(o, [d for d in M.sel(o) if d['crew'] == c]) for o in M.offices]
            offs = [(o, g) for o, g in offs if g]
            if not offs: continue
            r_start = r
            for o, g in offs + [('계', M.sel(crew=c))]:
                tot = o == '계'
                vals = [c if r == r_start else None, o, _r1(M.agg(g, 0)[0])]; fills = []
                for k in M.alts:
                    ratio = M.agg(g, k)[0]
                    dv = sum(x for x in (delta([d for d in M.sel(oo) if d['crew'] == c], k) for oo, _ in offs) if x is not None) \
                        if tot and all(delta([d for d in M.sel(oo) if d['crew'] == c], k) is not None for oo, _ in offs) else (None if tot else delta(g, k))
                    vals += [_r1(ratio), _hdelta(dv)]
                    lim = M.g_limit(g, k, c)
                    if ratio is not None and lim is not None and ratio > lim: fills.append(len(vals) - 1)
                put(r, vals, fills, ALL_FILL if tot else SUM_FILL, tot)
                for j in fills: ws.cell(r, j).fill = OVER_FILL; ws.cell(r, j).font = OVER_FONT
                r += 1
            ws.merge_cells(start_row=r_start, start_column=1, end_row=r - 1, end_column=1)
            ws.cell(r_start, 1).alignment = CENTER; ws.cell(r_start, 1).font = BOLD
    if data[1]:
        r += 1; sec(r, '기준대비 비교 요약'); r += 1
        for t in data[1]:
            ws.cell(r, 1, t); ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc); r += 1
    ws.cell(r + 1, 1, '※ 종합 = 그룹 전체의 (분자 합/분모 합)×100. 빨강 판정: 승무구분별 기준(승무율)은 1인승·2인승·혼합승 전체 줄만, 단일 기준(구속율)은 소속 전체 줄만 판정합니다.').font = Font(color='555555')
    _widths(ws, [26, 16, 18] + [18, 14] * max(len(M.alts), 2))


def export_excel(path, dias, cats, formulas, src='', extra_sheets=None, peak_by='n'):
    if not dias: raise ValueError('내보낼 다이아가 없습니다.')
    if not formulas: raise ValueError('계산식이 1개 이상 있어야 내보낼 수 있습니다.')
    M = Model(dias, cats, formulas); M.peak_by = peak_by; wb = openpyxl.Workbook(); src = src or '승무다이아'
    data = compare_data(M) if M.alts else (None, [])
    write_summary(wb, M, src, data)
    used = {'요약', '전체_통계요약', '기준대비_비교', '소속별_다이아목록', '요일별_분석'}
    for o in M.offices: write_office(wb, M, o, safe_sheet(o, used), src)
    for i, f in enumerate(formulas): write_stat(wb, M, i, safe_sheet('통계_' + f['name'], used))
    write_total(wb, M)
    if M.alts: write_compare(wb, M, data)
    write_list(wb, M)
    if any(d.get('days') for d in dias): write_weekday(wb, M)
    for fn in (extra_sheets or []): fn(wb)
    from openpyxl.worksheet.properties import PageSetupProperties
    if '__style__' in wb.sheetnames: del wb['__style__']
    for w in wb.worksheets:
        w.page_setup.orientation = 'landscape'; w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0
        w.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    for w in wb.worksheets:
        for row in w.iter_rows():
            for c in row:
                if isinstance(c.value, float) and c.number_format == 'General': c.number_format = '0.00'
    wb.save(path)


def summary_rows(dias, cats, formulas, M=None):
    if not dias: return []
    M = M or Model(dias, cats, formulas)
    offices = list(dict.fromkeys(d['office'] for d in dias))
    crews = [c for c in CREW_ORDER if any(d['crew'] == c for d in dias)] + sorted({d['crew'] for d in dias} - set(CREW_ORDER))

    def row(office, label, grp):
        r = [office, label, len(grp), fmt(sum(d['bound'] for d in grp) / len(grp)), fmt(sum(d['biz'] for d in grp) / len(grp))]
        for i in range(len(formulas)):
            v = M.agg(grp, i)[0]; l = M.g_limit(grp, i, label)
            r += [v, bool(v is not None and l is not None and v > l)]
        return r
    out = []
    for o in offices + ['전체']:
        base = dias if o == '전체' else [d for d in dias if d['office'] == o]
        out.append(row(o, '전체', base))
        for c in crews:
            g = [d for d in base if d['crew'] == c]
            if g: out.append(row(o, c, g))
        gc = [d for d in base if d['crew'] in COMBO_CREWS]
        if gc: out.append(row(o, COMBO, gc))
    return out


# ---------------- 요일별 분석 ----------------
DAYS = ['월', '화', '수', '목', '금', '토', '일']
DAY_HDR = ('요일', '운행요일', '운행일')
_DAYCH = '월화수목금토일'


def parse_days(v):
    if v is None: return None
    t = str(v).strip().replace('요일', '')
    if not t: return None
    if '매일' in t or t in ('전체', '전일'): return frozenset(range(7))
    t = t.replace('평일', '월~금').replace('주말', '토,일')
    out = set()
    for m in re.finditer(r'([월화수목금토일])\s*[~\-–]\s*([월화수목금토일])', t):
        a, b = _DAYCH.index(m[1]), _DAYCH.index(m[2])
        out.update(range(a, b + 1) if a <= b else list(range(a, 7)) + list(range(0, b + 1)))
    t = re.sub(r'([월화수목금토일])\s*[~\-–]\s*([월화수목금토일])', '', t)
    out.update(_DAYCH.index(ch) for ch in t if ch in _DAYCH)
    return frozenset(out) if out else None


def days_text(days):
    if not days: return ''
    return '매일' if len(days) == 7 else ' '.join(DAYS[i] for i in sorted(days))


class WeekModel:
    def __init__(s, M, office='전체', crew='전체', peak_by=None, peak=None):
        s.M = M; s.crew = crew; nF = len(M.F); s.peak_by = peak_by or getattr(M, 'peak_by', 'n')
        grp = [d for d in M.dias if (office == '전체' or d['office'] == office) and in_group(d, crew)]
        s.total_n = len(grp); s.known = [d for d in grp if d.get('days')]; s.unknown = s.total_n - len(s.known)
        s.rows = []
        for w in range(7):
            g = [d for d in s.known if w in d['days']]
            s.rows.append({'g': g, 'n': len(g), 'trains': sum(1 for d in g for x in d['rows'] if x['cat'] == '운전'),
                           'res': [M.wagg(g, i) if g else (None, None, None) for i in range(nF)]})
        wts = [len(d['days']) / 7 for d in s.known]; s.wsum = sum(wts)
        s.total = [M.wagg(s.known, i, wts) if s.known else (None, None, None) for i in range(nF)]
        mx = max((r[s.peak_by] for r in s.rows), default=0)
        s.peak = [w for w in range(7) if mx and s.rows[w][s.peak_by] == mx]
        s.peak_src = ''
        if peak is not None: s.peak, s.peak_src = list(peak), '전체 기준'
        s.best = []
        for i in range(nF):
            v = [(s.rows[w]['res'][i][0], w) for w in range(7) if s.rows[w]['res'][i][0] is not None]
            s.best.append(max(v, key=lambda t: (t[0], -t[1])) if v else None)

    def over(s, g, i, ratio):
        lim = s.M.g_limit(g, i, s.crew)
        return ratio is not None and lim is not None and ratio > lim

    def peak_text(s, w):
        r = s.rows[w]; return f"운행 다이아 {r['n']}개 · 운전 구간 {r['trains']}회"


PEAK_LABEL = {'n': '운행 다이아 수', 'trains': '운전 구간(열차) 수'}


def week_groups(M, office='전체', crew='전체'):
    base = [d for d in M.dias if office == '전체' or d['office'] == office]
    labs = (['전체'] + crew_labels([c for c in M.crews if any(d['crew'] == c for d in base)])) if crew == '전체' else [crew]
    W_all = WeekModel(M, office, '전체')
    return [(lab, W_all if lab == '전체' else WeekModel(M, office, lab, peak=W_all.peak)) for lab in labs]


def week_lines(W):
    M = W.M; out = []
    fv = lambda res: ' · '.join(f"{f['name']} {res[i][0]:.2f}" for i, f in enumerate(M.F) if res[i][0] is not None)
    if W.peak:
        w = W.peak[0]
        out.append(f"최다 운행 요일{'(소속 전체 기준)' if W.peak_src else ''}: {'·'.join(DAYS[x] for x in W.peak)} ({W.peak_text(w)}, 기준: {PEAK_LABEL[W.peak_by]})"
                   f" → {DAYS[w]}요일{'(대표)' if len(W.peak) > 1 else ''} {fv(W.rows[w]['res'])}")
    if W.known:
        out.append(f"가중 종합(운행 요일 수÷7 반영, 가중치 합 {W.wsum:.2f}): {fv(W.total)}")
    if W.best and W.best[0]:
        out.append(f"{M.F[0]['name']}이(가) 가장 높은 요일: {DAYS[W.best[0][1]]} ({W.best[0][0]:.2f}%)")
    if len(M.F) > 1:
        out.append('계산식별 최고 요일: ' + ' · '.join(f"{f['name']} {DAYS[b[1]]} {b[0]:.2f}" for f, b in zip(M.F, W.best) if b))
    return out


def write_weekday(wb, M, crew='전체', name='요일별_분석'):
    nF = len(M.F); ws = wb.create_sheet(name); pk = getattr(M, 'peak_by', 'n')
    heads = ['요일', '운행 다이아', '운전 구간(열차)'] + [f['name'] + '(%)' for f in M.F] + ['비고']; nc = len(heads)
    _title(ws, nc, '요일별 분석' + ('' if crew == '전체' else f' ({crew})'),
           f"해당 요일에 운행하는 다이아만 골라 계산  /  가중 종합 = 다이아마다 (운행 요일 수 ÷ 7)을 가중치로 반영 (매일=1, 월요일만=1/7)  /  최다 운행 요일 기준: {PEAK_LABEL[pk]}")
    ctr = Alignment(horizontal='center', vertical='center'); r = 4
    allw = [(office, week_groups(M, office, crew)) for office in ['전체'] + M.offices]
    ws.cell(r, 1, '【A. 요일별 정리】 요일마다 전체 소속 · 소속별 · 구분별(전체/1인승/2인승/혼합승/2인승+혼합승) 계산식 결과').font = GRP_FONT; r += 2
    h2 = ['소속', '구분', '운행 다이아', '운전 구간(열차)'] + [f['name'] + '(%)' for f in M.F] + ['비고']
    for w in range(7):
        ws.cell(r, 1, f"■ {DAYS[w]}요일").font = GRP_FONT; r += 1
        _hdr(ws, r, h2); r += 1
        for office, wg in allw:
            for lab, W in wg:
                if not W.known: continue
                row = W.rows[w]; note = ['최다 운행'] if w in W.peak else []
                vals = [office, lab, row['n'], row['trains']] + [x[0] for x in row['res']] + [' / '.join(note)]
                fill = ALL_FILL if office == '전체' else SUM_FILL
                for j, v in enumerate(vals, 1):
                    c = ws.cell(r, j, v); c.alignment = ctr; c.border = BORDER; c.fill = fill
                    if 5 <= j < 5 + nF: c.number_format = '0.00'
                for i in range(nF):
                    if row['g'] and W.over(row['g'], i, row['res'][i][0]): _paint(ws.cell(r, 5 + i), '초과')
                if office == '전체' and lab == '전체':
                    for j in (1, 2): ws.cell(r, j).font = BOLD
                r += 1
        r += 1
    r += 1; ws.cell(r, 1, '【B. 소속 · 구분별 요일 상세】').font = GRP_FONT; r += 2
    for office, wg in allw:
        for lab, W in wg:
            if not W.known: continue
            ws.cell(r, 1, f"■ {office} · {lab}  (요일 정보 있는 다이아 {len(W.known)}/{W.total_n}개" + (f", 미상 {W.unknown}개 제외" if W.unknown else '') + ')').font = GRP_FONT; r += 1
            _hdr(ws, r, heads); r += 1
            for w in range(7):
                row = W.rows[w]; note = []
                if w in W.peak: note.append('최다 운행(전체 기준)' if W.peak_src else '최다 운행')
                if W.best and W.best[0] and W.best[0][1] == w: note.append(f"{M.F[0]['name']} 최고")
                vals = [DAYS[w] + '요일', row['n'], row['trains']] + [x[0] for x in row['res']] + [' / '.join(note)]
                for j, v in enumerate(vals, 1):
                    c = ws.cell(r, j, v); c.alignment = ctr; c.border = BORDER; c.fill = SUM_FILL
                    if 4 <= j < 4 + nF: c.number_format = '0.00'
                for i in range(nF):
                    if row['g'] and W.over(row['g'], i, row['res'][i][0]): _paint(ws.cell(r, 4 + i), '초과')
                if w in W.peak: ws.cell(r, 1).font = BOLD; ws.cell(r, 2).font = BOLD
                r += 1
            vals = ['가중 종합', len(W.known), '-'] + [x[0] for x in W.total] + [f"가중치 합 {W.wsum:.2f}"]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v); c.alignment = ctr; c.border = BORDER; c.fill = ALL_FILL; c.font = BOLD
                if 4 <= j < 4 + nF: c.number_format = '0.00'
            for i in range(nF):
                if W.over(W.known, i, W.total[i][0]): _paint(ws.cell(r, 4 + i), '초과')
            r += 2
            _hdr(ws, r, ['구분', '운행 다이아', '운전 구간(열차)'] + [f['name'] + '(%)' for f in M.F] + ['요일']); r += 1
            picks = ([('최다 운행 요일(전체 기준)' if W.peak_src else '최다 운행 요일', W.peak[0])] if W.peak else []) + \
                    [(f"{f['name']} 최고 요일", b[1]) for f, b in zip(M.F, W.best) if b]
            for label, w in picks:
                row = W.rows[w]
                for j, v in enumerate([label, row['n'], row['trains']] + [x[0] for x in row['res']] + [DAYS[w] + '요일'], 1):
                    c = ws.cell(r, j, v); c.alignment = ctr; c.border = BORDER
                    if 4 <= j < 4 + nF: c.number_format = '0.00'
                ws.cell(r, 1).font = BOLD; r += 1
            r += 2
    _widths(ws, [24, 16, 16, 16] + [16 if len(f['name']) <= 8 else 28 for f in M.F] + [24]); ws.freeze_panes = 'A4'


# ---------------- PDF에서 요일 보강 ----------------
PDF_TOTALS = [('운전', 0, ('운전', '입환', '출고운전', '입고운전')), ('편승', 2, ('편승',)), ('감시', 3, ('감시', '출발감시')),
              ('준비', 4, ('준비', '출고준비', '편승준비')), ('정리', 5, ('정리', '입고정리', '편승정리'))]


def office_from_pdf(path):
    b = os.path.splitext(os.path.basename(path))[0]; m = re.match(r'^([가-힣]+)', b)
    return m[1] if m else b


def _pdf_min(s):
    m = re.fullmatch(r'\s*(\d{1,2}):(\d{2})\s*', str(s or ''))
    return int(m[1]) * 60 + int(m[2]) if m else None


def parse_simple_expr(expr, cats):
    """(항목들의 합 또는 항목*비율)/분모*100 형태의 식을 ({항목:비율}, 출고횟수 분, 분모)로 풀어 낸다. 그 외 형태면 None."""
    try:
        t = ast.parse(expr.strip(), mode='eval').body
        if not (isinstance(t, ast.BinOp) and isinstance(t.op, ast.Mult) and isinstance(t.right, ast.Constant) and t.right.value == 100): return None
        t = t.left
        if not (isinstance(t, ast.BinOp) and isinstance(t.op, ast.Div) and isinstance(t.right, ast.Name) and t.right.id in ('사업시간', '구속시간')): return None
        den = t.right.id; terms = []
        def walk(n):
            if isinstance(n, ast.BinOp) and isinstance(n.op, ast.Add): walk(n.left); walk(n.right)
            else: terms.append(n)
        walk(t.left); w, per = {}, None
        for n in terms:
            if isinstance(n, ast.Name): nm, k = n.id, 1.0
            elif isinstance(n, ast.BinOp) and isinstance(n.op, ast.Mult) and isinstance(n.left, ast.Name) and isinstance(n.right, ast.Constant): nm, k = n.left.id, float(n.right.value)
            else: return None
            if nm == '출고횟수': per = k
            elif nm in cats and nm not in w: w[nm] = k
            else: return None
        return w, per, den
    except Exception: return None


def _find_header(rows, id_names, extra):
    for i, r in enumerate(rows[:10]):
        h = {str(v).strip(): j for j, v in enumerate(r) if v is not None}
        idc = next((c for c in id_names if c in h), None); dc = next((c for c in extra if c in h), None)
        if idc and dc: return i, h, idc, dc
    return None


def load_day_map(path):
    import csv
    if path.lower().endswith('.csv'):
        with open(path, encoding='utf-8-sig', newline='') as f: sheets = [('', [tuple(r) for r in csv.reader(f)])]
    else:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        sheets = [(ws.title, [tuple(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]; wb.close()
    by_key, by_id = {}, {}
    for title, rows in sheets:
        found = _find_header(rows, ('다이아번호', '다이아', '행로번호', '행로'), DAY_HDR)
        if not found: continue
        hi, h, idc, dc = found; oc = next((c for c in ('소속', '사업소') if c in h), None)
        for r in rows[hi + 1:]:
            if len(r) <= max(h[idc], h[dc]) or r[h[idc]] is None: continue
            days = parse_days(r[h[dc]])
            if not days: continue
            did = str(r[h[idc]]).strip(); off = str(r[h[oc]]).strip() if oc and len(r) > h[oc] and r[h[oc]] else title
            by_key[(off, did)] = days; by_id.setdefault(did, set()).add(days)
    return by_key, by_id


def apply_day_map(dias, by_key, by_id):
    n = 0
    for d in dias:
        days = by_key.get((d['office'], d['id']))
        if days is None and len(by_id.get(d['id'], ())) == 1: days = next(iter(by_id[d['id']]))
        if days: d['days'] = days; n += 1
    return n


def match_pdf_days(dias, recs, office, strict=True):
    X = {d['id']: d for d in dias if d['office'] == office}
    rep = {'office': office, 'ok': [], 'diff': [], 'noday': [], 'pdf_only': [], 'xr_only': []}; seen = set()
    for r in recs:
        did = str(r['id']).strip(); seen.add(did); d = X.get(did)
        if d is None: rep['pdf_only'].append(did); continue
        days = parse_days(r.get('yoil'))
        if not days: rep['noday'].append(did); continue
        t = r.get('times') or ()
        bad = [n for n, i, cats in PDF_TOTALS if i >= len(t) or _pdf_min(t[i]) != sum(d['mins'].get(c, 0) for c in cats)]
        if not bad or not strict: d['days'] = days; d['days_src'] = 'PDF'
        if bad: rep['diff'].append((did, bad))
        else: rep['ok'].append(did)
    rep['xr_only'] = sorted(set(X) - seen)
    return rep


def pdf_report_text(reps):
    out = []
    for r in reps:
        out.append(f"[{r['office']}] 일치·적용 {len(r['ok'])}개 / 합계 불일치 {len(r['diff'])}개 / 요일 판독 불가 {len(r['noday'])}개 / "
                   f"PDF에만 {len(r['pdf_only'])}개 / 크롤링에만 {len(r['xr_only'])}개")
        for did, bad in r['diff'][:8]: out.append(f"   · {did}: {', '.join(bad)} 합계가 다름")
        if r['pdf_only']: out.append("   · PDF에만 있음: " + ', '.join(r['pdf_only'][:10]))
        if r['xr_only']: out.append("   · 크롤링에만 있음: " + ', '.join(r['xr_only'][:10]))
    return '\n'.join(out)


# ---------------- 통계 양식 (다이아별 분류시간 합계표: '■ 다이아별 상세') ----------------
def _dur_min(v):
    if v is None or v == '': return 0
    if isinstance(v, datetime.timedelta): return round(v.total_seconds() / 60)
    if isinstance(v, datetime.time): return v.hour * 60 + v.minute
    if isinstance(v, (int, float)): return round(v * 1440) if 0 <= v < 2 and not float(v).is_integer() else round(v)
    m = re.match(r'^\s*(\d+):(\d{2})', str(v))
    return int(m[1]) * 60 + int(m[2]) if m else 0


def is_stats_workbook(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            for r in ws.iter_rows(max_col=3, values_only=True):
                if r and isinstance(r[0], str) and '다이아별 상세' in r[0]: return True
        return False
    finally: wb.close()


def parse_stats_workbook(path, log=print):
    """분류별 시간 합계(구속시간·사업시간 포함)만 있는 통계 엑셀 → 다이아 (시각 정보 없음)"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out, extra, seen = [], [], set()
    for ws in wb.worksheets:
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        hi = next((i for i, r in enumerate(rows) if r and r[0] == '다이아번호' and '구속시간' in r), None)
        if hi is None: continue
        h = {str(v).split('\n')[0].strip(): j for j, v in enumerate(rows[hi]) if v not in (None, '')}
        ci0, ci1 = h.get('요일', 3) + 1, h['구속시간']
        cats = [str(rows[hi][j]).strip() for j in range(ci0, ci1) if rows[hi][j]]
        for c in cats:
            if c not in BASE_CATS and c not in extra: extra.append(c)
        biz_j = next((j for k, j in h.items() if k.startswith('사업시간') and '감축' not in k and '(' not in k), None)
        for r in rows[hi + 1:]:
            if not r or r[0] is None: continue
            a = str(r[0]).strip()
            if a.startswith('[') : continue
            if a.startswith('■') or a.startswith('※'): break
            if not isinstance(r[ci1], (datetime.timedelta, int, float, datetime.time)): continue
            key = (ws.title, a)
            if key in seen: continue
            seen.add(key)
            m = {c: 0 for c in BASE_CATS + extra}
            for j in range(ci0, ci1):
                if rows[hi][j]: m[str(rows[hi][j]).strip()] = _dur_min(r[j])
            bound = _dur_min(r[ci1]); biz = _dur_min(r[biz_j]) if biz_j is not None else bound - m.get('휴게', 0)
            notes = '통계 양식(시각 없음)'
            if bound - m.get('휴게', 0) != biz: notes += f' 사업시간차{biz - bound + m.get("휴게", 0):+d}분'
            cw = str(r[h['승무구분']]).strip() if '승무구분' in h and r[h['승무구분']] else ''
            out.append({'office': ws.title, 'id': a, 'crew': cw, 'rows': [], 'days': parse_days(r[h['요일']]) if '요일' in h else None,
                        'pattern': str(r[h['운용']] or '').strip() if '운용' in h else '', 'term': '', 'site': {}, 'src': '통계',
                        'mins': m, 'night': {c: 0 for c in BASE_CATS + extra + ['공백']}, 'night_rows': [], 'a0': 0, 'a1': bound,
                        'n_tail': 0, 'n_head': 0, 'rest_night': 0, 'rest_full': 0, 'rest_night_e': 0, 'rest_full_e': 0,
                        'stype': '', 'etype': '', 'start': 0, 'end': bound % 1440, 'bound': bound, 'biz': biz, 'notes': notes})
    wb.close()
    offs = len({d['office'] for d in out})
    log(f"통계 양식: 소속 {offs}개 · 다이아 {len(out)}개 (분류별 시간 합계만 있어 시각별 점검·종료 정리 변경은 적용 안 됨)")
    return out, BASE_CATS + extra
