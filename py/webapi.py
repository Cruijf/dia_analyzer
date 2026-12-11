# -*- coding: utf-8 -*-
"""브라우저(웹 페이지) ↔ 파이썬 계산 코드 연결부. 모든 함수는 JSON 문자열을 돌려준다."""
import copy, json, os
import excel_rate_analyzer as an

S = {'all': [], 'cats': list(an.BASE_CATS), 'ex': set(), 'formulas': [dict(f) for f in an.DEFAULT_FORMULAS],
     'src': '', 'pdf_items': [], 'model': None, 'mkey': None}


def _j(x): return json.dumps(x, ensure_ascii=False)


def _key(d): return d['office'] + '\t' + d['id']


def _act(): return [d for d in S['all'] if _key(d) not in S['ex']]


def _model():
    act = _act(); k = (len(S['all']), tuple(sorted(S['ex'])), json.dumps(S['formulas'], sort_keys=True, ensure_ascii=False), S.get('ver', 0))
    if S['mkey'] != k:
        S['model'] = an.Model(act, S['cats'], S['formulas']) if act else None; S['mkey'] = k
    return S['model']


def _changed(): S['ver'] = S.get('ver', 0) + 1


def info():
    offs = list(dict.fromkeys(d['office'] for d in S['all']))
    crews = [c for c in an.CREW_ORDER if any(d['crew'] == c for d in S['all'])] + sorted({d['crew'] for d in S['all']} - set(an.CREW_ORDER))
    return {'n': len(S['all']), 'act': len(_act()), 'offices': offs, 'crews': crews, 'cats': S['cats'], 'src': S['src'],
            'has_days': sum(1 for d in S['all'] if d.get('days')), 'specials': an.SPECIALS,
            'pdf_only': bool(S['all']) and all(d.get('src') == 'PDF' for d in S['all']),
            'stats_only': bool(S['all']) and all(d.get('src') == '통계' for d in S['all'])}


def load_xlsx(path, name):
    logs = []
    stats = an.is_stats_workbook(path)
    dias, cats = (an.parse_stats_workbook if stats else an.parse_workbook)(path, log=logs.append)
    if not dias: raise ValueError('다이아를 한 건도 찾지 못했습니다. 시트 형식(블록형/목록형)과 제목 행(다이아번호·구분·출발시각·도착시각)을 확인하세요.')
    S.update(all=dias, cats=cats, ex=set(), src=name); _changed()
    return _j({'log': ' / '.join(logs), 'stats': stats, **info()})


def load_pdfs(paths_json, strict=True, mode='auto'):
    """mode: auto(엑셀이 있으면 요일 보강, 없으면 PDF 단독) / alone(PDF 단독 분석으로 교체)"""
    import schedule_pdf as sp, pdf_dia as pd
    paths = json.loads(paths_json); items = []; logs = []
    for p in paths:
        recs, plan, vf = sp.parse_pdf(p)
        office = an.office_from_pdf(p)
        items.append((office, recs, plan, vf, os.path.basename(p)))
        logs.append(f"{os.path.basename(p)}: {len(recs)}개 다이아 (소속 {office}, 기본계획번호 {plan}, 시행 {vf})")
    has_xl = S['all'] and not all(d.get('src') == 'PDF' for d in S['all'])
    if mode == 'auto' and has_xl:
        reps = []
        for office, recs, *_ in items:
            if not any(d['office'] == office for d in S['all']):
                reps.append({'office': office + ' (엑셀에 같은 소속 없음 — 파일명 앞 글자가 엑셀 시트 이름과 같아야 합니다)', 'ok': [], 'diff': [], 'noday': [],
                             'pdf_only': [str(r['id']) for r in recs], 'xr_only': []}); continue
            reps.append(an.match_pdf_days(S['all'], recs, office, strict))
        _changed()
        return _j({'mode': 'days', 'log': '\n'.join(logs), 'report': an.pdf_report_text(reps), **info()})
    prev = [] if mode == 'alone' or has_xl else S['pdf_items']
    prev = [x for x in prev if x[0] not in {i[0] for i in items}]
    S['pdf_items'] = prev + items
    dias, cats = pd.records_to_dias(S['pdf_items'])
    S.update(all=dias, cats=cats, ex=set(), src=', '.join(i[4] for i in S['pdf_items'])); _changed()
    return _j({'mode': 'alone', 'log': '\n'.join(logs), **info()})


def set_formulas(fjson):
    fs = json.loads(fjson); names = set(S['cats']) | set(an.SPECIALS)
    for f in fs:
        f.setdefault('limit', '')
        try: an.compile_expr(f['expr'], names); an.parse_limit(f['limit'])
        except Exception as ex: raise ValueError(f"계산식 '{f.get('name', '?')}' 오류: {ex}")
    S['formulas'] = fs
    return _j({'ok': True})


def check_formula(fjson):
    f = json.loads(fjson)
    try:
        an.compile_expr(f.get('expr', ''), set(S['cats']) | set(an.SPECIALS)); an.parse_limit(f.get('limit', ''))
        return _j({'ok': True})
    except Exception as ex:
        return _j({'ok': False, 'msg': str(ex)})


def parse_simple(expr):
    r = an.parse_simple_expr(expr, S['cats'])
    return _j(None if r is None else {'w': r[0], 'per': r[1], 'den': r[2]})


def set_excluded(keys_json):
    S['ex'] = set(json.loads(keys_json)) & {_key(d) for d in S['all']}
    return _j(info())


def table():
    """다이아별 표 데이터(전체, 체크 해제 포함). 화면에서 필터·정렬."""
    names = set(S['cats']) | set(an.SPECIALS); plan = []
    for f in S['formulas']:
        try: plan.append((an.compile_expr(f['expr'], names), f.get('fixed'), f.get('tiers'), f.get('end_fix')))
        except Exception: plan.append(None)
    rows = []
    for d in S['all']:
        vals = []
        for pl in plan:
            if pl is None: vals.append(None); continue
            tree, fx, ti, ef = pl; vals.append(an.eval_expr(tree, an.dia_vars(d, fx, ti, ef)))
        rows.append({'k': _key(d), 'on': _key(d) not in S['ex'], 'office': d['office'], 'id': d['id'], 'crew': d['crew'],
                     'days': an.days_text(d.get('days')), 'a0': d['a0'] % 1440, 'a1': d['a1'] % 1440, 'bound': d['bound'], 'biz': d['biz'],
                     'mins': [d['mins'].get(c, 0) for c in S['cats']], 'vals': vals,
                     'stype': d['stype'], 'etype': d['etype'], 'notes': d['notes'], 'pdf': d.get('src') == 'PDF'})
    return _j({'cats': S['cats'], 'fnames': [f['name'] for f in S['formulas']], 'rows': rows})


def detail(k):
    d = next(x for x in S['all'] if _key(x) == k)
    return _j({'office': d['office'], 'id': d['id'], 'crew': d['crew'], 'days': an.days_text(d.get('days')),
               'rows': [{'no': x['no'], 'cat': x['cat'], 'train': '' if x['train'] is None else str(x['train']), 'from': x['from'] or '', 'to': x['to'] or '',
                         's': an.fmt(x['s']), 'e': an.fmt(x['e']), 'dur': an.fmt(x['dur'])} for x in d['rows']],
               'pdf': d.get('src') == 'PDF', 'stats': d.get('src') == '통계', 'mins': {c: v for c, v in d['mins'].items() if v}})


def summary():
    M = _model()
    if M is None: return _j({'rows': [], 'fnames': []})
    return _j({'rows': an.summary_rows(M.dias, S['cats'], S['formulas'], M), 'fnames': [f['name'] for f in S['formulas']],
               'limits': [M.limtxt(i) for i in range(len(S['formulas']))]})


def week(office, crew, peak_by):
    M = _model()
    if M is None: return _j({'groups': []})
    M.peak_by = peak_by; out = []
    for lab, W in an.week_groups(M, office, crew):
        if not W.known: continue
        rows = [{'day': an.DAYS[w] + '요일', 'n': W.rows[w]['n'], 'trains': W.rows[w]['trains'],
                 'vals': [x[0] for x in W.rows[w]['res']], 'over': [bool(W.rows[w]['g'] and W.over(W.rows[w]['g'], i, x[0])) for i, x in enumerate(W.rows[w]['res'])],
                 'peak': w in W.peak} for w in range(7)]
        rows.append({'day': '가중 종합', 'n': len(W.known), 'trains': '-', 'vals': [x[0] for x in W.total],
                     'over': [W.over(W.known, i, x[0]) for i, x in enumerate(W.total)], 'tot': True})
        out.append({'label': lab, 'rows': rows, 'lines': an.week_lines(W), 'unknown': W.unknown, 'total': W.total_n})
    return _j({'groups': out, 'fnames': [f['name'] for f in S['formulas']]})


def export(path, peak_by='n'):
    an.export_excel(path, _act(), S['cats'], S['formulas'], S['src'], None, peak_by)
    return _j({'ok': True})


# ---------------- 시뮬레이션 ----------------
def sim_items(k):
    b = next(x for x in S['all'] if _key(x) == k)
    return _j([['구속시간', b['bound']]] + [[c, b['mins'].get(c, 0)] for c in S['cats'] if b['mins'].get(c, 0) or c in ('휴게', '승계')])


def sim(k, edit_json):
    edit = json.loads(edit_json); act = _act()
    b = next((x for x in act if _key(x) == k), None)
    if b is None: raise ValueError('이 다이아는 계산에서 제외(체크 해제)되어 있습니다.')
    v = copy.deepcopy(b)
    for kk, val in edit.items():
        if kk == '구속시간': v['bound'] = val
        else: v['mins'][kk] = val
    ds0 = copy.deepcopy(act); ds1 = [v if _key(x) == k else x for x in copy.deepcopy(act)]
    m0 = an.Model(ds0, S['cats'], S['formulas']); m1 = an.Model(ds1, S['cats'], S['formulas'])
    p0 = next(x for x in ds0 if _key(x) == k); p1 = next(x for x in ds1 if _key(x) == k)
    g0 = [x for x in ds0 if x['office'] == b['office'] and x['crew'] == b['crew']]
    g1 = [x for x in ds1 if x['office'] == b['office'] and x['crew'] == b['crew']]
    o0 = [x for x in ds0 if x['office'] == b['office']]; o1 = [x for x in ds1 if x['office'] == b['office']]
    out = []
    for i, f in enumerate(S['formulas']):
        # 판정은 그룹 단위만: 승무구분별 기준 → 소속의 같은 승무구분 전체 / 단일 기준 → 소속 전체
        crew_rule = isinstance(m0.specs[i], dict)
        lim = m0.g_limit(g0, i, b['crew']) if crew_rule else m0.g_limit(o0, i, '전체')
        vals = [p0['vals'][i], p1['vals'][i], m0.agg(g0, i)[0], m1.agg(g1, i)[0], m0.agg(o0, i)[0], m1.agg(o1, i)[0]]
        a, z = (vals[2], vals[3]) if crew_rule else (vals[4], vals[5])
        tag = ''
        if lim is not None and z is not None:
            if z > lim: tag = 'over'
            elif a is not None and a > lim: tag = 'fix'
        out.append({'name': f['name'], 'lim': lim, 'vals': vals, 'tag': tag, 'at': 'crew' if crew_rule else 'office'})
    return _j({'rows': out, 'office': b['office'], 'id': b['id'], 'crew': b['crew'], 'bound0': b['bound'], 'bound1': edit.get('구속시간', b['bound'])})


def info_j(): return _j(info())


def base_cats(): return _j(list(an.BASE_CATS))


# ---------------- 2026.12.9 합의 근무기준 점검 ----------------
def rule_homes():
    import rules2026 as R
    return _j(R.home_suggest(S['all']))


def rule_run(homes_json, w0=1380, w1=300, need=300, excl_shunt=True):
    import rules2026 as R
    homes = json.loads(homes_json); night, endc = R.run(_act(), homes, int(w0), int(w1), int(need), bool(excl_shunt))
    S['rule'] = (night, endc)
    cnt = {}
    for r in night:
        c = cnt.setdefault(r['office'], {'office': r['office'], 'target': 0, 'bad': 0, 'end_in': 0})
        if r['status'] == '제외': c['excl'] = c.get('excl', 0) + 1; continue
        c['target'] += 1; c['bad'] += r['status'] == '미달'
    for r in endc:
        if r['cat'] == '입고정리': cnt.setdefault(r['office'], {'office': r['office'], 'target': 0, 'bad': 0, 'end_in': 0})['end_in'] += 1
    return _j({'night': night, 'end': endc, 'counts': list(cnt.values())})


def rule_compare(path):
    import rules2026 as R
    if not S.get('rule'): raise ValueError('먼저 [점검 실행]을 누르세요.')
    U = R.read_union(path)
    if not U['night'] and not U['end']: raise ValueError('조합 자료 양식(사업소·승무사업 열)을 찾지 못했습니다.')
    return _j(R.compare(_act(), *S['rule'], U))


def rule_export(path):
    import rules2026 as R
    if not S.get('rule'): raise ValueError('먼저 [점검 실행]을 누르세요.')
    R.export(path, *S['rule']); return _j({'ok': True})
