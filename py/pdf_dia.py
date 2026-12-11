# -*- coding: utf-8 -*-
"""[웹용] PDF 행로표 단독 분석 — PC 프로그램 pdf_dia.py 의 핵심 부분(스냅샷 파일 저장 제외).
※ PDF에는 구간별 상세가 없고 합계만 있으므로 합계 기준으로 계산합니다."""
import excel_rate_analyzer as an

START_RULE, END_RULE = {'편승': -40, '출고운전': -60}, {'편승': 20, '입고운전': 30}


def crew_norm(t):
    for k in ('1인승', '2인승', '혼합승'):
        if k in str(t or ''): return k
    return str(t or '').replace('기관사', '').strip() or '미상'


def _m(x):
    v = an._pdf_min(x)
    return 0 if v is None else v


def rec_to_dia(r, office, valid_from=''):
    t = list(r.get('times') or []) + [''] * 6
    cats = list(an.BASE_CATS)
    mins = {c: 0 for c in cats}
    mins.update({'운전': _m(t[0]), '야간': _m(t[1]), '편승': _m(t[2]), '감시': _m(t[3]), '준비': _m(t[4]), '정리': _m(t[5])})
    mins['승계'] = _m(r.get('daegi'))
    gye = _m(r.get('gye'))
    st, et = an._pdf_min(r.get('start_time')), an._pdf_min(r.get('end_time'))
    notes = []
    if st is not None and et is not None:
        a0 = (st + START_RULE.get(r.get('start_type'), 0)) % 1440
        e1 = et + END_RULE.get(r.get('end_type'), 0)
        bound = (e1 - a0) % 1440
        if bound < gye: bound = gye; notes.append('출퇴근 보정')
    else:
        a0, bound = 0, gye; notes.append('출퇴근 없음')
    mins['휴게'] = bound - gye
    night = {c: 0 for c in cats}; night['공백'] = 0
    return {'office': office, 'id': str(r['id']).strip(), 'crew': crew_norm(r.get('crew_type')), 'rows': [],
            'days': an.parse_days(r.get('yoil')), 'pattern': '', 'term': valid_from, 'site': {}, 'src': 'PDF',
            'mins': mins, 'night': night, 'night_rows': [], 'a0': a0, 'a1': a0 + bound, 'n_tail': 0, 'n_head': 0,
            'rest_night': 0, 'rest_full': 0, 'rest_night_e': 0, 'rest_full_e': 0,
            'stype': r.get('start_type', ''), 'etype': r.get('end_type', ''),
            'start': a0, 'end': (a0 + bound) % 1440, 'bound': bound, 'biz': gye, 'notes': ' '.join(notes)}


def records_to_dias(items):
    """items: [(office, records, plan_no, valid_from, filename)] → (dias, cats)"""
    out, seen = [], set()
    for office, recs, _plan, valid_from, _fn in items:
        for r in recs:
            k = (office, str(r['id']).strip())
            if k in seen: continue
            seen.add(k); out.append(rec_to_dia(r, office, valid_from))
    return out, list(an.BASE_CATS)
