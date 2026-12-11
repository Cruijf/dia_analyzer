# -*- coding: utf-8 -*-
"""[웹용] 승무원행로표 PDF 해석 — PC 프로그램 schedule_converter.py 의 parse_pdf 부분만 옮긴 파일(화면·reportlab 제외)."""
import os
import re
import pdfplumber

DIA_ID_PATTERN = r'(?:\d{2}(?:\d{3}|[A-Z]\d{2})|[A-Z]\d{4})'
ID_RE = re.compile('^' + DIA_ID_PATTERN + '$')
TIME_RE = re.compile(r'\d{2}:\d{2}')
TIME_LINE_RE = re.compile(r'^\d{2}:\d{2}(\s+\d{2}:\d{2})?$')


def hhmm_to_minutes(hhmm):
    h, m = hhmm.split(':')
    return int(h) * 60 + int(m)


def classify_label(label):
    if label is None:
        return '입환'
    label = label.strip()
    if label.startswith('('):
        return '편승'
    if re.match(r'^[LH]\d', label):
        return '출고운전'
    if re.match(r'^M\d', label):
        return '입고운전'
    if label == '감' or label.startswith('감 '):
        return '감시'
    if TIME_RE.search(label):
        return '확인필요'
    return '운전'


DEPOT_LABEL_RE = re.compile(r'^[LH]\d')


def count_depot_departures(blob, start_type):
    lines = [l.strip() for l in blob.split('\n') if l.strip()]
    body = lines[2:] if len(lines) >= 3 else []
    count = sum(1 for l in body if DEPOT_LABEL_RE.match(l))
    if start_type == '입환':
        count += 1
    return count


def analyze_detail_blob(blob):
    lines = [l.strip() for l in blob.split('\n') if l.strip()]
    if len(lines) < 3:
        return None
    header = lines[1]
    body = lines[2:]
    time_idxs = [i for i, l in enumerate(body) if TIME_RE.search(l)]
    if not time_idxs:
        return None
    first_idx = time_idxs[0]
    first_times = TIME_RE.findall(body[first_idx])
    start_raw = min(first_times, key=hhmm_to_minutes)
    label_start = None
    if first_idx - 1 >= 0 and not TIME_LINE_RE.match(body[first_idx - 1]):
        label_start = body[first_idx - 1]
    elif first_idx + 1 < len(body) and not TIME_LINE_RE.match(body[first_idx + 1]):
        label_start = body[first_idx + 1]
    last_idx = time_idxs[-1]
    last_times = TIME_RE.findall(body[last_idx])
    end_raw = max(last_times, key=hhmm_to_minutes)
    label_end = None
    if last_idx + 1 < len(body) and not TIME_LINE_RE.match(body[last_idx + 1]):
        label_end = body[last_idx + 1]
    elif last_idx - 1 >= 0 and not TIME_LINE_RE.match(body[last_idx - 1]):
        label_end = body[last_idx - 1]
    return {'header': header, 'start_time': start_raw, 'start_type': classify_label(label_start),
            'start_label': label_start or '', 'end_time': end_raw, 'end_type': classify_label(label_end),
            'end_label': label_end or ''}


WEEKDAY_RE = re.compile(r'(매일|[월화수목금토일](\s*[월화수목금토일])*)')
KM_RE = re.compile(r'(\d+(?:\.\d+)?)\s*Km', re.IGNORECASE)
ALT_ID_RE = re.compile(DIA_ID_PATTERN)


def parse_meta_blob(text):
    scan_text = text.replace('요일', ' ')
    yoil = ''
    m2 = WEEKDAY_RE.search(scan_text)
    if m2:
        yoil = m2.group(1).strip()
    km = ''
    mk = KM_RE.search(text)
    if mk:
        km = mk.group(1)
    wondia = ''
    ids = list(ALT_ID_RE.finditer(text))
    if ids:
        idx = ids[0].start()
        snippet = text[idx:idx + 30].strip()
        wondia = snippet.split('원다이아')[0].strip()
    return yoil, km, wondia


def _pick_main_table(page):
    tables = page.find_tables()
    if not tables:
        return None

    def has_dia_id(t):
        try:
            rows = t.extract()
        except Exception:
            return False
        for row in rows:
            col0 = row[0] if row else None
            if col0 and ID_RE.match(col0.split('\n')[0].strip()):
                return True
        return False
    candidates = [t for t in tables if has_dia_id(t)] or tables
    return max(candidates, key=lambda t: (t.bbox[3] - t.bbox[1]) * (t.bbox[2] - t.bbox[0]))


def _detect_standby_positions(page, row_bbox, x_max=320):
    result = {'start': False, 'end': False}
    if row_bbox is None:
        return result
    x0, top, x1, bottom = row_bbox
    height = bottom - top
    if height <= 0:
        return result
    for l in page.lines:
        try:
            dash_info = l.get('dash')
            if not dash_info:
                continue
            dash_array = dash_info[0] if isinstance(dash_info, (list, tuple)) else None
            if not dash_array:
                continue
            if l['x0'] >= x_max or l['x1'] >= x_max:
                continue
            line_top = l['top']
            if not (top <= line_top <= bottom):
                continue
            rel = (line_top - top) / height
            if rel < 0.4:
                result['start'] = True
            elif rel > 0.6:
                result['end'] = True
        except (TypeError, KeyError, IndexError):
            continue
    return result


def parse_pdf(pdf_path, log=lambda msg: None):
    records = []
    plan_no = ''
    valid_from = ''
    source_file = os.path.basename(pdf_path)
    with pdfplumber.open(pdf_path) as pdf:
        total_pages = len(pdf.pages)
        for pno, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ''
            if not plan_no:
                m = re.search(r'기본계획번호\s*:?\s*(\S+)', text)
                if m:
                    plan_no = m.group(1)
                m2 = re.search(r'시행\s*일자\s*:?\s*(\S+\s*~\s*\S+)', text)
                if m2:
                    valid_from = m2.group(1)
            crew_type = ''
            mct = re.search(r'승무대상구분\s*:?\s*(\S+)', text)
            if mct:
                crew_type = mct.group(1)
            table = _pick_main_table(page)
            if table is None:
                log(f'[{pno}/{total_pages}] 표를 찾지 못함 - 건너뜀')
                continue
            rows = table.extract()
            row_objs = table.rows
            page_ids = []
            i, n = 0, len(rows)
            while i < n:
                col0 = rows[i][0] if rows[i] else None
                first_line = col0.split('\n')[0].strip() if col0 else ''
                if col0 and ID_RE.match(first_line):
                    dia_id = first_line
                    other = rows[i][1:] if len(rows[i]) > 1 else []
                    raw6 = tuple((other[k] or '').strip() if k < len(other) else '' for k in range(6))
                    gye_night = (other[6] or '').strip() if len(other) > 6 else ''
                    gn_parts = gye_night.split('\n')
                    gye = gn_parts[0] if len(gn_parts) > 0 else ''
                    night = gn_parts[1] if len(gn_parts) > 1 else ''
                    times6 = (raw6[0], night, raw6[1], raw6[2], raw6[3], raw6[4])
                    daegi = raw6[5]
                    meta_text = ''
                    j = i + 1
                    while j < n:
                        c0 = rows[j][0] if rows[j] else None
                        c0_first = c0.split('\n')[0].strip() if c0 else ''
                        if c0 and ID_RE.match(c0_first):
                            break
                        meta_text += ' ' + ' '.join((c or '').replace('\n', ' ') for c in rows[j] if c)
                        j += 1
                    yoil, km, wondia = parse_meta_blob(meta_text)
                    detail = analyze_detail_blob(col0)
                    if detail:
                        try:
                            row_bbox = row_objs[i].bbox if i < len(row_objs) else None
                            standby = _detect_standby_positions(page, row_bbox)
                        except Exception:
                            standby = {'start': False, 'end': False}
                        if detail['start_type'] == '입환' and standby['start']:
                            detail['start_type'] = '비상대기'
                        if detail['end_type'] == '입환' and standby['end']:
                            detail['end_type'] = '비상대기'
                    rec = {'plan_no': plan_no, 'page': pno, 'id': dia_id, 'depot_code': dia_id[:2],
                           'source_file': source_file, 'times': times6, 'gye': gye, 'daegi': daegi,
                           'yoil': yoil, 'daeche': km, 'wondia': wondia, 'crew_type': crew_type,
                           'depot_departure_count': 0}
                    if detail:
                        rec.update(detail)
                        rec['depot_departure_count'] = count_depot_departures(col0, detail['start_type'])
                        rec['actual_start'], rec['actual_end'] = detail['start_time'], detail['end_time']
                    else:
                        rec.update({'header': '', 'start_time': '', 'start_type': '확인필요', 'start_label': '',
                                    'end_time': '', 'end_type': '확인필요', 'end_label': '',
                                    'actual_start': '', 'actual_end': ''})
                    records.append(rec)
                    page_ids.append(dia_id)
                    i = j
                else:
                    i += 1
            log(f'[{pno}/{total_pages}] {len(page_ids)}개 다이아' if page_ids else f'[{pno}/{total_pages}] 다이아 없음')
    return records, plan_no, valid_from
