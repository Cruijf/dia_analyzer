'use strict';
// ───────── 공통 ─────────
const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const hm = m => m == null ? '' : (m < 0 ? '-' : '') + Math.floor(Math.abs(m) / 60) + ':' + String(Math.round(Math.abs(m)) % 60).padStart(2, '0');
const f2 = v => v == null ? '-' : Number(v).toFixed(2);
const store = { get(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} } };
const XCREW_DIA_URL = 'https://xcrew.korail.com/extrCrewMg/extrCrewDiaList.do';

// ───────── 계산 엔진(작업자) ─────────
const W = new Worker('worker.js?v=5');
let seq = 0; const wait = {};
W.onmessage = ({ data }) => {
  if (data.kind === 'progress') { $('#ldT').textContent = data.text; $('#ldB').style.width = data.pct + '%'; }
  else if (data.kind === 'ready') onReady();
  else if (data.kind === 'fatal') { $('#ldT').innerHTML = '계산 엔진을 불러오지 못했습니다.<br><small>' + esc(data.error) + '</small><br>페이지를 새로고침(F5) 해 보세요. 회사 보안 프로그램이 막는 경우 Chrome/Edge 최신 버전을 사용하세요.'; $('.spin').style.display = 'none'; }
  else if (data.kind === 'result') { const p = wait[data.id]; delete wait[data.id]; data.error ? p.no(new Error(data.error)) : p.ok(data); }
};
function api(fn, args = [], opt = {}) {
  return new Promise((ok, no) => {
    const id = ++seq; wait[id] = { ok: d => ok(opt.readBack ? d : d.result), no };
    const files = opt.files || [];
    W.postMessage({ id, fn, args, files, readBack: opt.readBack }, files.map(f => f.buf));
  });
}
let busyN = 0;
async function busy(text, job) {
  busyN++; $('#loading').classList.remove('off'); $('#ldT').textContent = text; $('#ldB').parentElement.style.display = 'none';
  try { return await job(); }
  catch (e) { alert('오류: ' + e.message); throw e; }
  finally { if (--busyN === 0) $('#loading').classList.add('off'); }
}

// ───────── 상태 ─────────
const st = { info: null, cats: [], F: [], fi: 0, tbl: null, dirty: true, ex: new Set(), sort: null, rtab: 'sum', simK: null, simBase: {} };
const DEF_F = [
  { name: '승무율', expr: '(운전+입환+감시*0.5+편승*0.5)/사업시간*100', limit: '1인승=50,혼합승=55,2인승=55' },
  { name: '구속율', expr: '구속시간/사업시간*100', limit: '115' }];

async function onReady() {
  $('#loading').classList.add('off'); $('#ldB').parentElement.style.display = '';
  st.cats = await api('base_cats');
  st.F = store.get('cd_formulas', DEF_F);
  try { await api('set_formulas', [JSON.stringify(st.F)]); }
  catch (e) { st.F = DEF_F.map(x => ({ ...x })); await api('set_formulas', [JSON.stringify(st.F)]); }
  renderFList(); pickF(0); setStatus();
  fetch('presets.json').then(r => r.json()).then(p => {
    st.presets = p; $('#preset').innerHTML += p.map((f, i) => `<option value="${i}">${esc(f.name)}</option>`).join('') + '<option value="all">▶ 모음 전체로 바꾸기</option>';
  }).catch(() => {});
}
function setStatus() {
  const i = st.info;
  $('#status').textContent = i && i.n ? `${i.src} · 다이아 ${i.act}/${i.n}개 · 소속 ${i.offices.length}곳` + (i.has_days ? ` · 요일 ${i.has_days}개` : '') : '자료를 불러오세요';
  $$('nav button[data-t=res], nav button[data-t=sim], nav button[data-t=rule]').forEach(b => b.disabled = !(i && i.n));
}
function changed() { st.dirty = true; st.tbl = null; st.rule = null; }

// ───────── 탭 ─────────
$$('nav button').forEach(b => b.onclick = () => showTab(b.dataset.t));
function showTab(t) {
  $$('nav button').forEach(b => b.classList.toggle('on', b.dataset.t === t));
  $$('.tab').forEach(s => s.classList.toggle('on', s.id === 't-' + t));
  if (t === 'res') refreshRes();
  if (t === 'sim') fillSimSel();
  if (t === 'rule') initRule();
}

// ───────── ① 불러오기 ─────────
function dropZone(zone, input, handler) {
  zone.onclick = () => input.click();
  input.onchange = () => { if (input.files.length) handler([...input.files]); input.value = ''; };
  zone.ondragover = e => { e.preventDefault(); zone.classList.add('hot'); };
  zone.ondragleave = () => zone.classList.remove('hot');
  zone.ondrop = e => { e.preventDefault(); zone.classList.remove('hot'); handler([...e.dataTransfer.files]); };
}
const toBuf = async (f, dir) => ({ path: '/data/' + f.name.replace(/[\\/]/g, '_'), buf: await f.arrayBuffer() });

dropZone($('#dropX'), $('#fX'), async files => {
  const f = files.find(x => /\.xls[xm]$/i.test(x.name));
  if (!f) return alert('엑셀(.xlsx) 파일을 골라 주세요.');
  const fb = await toBuf(f);
  const r = await busy('엑셀 읽는 중… ' + f.name, () => api('load_xlsx', [fb.path, f.name], { files: [fb] }));
  afterLoad(r); showLog('#logX', `✔ ${f.name}\n${r.log}`);
});
dropZone($('#dropP'), $('#fP'), async files => {
  const pdfs = files.filter(x => /\.pdf$/i.test(x.name));
  if (!pdfs.length) return alert('PDF 파일을 골라 주세요.');
  const fbs = await Promise.all(pdfs.map(f => toBuf(f)));
  const mode = $('input[name=pm]:checked').value;
  const r = await busy(`PDF ${pdfs.length}개 분석 중… (파일당 수 초)`, () =>
    api('load_pdfs', [JSON.stringify(fbs.map(x => x.path)), $('#strict').checked, mode], { files: fbs }));
  afterLoad(r);
  showLog('#logP', r.mode === 'days' ? `✔ 운행요일 보강\n${r.log}\n\n${r.report}` : `✔ PDF 단독 분석\n${r.log}`);
});
function showLog(sel, t) { const e = $(sel); e.hidden = false; e.textContent = t; }
async function afterLoad(r) {
  st.info = r; st.cats = r.cats; st.ex = new Set(); changed(); setStatus();
  try { await api('set_formulas', [JSON.stringify(st.F)]); $('#eMsg').textContent = ''; }
  catch (e) { alert('저장된 계산식이 이 자료와 맞지 않습니다: ' + e.message + '\n② 계산식 설정에서 고쳐 주세요.'); }
  renderCats(); pickF(st.fi);
}

// xcrew 연결 테스트 (회사 PC에서 확인용)
$('#xTest').onclick = async () => {
  const out = []; const t = Date.now();
  try {
    const r = await fetch(XCREW_DIA_URL, { credentials: 'include', mode: 'cors' });
    out.push(`① 직접 조회: 성공 (HTTP ${r.status}) — 웹에서 바로 가져오기 가능성 있음`);
  } catch (e) { out.push('① 직접 조회: 차단됨 (브라우저 보안·CORS) — ' + e.message); }
  try {
    await fetch(XCREW_DIA_URL, { mode: 'no-cors', credentials: 'include' });
    out.push('② 접속 여부: 서버에 닿음 (이 PC는 xcrew 접속 가능, 내용은 읽을 수 없음)');
  } catch (e) { out.push('② 접속 여부: 서버에 닿지 않음 (사내망이 아니거나 주소 차단) — ' + e.message); }
  out.push(`(${Date.now() - t}ms) 이 결과를 그대로 복사해 전달해 주세요.`);
  showLog('#logXc', out.join('\n'));
};

// ───────── ② 계산식 ─────────
function renderFList() {
  $('#flist').innerHTML = st.F.map((f, i) => `<div class="fitem${i === st.fi ? ' on' : ''}" data-i="${i}"><span class="nm">${esc(f.name)}</span><span class="ex">${esc(f.expr)}</span><span class="pill">${esc(f.limit || '기준 없음')}</span></div>`).join('');
  $$('#flist .fitem').forEach(e => e.onclick = () => pickF(+e.dataset.i));
}
function renderCats() {
  $('#eCats').innerHTML = st.cats.map(c => `<label><input type="checkbox" data-c="${esc(c)}"> ${esc(c)} <input type="number" step="0.1" min="0" value="1" data-w="${esc(c)}"></label>`).join('');
  $$('#eCats input').forEach(e => e.oninput = buildExpr);
}
async function pickF(i) {
  st.fi = Math.max(0, Math.min(i, st.F.length - 1)); renderFList();
  if (!$('#eCats').children.length) renderCats();
  const f = st.F[st.fi]; if (!f) return;
  $('#eName').value = f.name; $('#eExpr').value = f.expr; $('#eLim').value = f.limit || '';
  $('#eCuts').value = f.tiers ? f.tiers.cuts.join(',') : ''; $('#eCnts').value = f.tiers ? f.tiers.counts.join(',') : '';
  $('#eFix').value = Object.entries(f.fixed || {}).map(([k, v]) => k + '=' + v).join(', ');
  $('#eEnd').value = Object.entries(f.end_fix || {}).map(([k, v]) => k + '=' + v).join(', ');
  $('#eMsg').textContent = ''; await syncBuilder();
}
async function syncBuilder() {
  const p = await api('parse_simple', [$('#eExpr').value]);
  $$('#eCats input[type=checkbox]').forEach(c => c.checked = false);
  $$('#eCats input[type=number]').forEach(n => n.value = 1);
  $('#ePer').value = ''; $('#eDen').value = '사업시간';
  const on = !!p; $('#eCats').style.opacity = on ? 1 : .5; $('#ePer').disabled = !on;
  if (!p) { $('#eMsg').className = 'msg'; $('#eMsg').textContent = '이 식은 직접 입력식입니다 (체크 상자로는 표시할 수 없음).'; return; }
  for (const [c, w] of Object.entries(p.w)) {
    const cb = $(`#eCats input[data-c="${CSS.escape(c)}"]`); if (cb) { cb.checked = true; $(`#eCats input[data-w="${CSS.escape(c)}"]`).value = w; }
  }
  if (p.per) $('#ePer').value = p.per; $('#eDen').value = p.den;
}
function buildExpr() {
  const parts = $$('#eCats input[type=checkbox]').filter(c => c.checked).map(c => {
    const w = parseFloat($(`#eCats input[data-w="${CSS.escape(c.dataset.c)}"]`).value);
    return isNaN(w) || w === 1 ? c.dataset.c : c.dataset.c + '*' + w;
  });
  const per = parseFloat($('#ePer').value); if (per > 0) parts.push('출고횟수*' + per);
  if (!parts.length) return;
  $('#eExpr').value = (parts.length > 1 ? '(' + parts.join('+') + ')' : parts[0]) + '/' + $('#eDen').value + '*100';
  $('#eCats').style.opacity = 1;
}
$('#ePer').oninput = buildExpr; $('#eDen').onchange = buildExpr;
let syncT; $('#eExpr').oninput = () => { clearTimeout(syncT); syncT = setTimeout(syncBuilder, 600); };
function readEditor() {
  const f = { name: $('#eName').value.trim() || '이름 없음', expr: $('#eExpr').value.trim(), limit: $('#eLim').value.trim() };
  const cuts = $('#eCuts').value.split(',').map(Number).filter(x => !isNaN(x) && $('#eCuts').value.trim());
  const cnts = $('#eCnts').value.split(',').map(Number).filter(x => !isNaN(x) && $('#eCnts').value.trim());
  if (cuts.length || cnts.length) {
    if (cnts.length !== cuts.length + 1) throw new Error('출고횟수 구간: 횟수 개수는 경계 개수보다 1개 많아야 합니다.');
    f.tiers = { cuts, counts: cnts };
  }
  const fx = {};
  for (const p of $('#eFix').value.split(',').map(s => s.trim()).filter(Boolean)) {
    const m = p.match(/^(.+?)\s*=\s*([\d.]+)$/); if (!m) throw new Error('고정 시간 형식: 항목=분 (예: 출고준비=40)'); fx[m[1]] = +m[2];
  }
  if (Object.keys(fx).length) f.fixed = fx;
  const ef = {};
  for (const p of $('#eEnd').value.split(',').map(s => s.trim()).filter(Boolean)) {
    const m = p.match(/^(정리|편승정리|입고정리)\s*=\s*([\d.]+)$/); if (!m) throw new Error('종료 정리시간 형식: 정리=15, 편승정리=15, 입고정리=20'); ef[m[1]] = +m[2];
  }
  if (Object.keys(ef).length) f.end_fix = ef;
  return f;
}
async function saveF(nf, msg) {
  await api('set_formulas', [JSON.stringify(nf)]);
  st.F = nf; store.set('cd_formulas', nf); changed(); renderFList();
  if (msg) { $('#eMsg').className = 'msg ok'; $('#eMsg').textContent = msg; }
}
$('#eApply').onclick = async () => {
  try {
    const f = readEditor(); const chk = await api('check_formula', [JSON.stringify(f)]);
    if (!chk.ok) throw new Error(chk.msg);
    const nf = st.F.slice(); nf[st.fi] = f; await saveF(nf, '✔ 적용했습니다');
  } catch (e) { $('#eMsg').className = 'msg bad'; $('#eMsg').textContent = '✖ ' + e.message; }
};
$('#fAdd').onclick = async () => { const nf = [...st.F, { name: '새 계산식', expr: '구속시간/사업시간*100', limit: '' }]; await saveF(nf); pickF(nf.length - 1); };
$('#fCopy').onclick = async () => { const nf = st.F.slice(); nf.splice(st.fi + 1, 0, JSON.parse(JSON.stringify({ ...st.F[st.fi], name: st.F[st.fi].name + ' (복사)' }))); await saveF(nf); pickF(st.fi + 1); };
$('#fDel').onclick = async () => { if (st.F.length < 2) return alert('계산식은 1개 이상 있어야 합니다.'); if (!confirm(`'${st.F[st.fi].name}'을(를) 삭제할까요?`)) return; const nf = st.F.slice(); nf.splice(st.fi, 1); await saveF(nf); pickF(st.fi); };
const move = d => async () => { const j = st.fi + d; if (j < 0 || j >= st.F.length) return; const nf = st.F.slice(); [nf[st.fi], nf[j]] = [nf[j], nf[st.fi]]; await saveF(nf); pickF(j); };
$('#fUp').onclick = move(-1); $('#fDn').onclick = move(1);
$('#fReset').onclick = async () => { if (confirm('계산식을 처음 상태(승무율·구속율)로 되돌릴까요?')) { await saveF(DEF_F.map(x => ({ ...x }))); pickF(0); } };
$('#preset').onchange = async e => {
  const v = e.target.value; e.target.value = ''; if (!v || !st.presets) return;
  try {
    if (v === 'all') { if (!confirm('지금 목록을 모음 전체로 바꿀까요?')) return; await saveF(JSON.parse(JSON.stringify(st.presets))); pickF(0); }
    else { const nf = [...st.F, JSON.parse(JSON.stringify(st.presets[+v]))]; await saveF(nf); pickF(nf.length - 1); }
  } catch (er) { alert(er.message); }
};
$('#fSave').onclick = () => download(new Blob([JSON.stringify(st.F, null, 1)], { type: 'application/json' }), '계산식.json');
$('#fOpen').onclick = () => $('#fJ').click();
$('#fJ').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { const nf = JSON.parse(await f.text()); if (!Array.isArray(nf) || !nf.length) throw new Error('계산식 목록 형식이 아닙니다'); await saveF(nf, '✔ 불러왔습니다'); pickF(0); }
  catch (er) { alert('불러오기 실패: ' + er.message); }
};

// ───────── ③ 결과 ─────────
$$('#rtabs button').forEach(b => b.onclick = () => { st.rtab = b.dataset.r; $$('#rtabs button').forEach(x => x.classList.toggle('on', x === b)); ['sum', 'dia', 'week'].forEach(k => $('#r-' + k).hidden = k !== st.rtab); refreshRes(); });
async function refreshRes() {
  if (!st.info || !st.info.n) return;
  if (!st.tbl) st.tbl = await busy('계산 중…', () => api('table'));
  $('#cnt').textContent = `계산 포함 ${st.tbl.rows.length - st.ex.size} / ${st.tbl.rows.length}개`;
  if (st.rtab === 'sum') await renderSum();
  if (st.rtab === 'dia') renderDia();
  if (st.rtab === 'week') await renderWeek();
}
async function renderSum() {
  const s = await busy('종합 계산 중…', () => api('summary'));
  $('#limTxt').textContent = s.fnames.map((n, i) => `${n} ${s.limits[i]}`).join(' / ');
  let h = '<tr><th>소속</th><th>구분</th><th>다이아</th><th>평균 구속</th><th>평균 사업</th>' + s.fnames.map(n => `<th>${esc(n)}</th>`).join('') + '</tr>';
  for (const r of s.rows) {
    const cls = r[0] === '전체' ? (r[1] === '전체' ? 'g2' : 'g2') : (r[1] === '전체' ? 'g1' : '');
    h += `<tr class="${cls}"><td>${esc(r[0])}</td><td>${esc(r[1])}</td><td>${r[2]}</td><td>${r[3]}</td><td>${r[4]}</td>`;
    for (let i = 0; i < s.fnames.length; i++) { const v = r[5 + i * 2], o = r[6 + i * 2]; h += `<td class="${o ? 'over' : ''}">${f2(v)}</td>`; }
    h += '</tr>';
  }
  $('#sumT').innerHTML = h;
}
function fillSel(sel, items, keep) { const v = $(sel).value; $(sel).innerHTML = items.map(x => `<option>${esc(x)}</option>`).join(''); if (keep && items.includes(v)) $(sel).value = v; }
function renderDia() {
  const T = st.tbl; fillSel('#dOff', ['전체 소속', ...st.info.offices], true); fillSel('#dCrew', ['전체 승무', ...st.info.crews], true);
  const off = $('#dOff').value, crew = $('#dCrew').value, q = $('#dQ').value.trim();
  let rows = T.rows.filter(r => (off === '전체 소속' || r.office === off) && (crew === '전체 승무' || r.crew === crew) && (!q || String(r.id).includes(q)));
  const cols = [['on', '포함'], ['office', '소속'], ['id', '다이아'], ['crew', '승무'], ['days', '요일'], ['a0', '출근'], ['a1', '퇴근'], ['bound', '구속'], ['biz', '사업'], ...T.fnames.map((n, i) => ['v' + i, n])];
  if (st.sort) { const [k, d] = st.sort; const g = r => k[0] === 'v' && k !== 'vals' ? r.vals[+k.slice(1)] : r[k];
    rows = rows.slice().sort((a, b) => { const x = g(a), y = g(b); return (x == null) - (y == null) || (x < y ? -d : x > y ? d : 0); }); }
  st.view = rows;
  let h = '<tr>' + cols.map(([k, n]) => `<th class="s" data-k="${k}">${esc(n)}${st.sort && st.sort[0] === k ? (st.sort[1] > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('') + '</tr>';
  for (const r of rows) {
    const on = !st.ex.has(r.k);
    h += `<tr class="click${on ? '' : ' off'}" data-k="${esc(r.k)}"><td><input type="checkbox" ${on ? 'checked' : ''}></td><td>${esc(r.office)}</td><td>${esc(r.id)}${r.pdf ? ' <span class="pill">PDF</span>' : ''}</td><td>${esc(r.crew)}</td><td>${esc(r.days)}</td><td>${hm(r.a0)}</td><td>${hm(r.a1)}</td><td>${hm(r.bound)}</td><td>${hm(r.biz)}</td>`
      + r.vals.map(v => `<td>${f2(v)}</td>`).join('') + '</tr>';
  }
  $('#diaT').innerHTML = h || '<tr><td>해당 다이아가 없습니다</td></tr>';
  $$('#diaT th.s').forEach(th => th.onclick = () => { const k = th.dataset.k; st.sort = st.sort && st.sort[0] === k ? (st.sort[1] > 0 ? [k, -1] : null) : [k, 1]; renderDia(); });
  $$('#diaT tr.click').forEach(tr => tr.onclick = e => {
    if (e.target.type === 'checkbox') { e.target.checked ? st.ex.delete(tr.dataset.k) : st.ex.add(tr.dataset.k); tr.classList.toggle('off', !e.target.checked); pushEx(); }
    else showDetail(tr.dataset.k);
  });
}
['#dOff', '#dCrew'].forEach(s => $(s).onchange = renderDia);
let qT; $('#dQ').oninput = () => { clearTimeout(qT); qT = setTimeout(renderDia, 250); };
$('#dAll').onclick = () => { st.view.forEach(r => st.ex.delete(r.k)); pushEx(); renderDia(); };
$('#dNone').onclick = () => { st.view.forEach(r => st.ex.add(r.k)); pushEx(); renderDia(); };
let exT;
function pushEx() {
  clearTimeout(exT); exT = setTimeout(async () => { st.info = await api('set_excluded', [JSON.stringify([...st.ex])]); setStatus(); $('#cnt').textContent = `계산 포함 ${st.info.act} / ${st.info.n}개`; }, 300);
}
async function showDetail(k) {
  const d = await api('detail', [k]);
  $('#mT').textContent = `${d.office} ${d.id} (${d.crew}${d.days ? ' · ' + d.days : ''})`;
  $('#mB').innerHTML = (d.pdf || d.stats ? `<p class="hint">${d.pdf ? 'PDF' : '통계 엑셀'}에서 읽은 다이아는 항목별 합계만 있습니다.</p>` : '') +
    (d.rows.length ? '<div class="tw"><table><tr><th>순번</th><th>구분</th><th>열차</th><th>출발역</th><th>도착역</th><th>출발</th><th>도착</th><th>시간</th></tr>' +
      d.rows.map(r => `<tr><td>${esc(r.no)}</td><td>${esc(r.cat)}</td><td>${esc(r.train)}</td><td>${esc(r.from)}</td><td>${esc(r.to)}</td><td>${r.s}</td><td>${r.e}</td><td>${r.dur}</td></tr>`).join('') + '</table></div>' : '') +
    '<p><b>항목별 합계</b> ' + Object.entries(d.mins).map(([c, v]) => `<span class="pill">${esc(c)} ${hm(v)}</span>`).join(' ') + '</p>';
  $('#modal').classList.add('on');
}
$('#mX').onclick = () => $('#modal').classList.remove('on');
$('#modal').onclick = e => { if (e.target.id === 'modal') $('#modal').classList.remove('on'); };
async function renderWeek() {
  fillSel('#wOff', ['전체', ...st.info.offices], true); fillSel('#wCrew', ['전체', ...st.info.crews], true);
  if (!st.info.has_days) { $('#weekBox').innerHTML = '<p class="hint">운행요일 정보가 없습니다. ① 에서 PDF를 함께 불러오면 요일별 분석을 할 수 있습니다.</p>'; return; }
  const w = await busy('요일별 계산 중…', () => api('week', [$('#wOff').value, $('#wCrew').value, $('#wPeak').value]));
  $('#weekBox').innerHTML = w.groups.map(g => `<h3>${esc(g.label)}</h3><div class="tw"><table><tr><th>요일</th><th>운행 다이아</th><th>운전 구간</th>${w.fnames.map(n => `<th>${esc(n)}</th>`).join('')}</tr>` +
    g.rows.map(r => `<tr class="${r.tot ? 'tot' : r.peak ? 'peak' : ''}"><td>${r.day}${r.peak ? ' ★' : ''}</td><td>${r.n}</td><td>${r.trains}</td>${r.vals.map((v, i) => `<td class="${r.over[i] ? 'over' : ''}">${f2(v)}</td>`).join('')}</tr>`).join('') +
    `</table></div><p class="hint">${g.lines.map(esc).join('<br>')}${g.unknown ? `<br>요일 정보 없는 다이아 ${g.unknown}개는 제외` : ''}</p>`).join('') || '<p class="hint">표시할 자료가 없습니다.</p>';
}
['#wOff', '#wCrew', '#wPeak'].forEach(s => $(s).onchange = renderWeek);
$('#xls').onclick = async () => {
  const d = await busy('엑셀 파일 만드는 중…', () => api('export', ['/data/out.xlsx', $('#wPeak').value], { readBack: '/data/out.xlsx' }));
  const t = new Date(), ymd = t.getFullYear() + String(t.getMonth() + 1).padStart(2, '0') + String(t.getDate()).padStart(2, '0');
  download(new Blob([d.bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `승무다이아분석_${ymd}.xlsx`);
};
function download(blob, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }

// ───────── ④ 시뮬레이션 ─────────
async function fillSimSel() {
  if (!st.tbl) st.tbl = await busy('계산 중…', () => api('table'));
  fillSel('#sOff', st.info.offices, true); fillSimDia();
}
function fillSimDia() {
  const off = $('#sOff').value, prev = $('#sDia').value;
  const rows = st.tbl.rows.filter(r => r.office === off && !st.ex.has(r.k));
  $('#sDia').innerHTML = rows.map(r => `<option value="${esc(r.k)}">${esc(r.id)} · ${esc(r.crew)}${r.days ? ' · ' + esc(r.days) : ''}</option>`).join('');
  if (rows.some(r => r.k === prev)) $('#sDia').value = prev;
  loadSim();
}
$('#sOff').onchange = fillSimDia; $('#sDia').onchange = loadSim;
async function loadSim() {
  const k = $('#sDia').value; st.simK = k; $('#simT').innerHTML = '';
  if (!k) { $('#sItems').innerHTML = ''; return; }
  const items = await api('sim_items', [k]); st.simBase = Object.fromEntries(items);
  const r = st.tbl.rows.find(x => x.k === k);
  $('#sInfo').textContent = `출근 ${hm(r.a0)} · 퇴근 ${hm(r.a1)} · 구속 ${hm(r.bound)} · 사업 ${hm(r.biz)}`;
  $('#sItems').innerHTML = items.map(([c, v]) => `<label><span>${esc(c)} <small>${hm(v)}</small></span><input type="number" min="0" step="1" value="${v}" data-c="${esc(c)}"></label>`).join('');
  $$('#sItems input').forEach(e => e.oninput = () => { e.parentElement.classList.toggle('chg', +e.value !== st.simBase[e.dataset.c]); e.previousElementSibling.querySelector('small').textContent = hm(+e.value); });
  runSim();
}
$('#sReset').onclick = loadSim;
async function runSim() {
  const edit = {}; $$('#sItems input').forEach(e => { const v = +e.value; if (v !== st.simBase[e.dataset.c]) edit[e.dataset.c] = v; });
  const r = await busy('시뮬레이션 계산 중…', () => api('sim', [st.simK, JSON.stringify(edit)]));
  const ch = (a, b, tag) => `<td>${f2(a)}</td><td class="${tag || ''}">${f2(b)}${a != null && b != null && Math.abs(b - a) > 1e-9 ? ` <small>(${b > a ? '+' : ''}${(b - a).toFixed(2)})</small>` : ''}</td>`;
  $('#simT').innerHTML = `<tr><th rowspan="2" class="l">계산식</th><th rowspan="2">기준</th><th colspan="2">이 다이아</th><th colspan="2">${esc(r.office)} ${esc(r.crew)} 전체</th><th colspan="2">${esc(r.office)} 전체</th></tr><tr><th>지금</th><th>바꾼 뒤</th><th>지금</th><th>바꾼 뒤</th><th>지금</th><th>바꾼 뒤</th></tr>` +
    r.rows.map(x => `<tr><td class="l">${esc(x.name)}</td><td>${x.lim == null ? '-' : x.lim}</td>${ch(x.vals[0], x.vals[1])}${ch(x.vals[2], x.vals[3], x.at === 'crew' && x.tag)}${ch(x.vals[4], x.vals[5], x.at === 'office' && x.tag)}</tr>`).join('') +
    `<tr><td class="l">구속시간</td><td>-</td><td>${hm(r.bound0)}</td><td>${hm(r.bound1)}</td><td colspan="4"></td></tr>`;
}
$('#sRun').onclick = runSim;

// ───────── ⑤ 근무기준 점검 (2026.12.9 합의) ─────────
const toMin = t => { const m = String(t).trim().match(/^(\d{1,2}):?(\d{2})?$/); return m ? +m[1] * 60 + +(m[2] || 0) : NaN; };
async function initRule() {
  if (st.homeAuto && st.homeSrc === st.info.src) return;
  st.homeAuto = await api('rule_homes'); st.homeSrc = st.info.src;
  const saved = store.get('cd_homes', {});
  st.homes = Object.fromEntries(Object.entries(st.homeAuto).map(([o, v]) => [o, saved[o] ?? v.join(', ')]));
  renderHomes();
}
function renderHomes() {
  $('#homeT').innerHTML = '<tr><th class="l">소속</th><th class="l">소재지 역</th><th class="l">자동 추정</th></tr>' +
    Object.entries(st.homes).map(([o, v]) => `<tr><td class="l">${esc(o)}</td><td class="l"><input type="text" data-o="${esc(o)}" value="${esc(v)}" style="width:260px"></td><td class="l hint">${esc(st.homeAuto[o].join(', ') || '-')}</td></tr>`).join('');
  $$('#homeT input').forEach(e => e.oninput = () => { st.homes[e.dataset.o] = e.value; const sv = store.get('cd_homes', {}); sv[e.dataset.o] = e.value; store.set('cd_homes', sv); });
}
$('#rAuto').onclick = () => { store.set('cd_homes', {}); st.homes = Object.fromEntries(Object.entries(st.homeAuto).map(([o, v]) => [o, v.join(', ')])); renderHomes(); };
$('#rRun').onclick = async () => {
  if (st.info.stats_only) return alert('통계 엑셀(분류별 합계표)에는 구간별 시각이 없어 근무기준 점검을 할 수 없습니다.\n승무다이아 원본 엑셀(다이아별 구간 목록)을 불러오세요.');
  const w0 = toMin($('#rW0').value), w1 = toMin($('#rW1').value), need = toMin($('#rNeed').value);
  if ([w0, w1, need].some(isNaN)) return alert('시간은 23:00 처럼 입력하세요.');
  const homes = Object.fromEntries(Object.entries(st.homes).map(([o, v]) => [o, v.split(',').map(x => x.trim()).filter(Boolean)]));
  st.rule = await busy('근무기준 점검 중…', () => api('rule_run', [JSON.stringify(homes), w0, w1, need, $('#rShunt').checked]));
  $('#rRes').hidden = false; $('#rXls').disabled = false;
  const c = st.rule.counts; const sum = k => c.reduce((a, x) => a + x[k], 0);
  c.forEach(x => x.excl = x.excl || 0);
  $('#rCnt').innerHTML = '<tr><th>소속</th><th>야간 승무사업(대상)</th><th>휴양 미달</th><th>입환기 제외</th><th>종료 입고정리</th></tr>' +
    c.map(x => `<tr><td>${esc(x.office)}</td><td>${x.target}</td><td class="${x.bad ? 'over' : ''}">${x.bad}</td><td>${x.excl}</td><td>${x.end_in}</td></tr>`).join('') +
    `<tr class="g2"><td>전체</td><td>${sum('target')}</td><td class="${sum('bad') ? 'over' : ''}">${sum('bad')}</td><td>${sum('excl')}</td><td>${sum('end_in')}</td></tr>`;
  fillSel('#rOff', ['전체 소속', ...st.info.offices], true); renderRule();
};
$$('#rtabs2 button').forEach(b => b.onclick = () => { $$('#rtabs2 button').forEach(x => x.classList.toggle('on', x === b)); renderRule(); });
$('#rOff').onchange = renderRule;
function renderRule() {
  if (!st.rule) return;
  const v = $('#rtabs2 button.on').dataset.v, off = $('#rOff').value, okO = r => off === '전체 소속' || r.office === off;
  if (v === 'end') {
    const rows = st.rule.end.filter(r => r.cat === '입고정리' && okO(r));
    $('#rT').innerHTML = '<tr><th>소속</th><th>승무구분</th><th>운용일</th><th>다이아</th></tr>' +
      rows.map(r => `<tr class="click" data-k="${esc(r.office + '\t' + r.id)}"><td>${esc(r.office)}</td><td>${esc(r.crew)}</td><td>${esc(r.days)}</td><td>${esc(r.id)}</td></tr>`).join('');
  } else {
    let rows = st.rule.night.filter(r => okO(r) && (v === 'all' || r.status === '미달'));
    rows = rows.slice().sort((a, b) => a.office.localeCompare(b.office) || (a.rest ?? 1e9) - (b.rest ?? 1e9));
    $('#rT').innerHTML = '<tr><th>소속</th><th>승무구분</th><th>운용일</th><th>다이아</th><th>판정</th><th>연속 휴양</th><th>휴양 시작</th><th>휴양 끝</th><th>해당 열차</th><th class="l">비고</th></tr>' +
      rows.map(r => `<tr class="click" data-k="${esc(r.office + '\t' + r.id)}"><td>${esc(r.office)}</td><td>${esc(r.crew)}</td><td>${esc(r.days)}</td><td>${esc(r.id)}</td><td class="${r.status === '미달' ? 'over' : ''}">${r.status}</td><td>${hm(r.rest)}</td><td>${hm(r.s)}</td><td>${hm(r.e)}</td><td>${esc(r.trains)}</td><td class="l hint">${esc(r.note)}</td></tr>`).join('');
  }
  if ($('#rT').rows.length < 2) $('#rT').innerHTML += '<tr><td colspan="10">해당 다이아가 없습니다</td></tr>';
  $$('#rT tr.click').forEach(tr => tr.onclick = () => showDetail(tr.dataset.k));
}
$('#rXls').onclick = async () => {
  const d = await busy('엑셀 파일 만드는 중…', () => api('rule_export', ['/data/rule.xlsx'], { readBack: '/data/rule.xlsx' }));
  download(new Blob([d.bytes]), '근무기준점검_자소속야간휴양_입고정리.xlsx');
};
dropZone($('#dropU'), $('#fU'), async files => {
  const f = files.find(x => /\.xlsx$/i.test(x.name)); if (!f) return alert('엑셀(.xlsx) 파일을 골라 주세요.');
  if (!st.rule) return alert('먼저 위에서 [점검 실행]을 누르세요.');
  const fb = await toBuf(f);
  const c = await busy('조합 자료와 대조 중…', () => api('rule_compare', [fb.path], { files: [fb] }));
  const tbl = (rows, title, hasWhy) => `<h3>${title}</h3><div class="tw" style="max-height:none"><table><tr><th>소속</th><th>조합 자료</th><th>프로그램</th><th>일치</th><th class="l">조합에만 있음</th><th class="l">프로그램에만 있음</th><th class="l">우리 자료에 없는 다이아</th></tr>` +
    rows.map(r => `<tr><td>${esc(r.office)}</td><td>${r.union}</td><td>${r.prog}</td><td>${r.both}</td><td class="l">${r.u_only.map(x => `<span title="${esc(x.why)}">${esc(x.id)}${hasWhy && x.why ? ' <small class="hint">(' + esc(x.why) + ')</small>' : ''}</span>`).join(', ') || '-'}</td><td class="l">${r.p_only.map(esc).join(', ') || '-'}</td><td class="l hint">${r.missing.map(esc).join(', ') || '-'}</td></tr>`).join('') + '</table></div>';
  $('#uRes').innerHTML = tbl(c.night, '① 자소속 야간 휴양 5시간 미만', true) + tbl(c.end, '② 종료 시 입고정리', false) +
    (c.diffs.length ? '<p class="over">휴양시간이 다른 다이아: ' + c.diffs.map(x => `${esc(x.office)} ${esc(x.id)} (조합 ${hm(x.union)} / 프로그램 ${hm(x.prog)})`).join(', ') + '</p>' : '<p class="hint">양쪽에 모두 있는 다이아의 휴양시간은 모두 같습니다.</p>') +
    (c.others.length ? `<p class="hint">불러온 엑셀에 없는 소속(비교 불가): ${c.others.map(esc).join(', ')}</p>` : '') +
    '<p class="hint">"우리 자료에 없는 다이아"는 조합 자료와 승무다이아 엑셀의 기준 날짜가 달라 생길 수 있습니다.</p>';
});
