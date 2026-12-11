// 계산 전용 작업자: 화면이 멈추지 않도록 파이썬(Pyodide)을 별도 스레드에서 실행한다.
importScripts('pyodide/pyodide.js');
const PY = ['webstubs.py', 'excel_rate_analyzer.py', 'schedule_pdf.py', 'pdf_dia.py', 'webapi.py', 'rules2026.py'];
const WHEELS = ['et_xmlfile-2.0.0-py3-none-any.whl', 'openpyxl-3.1.5-py2.py3-none-any.whl',
  'charset_normalizer-3.5.3-py3-none-any.whl', 'pdfminer_six-20260107-py3-none-any.whl', 'pdfplumber-0.11.11-py3-none-any.whl'];
const V = '?v=5';
let py = null;
const say = (t, p) => postMessage({ kind: 'progress', text: t, pct: p });

async function boot() {
  say('계산 엔진 내려받는 중… (처음 한 번만 오래 걸립니다)', 5);
  py = await loadPyodide({ indexURL: new URL('pyodide/', location.href).href });
  let i = 0;
  for (const w of WHEELS) {
    say('구성 요소 준비 중 (' + (++i) + '/' + WHEELS.length + ')', 40 + i * 8);
    const b = await (await fetch('wheels/' + w)).arrayBuffer();
    py.unpackArchive(new Uint8Array(b), 'wheel');
  }
  py.FS.mkdirTree('/app'); py.FS.mkdirTree('/data');
  for (const f of PY) py.FS.writeFile('/app/' + f, await (await fetch('py/' + f + V)).text());
  say('계산 코드 불러오는 중…', 92);
  await py.runPythonAsync('import sys; sys.path.insert(0, "/app"); import webstubs, webapi');
  postMessage({ kind: 'ready' });
}
const ready = boot().catch(e => postMessage({ kind: 'fatal', error: String(e && e.message || e) }));

onmessage = async ({ data }) => {
  await ready;
  const { id, fn, args = [], files = [], readBack } = data;
  try {
    for (const f of files) py.FS.writeFile(f.path, new Uint8Array(f.buf));
    const call = py.pyimport('webapi')[fn];
    if (!call) throw new Error('없는 기능: ' + fn);
    const res = call(...args); call.destroy && call.destroy();
    const out = { kind: 'result', id, result: res === undefined ? null : JSON.parse(res) };
    if (readBack) { const b = py.FS.readFile(readBack); out.bytes = b; postMessage(out, [b.buffer]); try { py.FS.unlink(readBack); } catch (e) {} }
    else postMessage(out);
    for (const f of files) { try { py.FS.unlink(f.path); } catch (e) {} }
  } catch (e) {
    let msg = String(e && e.message || e);
    const m = msg.match(/(\w*(Error|Exception)): ([\s\S]*)$/m);  // 파이썬 오류는 마지막 줄만
    const lines = msg.trim().split('\n'); msg = lines[lines.length - 1].replace(/^\w+(Error|Exception): /, '');
    postMessage({ kind: 'result', id, error: msg || (m && m[3]) });
  }
};
