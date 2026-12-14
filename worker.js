// 별도 작업 공간(Web Worker)에서 Pyodide(Python)를 실행한다.
const PYODIDE = 'https://cdn.jsdelivr.net/pyodide/v0.27.7/full/';
let py = null;
let chain = Promise.resolve();

async function ensurePython() {
  if (py) return py;
  postMessage({ type: 'status', text: 'Python 실행 환경(Pyodide) 내려받는 중… (처음 한 번, 수십 초 걸릴 수 있음)' });
  importScripts(PYODIDE + 'pyodide.js');
  py = await loadPyodide({ indexURL: PYODIDE });
  postMessage({ type: 'status', text: 'numpy·openpyxl 설치 중…' });
  await py.loadPackage(['numpy', 'micropip']);
  await py.runPythonAsync("import micropip\nawait micropip.install('openpyxl==3.1.5')");
  const res = await fetch('./model.py');
  if (!res.ok) throw Error('model.py를 불러올 수 없습니다.');
  await py.runPythonAsync(await res.text());
  return py;
}

function callPy(fn, args) {
  const f = py.globals.get(fn);
  try { return f(...args); } finally { f.destroy(); }
}

async function handle({ id, type, payload }) {
  try {
    await ensurePython();
    let out;
    if (type === 'load') {
      postMessage({ type: 'status', text: payload.label + ' Excel 읽기와 계수 검증 중…' });
      out = callPy('load', [payload.level, new Uint8Array(payload.buffer)]);
    } else if (['explore', 'overview', 'detail', 'simulate', 'price', 'compare'].includes(type)) {
      out = callPy(type, payload);
    } else {
      throw Error('알 수 없는 요청: ' + type);
    }
    postMessage({ id, ok: true, result: JSON.parse(out) });
  } catch (err) {
    postMessage({ id, ok: false, error: String(err && err.message ? err.message : err).split('\n').filter(Boolean).slice(-1)[0] });
  }
}

onmessage = (e) => { chain = chain.then(() => handle(e.data)); };
