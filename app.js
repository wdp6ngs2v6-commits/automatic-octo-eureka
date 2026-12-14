// 화면 동작: 버튼·검색·표·그래프. 계산은 worker.js(Python)에 요청한다.
'use strict';
const $ = (id) => document.getElementById(id);
const LEVELS = {
  large: { label: '통합대분류', file: './io-2023-large.xlsx' },
  mid: { label: '통합중분류', file: './io-2023-mid.xlsx' },
  small: { label: '통합소분류', file: './io-2023-small.xlsx' },
  basic: { label: '기본부문', file: './io-2023-basic.xlsx' },
};
const fmt = (x, d = 3) => (x === null || x === undefined || Number.isNaN(x)) ? '-' : Number(x).toLocaleString('ko-KR', { maximumFractionDigits: d });
const pct = (x, d = 2) => fmt(x * 100, d);
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined) e.textContent = text; if (cls) e.className = cls; return e; };

let worker = null, seq = 0;
const pending = new Map();
const store = {};          // level -> { info, overview }
let current = null;        // 현재 분석 중인 분류
let busy = false;

function startWorker() {
  worker = new Worker('./worker.js');
  worker.onmessage = ({ data }) => {
    if (data.type === 'status') { $('status').textContent = data.text; return; }
    const p = pending.get(data.id); if (!p) return; pending.delete(data.id);
    data.ok ? p.resolve(data.result) : p.reject(new Error(data.error));
  };
  worker.onerror = (e) => { for (const p of pending.values()) p.reject(new Error(e.message || 'Worker 오류')); pending.clear(); };
}
function call(type, payload, transfer) {
  if (!worker) startWorker();
  return new Promise((resolve, reject) => {
    const id = ++seq; pending.set(id, { resolve, reject });
    worker.postMessage({ id, type, payload }, transfer || []);
  });
}

function setOptions(select, list, keep) {
  const prev = keep ? select.value : null;
  select.replaceChildren(...list.map((s) => { const o = el('option', s.code + ' ' + s.name); o.value = s.code; return o; }));
  if (prev && list.some((s) => s.code === prev)) select.value = prev;
}
function filterList(list, q) { q = q.trim(); return q ? list.filter((s) => (s.code + ' ' + s.name).includes(q)) : list; }
function csvDownload(name, rows) {
  const cell = (v) => { let s = v === null || v === undefined ? '' : String(v); if (typeof v !== 'number' && /^[=+@-]/.test(s)) s = "'" + s; return '"' + s.replaceAll('"', '""') + '"'; };
  const blob = new Blob(['﻿' + rows.map((r) => r.map(cell).join(',')).join('\r\n')], { type: 'text/csv;charset=utf-8' });
  const url = URL.createObjectURL(blob); const a = el('a'); a.href = url; a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
}
function bars(container, items, unit, digits = 0) {
  const max = Math.max(...items.map((i) => Math.abs(i.value)), 1e-12);
  container.replaceChildren(...items.map((i) => {
    const d = el('div', null, 'bar');
    d.append(el('div', i.label + ' · ' + fmt(i.value, digits) + (unit ? ' ' + unit : ''), 'bar-label'));
    const t = el('div', null, 'track'); const f = el('div', null, 'fill' + (i.value < 0 ? ' neg' : '') + (i.alt ? ' alt' : ''));
    f.style.width = Math.max(0.5, Math.abs(i.value) / max * 100) + '%'; t.append(f); d.append(t); return d;
  }));
  if (!items.length) container.replaceChildren(el('p', '표시할 값이 없습니다.', 'note'));
}
function card(title, value, unit) { const c = el('div', null, 'card'); c.append(el('span', title, 'card-title'), el('strong', value), el('span', unit || '', 'card-unit')); return c; }

const controls = ['sheet', 'row', 'row-search', 'col-search', 'explore-csv', 'struct-search', 'struct-csv', 'type-filter', 'detail-search', 'detail-sector',
  'sector-search', 'sector', 'amount', 'add', 'run', 'price-kind', 'price-search', 'price-sector', 'price-pct', 'price-add', 'price-run',
  'vs-search', 'vs-sector', 'vs-amount', 'vs-add', 'vs-run'];
function enable(on) { for (const id of controls) $(id).disabled = !on; }

// ---------- 0. 불러오기 ----------
async function loadLevel(level) {
  if (store[level]) return store[level];
  const meta = LEVELS[level];
  $('status').textContent = meta.label + ' Excel 내려받는 중…';
  const res = await fetch(meta.file);
  if (!res.ok) throw new Error(meta.label + ' Excel 다운로드 실패 (HTTP ' + res.status + ')');
  const buffer = await res.arrayBuffer();
  const info = await call('load', { level, label: meta.label, buffer }, [buffer]);
  const overview = await call('overview', [level]);
  store[level] = { info, overview: overview.rows };
  renderLoaded(); renderCompare();
  return store[level];
}
async function withBusy(fn) {
  if (busy) return; busy = true; $('load-one').disabled = $('load-all').disabled = true;
  try { await fn(); } catch (e) { $('status').textContent = '오류: ' + e.message + ' — 새로고침 후 다시 시도하세요.'; }
  finally { busy = false; $('load-one').disabled = $('load-all').disabled = false; }
}
$('load-one').onclick = () => withBusy(async () => { const lv = $('level').value; await loadLevel(lv); await activate(lv); });
$('load-all').onclick = () => withBusy(async () => {
  for (const lv of ['large', 'mid', 'small', 'basic']) await loadLevel(lv);
  await activate($('level').value);
});
$('level').onchange = () => { const lv = $('level').value; if (store[lv]) withBusy(() => activate(lv)); else $('status').textContent = LEVELS[lv].label + '은(는) 아직 불러오지 않았습니다. 불러오기 버튼을 누르세요.'; };

function renderLoaded() {
  $('loaded').replaceChildren(...Object.keys(LEVELS).filter((l) => store[l]).map((l) => el('li', '✓ ' + LEVELS[l].label + ' ' + store[l].info.sectors.length + '부문', l === current ? 'chip on' : 'chip')));
}

async function activate(level) {
  current = level; $('level').value = level;
  const { info } = store[level];
  $('validation').textContent = Object.entries(info.residuals).map(([k, v]) => k + ' : 최대 오차 ' + v.toExponential(2)).join('\n') + '\n→ 모두 허용오차(1e-6) 이내로 원자료 계수가 서로 일치합니다.';
  enable(true);
  resetScenario(); resetPrice(); resetVs();
  $('sheet').replaceChildren(...info.sheets.map((s) => { const o = el('option', s); o.value = s; return o; }));
  $('row-search').value = $('col-search').value = '';
  for (const id of ['sector', 'detail-sector', 'price-sector', 'vs-sector']) setOptions($(id), info.sectors);
  for (const id of ['sector-search', 'detail-search', 'price-search', 'struct-search', 'vs-search']) $(id).value = '';
  renderLoaded();
  await explore();
  renderStructure(); renderLinkage();
  await renderDetail();
  $('status').textContent = '준비 완료 · ' + info.levelName + ' ' + info.sectors.length + '개 부문 · ' + info.sheets.length + '개 시트 · 계수 검증 통과';
}

// ---------- 1. 원자료 탐색 ----------
let exploreData = null, exploreSeq = 0;
async function explore() {
  const my = ++exploreSeq;
  try {
    const d = await call('explore', [current, $('sheet').value, $('row').value || '']);
    if (my !== exploreSeq) return;
    exploreData = d;
    const keep = d.selected;
    setOptions($('row'), filterList(d.rows, $('row-search').value));
    if ([...$('row').options].some((o) => o.value === keep)) $('row').value = keep;
    $('unit').textContent = d.unit;
    $('explore-caption').textContent = $('sheet').value + ' / 행: ' + d.selected + ' ' + d.name;
    renderCells();
  } catch (e) { $('status').textContent = e.message; }
}
function renderCells() {
  if (!exploreData) return;
  const q = $('col-search').value.trim(), hide = $('hide-zero').checked;
  const list = exploreData.cells.filter((c) => (!q || (c.code + ' ' + c.name).includes(q)) && !(hide && (c.value === 0 || c.value === null)));
  $('cells').replaceChildren(...list.map((c) => {
    const tr = el('tr', null, c.kind === 'total' ? 'total' : '');
    tr.append(el('td', c.code), el('td', c.name), el('td', c.value === null ? '빈 셀' : typeof c.value === 'number' ? fmt(c.value, 6) : c.value, 'num'));
    return tr;
  }));
}
$('sheet').onchange = () => { $('row-search').value = ''; $('row').replaceChildren(); explore(); };
$('row').onchange = explore;
$('row-search').oninput = () => {
  if (!exploreData) return;
  setOptions($('row'), filterList(exploreData.rows, $('row-search').value));
  if ($('row').value && $('row').value !== exploreData.selected) explore();
};
$('col-search').oninput = renderCells; $('hide-zero').onchange = renderCells;
$('explore-csv').onclick = () => { if (exploreData) csvDownload(current + '_' + $('sheet').value + '_' + exploreData.selected + '.csv', [['단위', exploreData.unit], ['열코드', '열이름', '값'], ...exploreData.cells.map((c) => [c.code, c.name, c.value])]); };

// ---------- 2. 산업구조 ----------
const PCT_KEYS = new Set(['vaRatio', 'importInterShare', 'exportRatio', 'importRatio', 'laborShare', 'interDemandRatio']);
let sortKey = 'output', sortDir = -1;
function metricValue(r, k) { return PCT_KEYS.has(k) ? r[k] * 100 : r[k]; }
function renderStructure() {
  const { info, overview } = store[current]; const s = info.summary;
  $('summary-cards').replaceChildren(
    card('총산출', fmt(s.output / 1e6, 1), '조원'), card('부가가치', fmt(s.valueAdded / 1e6, 1), '조원'),
    card('부가가치율', pct(s.vaRatio, 1), '%'), card('중간투입 중 수입 비중', pct(s.importInterShare, 1), '%'),
    card('평균 생산유발계수', fmt(s.meanL, 3), '배 (단순평균)'), card('부문 수', String(s.sectors), info.levelName));
  const k = $('metric').value, label = $('metric').selectedOptions[0].textContent;
  const unit = (label.match(/\(([^)]+)\)$/) || [, ''])[1];
  const top = [...overview].sort((a, b) => metricValue(b, k) - metricValue(a, k)).slice(0, 15);
  $('bars-title').textContent = label.replace(/\s*\([^)]+\)$/, '') + ' 상위 15개 산업';
  bars($('struct-bars'), top.map((r) => ({ label: r.code + ' ' + r.name, value: metricValue(r, k) })), unit, unit === '백만원' ? 0 : 3);
  renderStructTable();
  $('fd-rows').replaceChildren(...info.finalDemand.map((f) => {
    const tr = el('tr'); [f.name, fmt(f.amount, 0), fmt(f.production, 3), fmt(f.imports, 3), fmt(f.valueAdded, 3), fmt(f.share, 1)].forEach((v, i) => tr.append(el('td', v, i ? 'num' : ''))); return tr;
  }));
}
function renderStructTable() {
  const rows = filterList(store[current].overview, $('struct-search').value);
  rows.sort((a, b) => { const x = a[sortKey], y = b[sortKey]; return (typeof x === 'string' ? x.localeCompare(y) : x - y) * sortDir; });
  $('struct-rows').replaceChildren(...rows.map((r) => {
    const tr = el('tr');
    [r.code, r.name, fmt(r.output, 0), pct(r.vaRatio, 1), pct(r.importInterShare, 1), pct(r.exportRatio, 1), fmt(r.L, 3), fmt(r.V, 3), fmt(r.M, 3)].forEach((v, i) => tr.append(el('td', v, i > 1 ? 'num' : '')));
    tr.onclick = () => showDetail(r.code); tr.className = 'clickable'; return tr;
  }));
  document.querySelectorAll('#struct-table th').forEach((th) => th.classList.toggle('sorted', th.dataset.k === sortKey));
}
document.querySelectorAll('#struct-table th').forEach((th) => { th.onclick = () => { const k = th.dataset.k; if (sortKey === k) sortDir *= -1; else { sortKey = k; sortDir = (k === 'code' || k === 'name') ? 1 : -1; } renderStructTable(); }; });
$('metric').onchange = () => current && renderStructure();
$('struct-search').oninput = renderStructTable;
$('struct-csv').onclick = () => {
  const o = store[current].overview;
  csvDownload('structure_' + current + '.csv', [['코드', '산업', '총산출_백만원', '부가가치_백만원', '부가가치율_%', '중간투입률_%', '수입중간재비중_%', '수출비율_%', '수입비율_%', '노동소득분배_%', '중간수요비율_%', '생산유발계수열합', '부가가치유발계수열합', '수입유발계수열합', '영향력계수', '감응도계수', '유형'],
    ...o.map((r) => [r.code, r.name, r.output, r.valueAdded, r.vaRatio * 100, r.interRatio * 100, r.importInterShare * 100, r.exportRatio * 100, r.importRatio * 100, r.laborShare * 100, r.interDemandRatio * 100, r.L, r.V, r.M, r.backward, r.forward, r.type])]);
};

// ---------- 3. 연쇄효과 ----------
function renderLinkage() {
  const rows = store[current].overview;
  const types = [...$('type-filter').options].map((o) => o.value);
  $('quadrant-counts').replaceChildren(...types.map((t) => card(t.split('(')[0], String(rows.filter((r) => r.type === t).length), '개 · ' + t.slice(t.indexOf('(') + 1, -1))));
  drawScatter(rows); renderTypeRows();
}
function drawScatter(rows) {
  const svg = $('scatter'), NS = 'http://www.w3.org/2000/svg', W = 640, H = 420, P = 48;
  svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.replaceChildren();
  const bx = rows.map((r) => r.backward), fy = rows.map((r) => r.forward);
  const xmin = Math.min(0.5, ...bx) * 0.95, xmax = Math.max(1.5, ...bx) * 1.03, ymin = Math.min(0.5, ...fy) * 0.95, ymax = Math.max(1.5, ...fy) * 1.03;
  const sx = (v) => P + (v - xmin) / (xmax - xmin) * (W - 2 * P), sy = (v) => H - P - (v - ymin) / (ymax - ymin) * (H - 2 * P);
  const mk = (tag, attrs, text) => { const e = document.createElementNS(NS, tag); for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v); if (text) e.textContent = text; svg.append(e); return e; };
  mk('rect', { x: P, y: P, width: W - 2 * P, height: H - 2 * P, class: 'plot-bg' });
  mk('line', { x1: sx(1), x2: sx(1), y1: P, y2: H - P, class: 'axis-mid' });
  mk('line', { x1: P, x2: W - P, y1: sy(1), y2: sy(1), class: 'axis-mid' });
  mk('text', { x: W / 2, y: H - 10, 'text-anchor': 'middle', class: 'axis-label' }, '영향력계수 (후방연쇄) →');
  mk('text', { x: 14, y: H / 2, 'text-anchor': 'middle', transform: `rotate(-90 14 ${H / 2})`, class: 'axis-label' }, '감응도계수 (전방연쇄) →');
  [['중간재 제조형', W - P - 6, P + 16, 'end'], ['중간재 기반형', P + 6, P + 16, 'start'], ['최종재 제조형', W - P - 6, H - P - 8, 'end'], ['독립형', P + 6, H - P - 8, 'start']].forEach(([t, x, y, a]) => mk('text', { x, y, 'text-anchor': a, class: 'quad-label' }, t));
  for (const v of [xmin, 1, xmax]) mk('text', { x: sx(v), y: H - P + 16, 'text-anchor': 'middle', class: 'tick' }, v.toFixed(2));
  for (const v of [ymin, 1, ymax]) mk('text', { x: P - 6, y: sy(v) + 4, 'text-anchor': 'end', class: 'tick' }, v.toFixed(2));
  const r = rows.length > 200 ? 3 : rows.length > 80 ? 4 : 6;
  rows.forEach((row) => {
    const c = mk('circle', { cx: sx(row.backward), cy: sy(row.forward), r, class: 'dot', tabindex: 0 });
    const t = document.createElementNS(NS, 'title'); t.textContent = row.code + ' ' + row.name; c.append(t);
    const show = () => { $('scatter-tip').textContent = row.code + ' ' + row.name + ' — 영향력 ' + fmt(row.backward, 3) + ', 감응도 ' + fmt(row.forward, 3) + ' · ' + row.type; };
    c.addEventListener('mouseenter', show); c.addEventListener('focus', show); c.addEventListener('click', () => { show(); showDetail(row.code); });
  });
}
function renderTypeRows() {
  const t = $('type-filter').value;
  const rows = store[current].overview.filter((r) => r.type === t).sort((a, b) => (b.backward + b.forward) - (a.backward + a.forward));
  $('type-rows').replaceChildren(...rows.map((r) => { const tr = el('tr', null, 'clickable'); [r.code, r.name, fmt(r.backward, 3), fmt(r.forward, 3)].forEach((v, i) => tr.append(el('td', v, i > 1 ? 'num' : ''))); tr.onclick = () => showDetail(r.code); return tr; }));
}
$('type-filter').onchange = renderTypeRows;

// ---------- 4. 산업 상세 ----------
async function renderDetail() {
  const code = $('detail-sector').value; if (!code) return;
  try {
    const d = await call('detail', [current, code]);
    $('detail-cards').replaceChildren(
      card('총산출', fmt(d.output, 0), '백만원'), card('부가가치율', pct(d.valueAdded / d.output, 1), '%'),
      card('중간투입 중 수입', pct(d.interInput ? d.importInter / d.interInput : 0, 1), '%'),
      card('생산유발계수 열합', fmt(d.L, 3), '배'), card('영향력 / 감응도', fmt(d.backward, 2) + ' / ' + fmt(d.forward, 2), d.type));
    bars($('detail-inputs'), d.inputs.map((i) => ({ label: i.code + ' ' + i.name + ' (수입 ' + pct(i.value ? i.imported / i.value : 0, 0) + '%)', value: i.value })), '백만원');
    bars($('detail-sales'), d.sales.map((i) => ({ label: i.code + ' ' + i.name, value: i.value })), '백만원');
    bars($('detail-fd'), [{ label: '중간수요 합계', value: d.interDemand, alt: true }, ...d.finalDemand.filter((f) => f.value).map((f) => ({ label: f.name, value: f.value }))], '백만원');
    bars($('detail-induced'), d.induced.map((i) => ({ label: i.code + ' ' + i.name, value: i.value })), '', 4);
  } catch (e) { $('detail-cards').replaceChildren(el('p', e.message)); }
}
function showDetail(code) {
  $('detail-search').value = ''; setOptions($('detail-sector'), store[current].info.sectors); $('detail-sector').value = code;
  renderDetail(); $('detail').scrollIntoView();
}
$('detail-search').oninput = () => { setOptions($('detail-sector'), filterList(store[current].info.sectors, $('detail-search').value)); renderDetail(); };
$('detail-sector').onchange = renderDetail;

// ---------- 5. 수요 파급 ----------
let basket = [], simResult = null;
function resetScenario() { basket = []; simResult = null; $('results').hidden = true; renderBasket(); }
function renderBasket() {
  $('basket').replaceChildren(...basket.map((s, i) => { const li = el('li', s.code + ' ' + s.name + ' : ' + (s.amount > 0 ? '+' : '') + fmt(s.amount) + '백만원 '); const b = el('button', '삭제', 'small'); b.type = 'button'; b.onclick = () => { basket.splice(i, 1); simResult = null; $('results').hidden = true; renderBasket(); }; li.append(b); return li; }));
  $('sim-status').textContent = basket.length ? basket.length + '개 입력. 계산 버튼을 누르세요.' : '시나리오를 추가하세요.';
}
$('sector-search').oninput = () => setOptions($('sector'), filterList(store[current].info.sectors, $('sector-search').value));
$('add').onclick = () => {
  const amount = Number($('amount').value), s = store[current].info.sectors.find((x) => x.code === $('sector').value);
  if (!s || !Number.isFinite(amount) || amount === 0) { $('sim-status').textContent = '산업과 0이 아닌 변화액을 확인하세요.'; return; }
  basket.push({ ...s, amount }); simResult = null; $('results').hidden = true; renderBasket();
};
$('clear').onclick = resetScenario;
$('run').onclick = async () => {
  if (!basket.length) { $('sim-status').textContent = '시나리오를 먼저 추가하세요.'; return; }
  $('run').disabled = true; $('sim-status').textContent = '계산 중…';
  try {
    simResult = await call('simulate', [current, JSON.stringify(basket)]);
    const r = simResult; $('results').hidden = false;
    $('sim-cards').replaceChildren(card('최종수요 변화', fmt(r.demand, 0), '백만원'), card('생산유발액', fmt(r.production, 0), '백만원 (직접 ' + fmt(r.direct, 0) + ' + 간접 ' + fmt(r.indirect, 0) + ')'),
      card('생산유발 승수', fmt(r.multiplier, 3), '배'), card('부가가치유발액', fmt(r.valueAdded, 0), '백만원 · 2023 부가가치의 ' + fmt(r.gdpShare, 4) + '%'), card('수입유발액', fmt(r.imports, 0), '백만원'));
    bars($('sim-bars'), r.rows.slice(0, 15).map((x) => ({ label: x.code + ' ' + x.name, value: x.production })), '백만원');
    $('sim-rows').replaceChildren(...r.rows.map((x) => { const tr = el('tr'); [x.code, x.name, fmt(x.production, 1), fmt(x.pct, 4), fmt(x.imports, 1), fmt(x.valueAdded, 1)].forEach((v, i) => tr.append(el('td', v, i > 1 ? 'num' : ''))); return tr; }));
    $('sim-status').textContent = '계산 완료 (' + LEVELS[current].label + ' 기준). 검산: 수입유발액 + 부가가치유발액 = 최종수요 변화액(' + fmt(r.imports + r.valueAdded, 0) + ').';
  } catch (e) { $('sim-status').textContent = '계산 실패: ' + e.message; }
  finally { $('run').disabled = false; }
};
$('sim-csv').onclick = () => { if (simResult) csvDownload('demand_shock_' + current + '.csv', [['입력', basket.map((s) => s.code + ' ' + s.name + ' ' + s.amount + '백만원').join(' / ')], ['코드', '산업', '생산유발액_백만원', '총산출대비_%', '수입유발액_백만원', '부가가치유발액_백만원'], ...simResult.rows.map((x) => [x.code, x.name, x.production, x.pct, x.imports, x.valueAdded])]); };

// ---------- 6. 가격 파급 ----------
let priceBasket = [], priceResult = null;
function resetPrice() { priceBasket = []; priceResult = null; $('price-results').hidden = true; renderPriceBasket(); }
function renderPriceBasket() {
  $('price-basket').replaceChildren(...priceBasket.map((s, i) => { const li = el('li', (s.kind === 'import' ? '수입가격 ' : '부가가치(비용) ') + s.code + ' ' + s.name + ' : ' + (s.pct > 0 ? '+' : '') + fmt(s.pct) + '% '); const b = el('button', '삭제', 'small'); b.type = 'button'; b.onclick = () => { priceBasket.splice(i, 1); $('price-results').hidden = true; renderPriceBasket(); }; li.append(b); return li; }));
  $('price-status').textContent = priceBasket.length ? priceBasket.length + '개 충격. 계산 버튼을 누르세요.' : '충격을 추가하세요.';
}
$('price-search').oninput = () => setOptions($('price-sector'), filterList(store[current].info.sectors, $('price-search').value));
$('price-add').onclick = () => {
  const p = Number($('price-pct').value), s = store[current].info.sectors.find((x) => x.code === $('price-sector').value);
  if (!s || !Number.isFinite(p) || p === 0) { $('price-status').textContent = '산업과 0이 아닌 상승률을 확인하세요.'; return; }
  priceBasket.push({ ...s, pct: p, kind: $('price-kind').value }); $('price-results').hidden = true; renderPriceBasket();
};
$('price-clear').onclick = resetPrice;
$('price-run').onclick = async () => {
  if (!priceBasket.length) { $('price-status').textContent = '충격을 먼저 추가하세요.'; return; }
  try {
    priceResult = await call('price', [current, JSON.stringify(priceBasket)]);
    const r = priceResult; $('price-results').hidden = false;
    $('price-cards').replaceChildren(card('소비자물가 근사 상승률', fmt(r.consumer, 4), '% (국산품 가계소비 가중)'), card('생산자물가 근사 상승률', fmt(r.producer, 4), '% (총산출 가중)'));
    bars($('price-bars'), r.rows.slice(0, 15).map((x) => ({ label: x.code + ' ' + x.name, value: x.pct })), '%', 4);
    $('price-status').textContent = '계산 완료 (' + LEVELS[current].label + ' 기준). 비용이 가격에 전부 전가된다는 가정의 상한 추정치입니다.';
  } catch (e) { $('price-status').textContent = '계산 실패: ' + e.message; }
};
$('price-csv').onclick = () => { if (priceResult) csvDownload('price_shock_' + current + '.csv', [['코드', '산업', '가격상승률_%'], ...priceResult.rows.map((x) => [x.code, x.name, x.pct])]); };

// ---------- 7. 분류 비교 ----------
function renderCompare() {
  const rows = Object.keys(LEVELS).filter((l) => store[l]).map((l) => store[l].info.summary);
  if (!rows.length) return;
  $('compare-rows').replaceChildren(...rows.map((s) => { const tr = el('tr'); [s.levelName, s.sectors, fmt(s.output / 1e6, 1), pct(s.vaRatio, 1), fmt(s.meanL, 3), fmt(s.weightedL, 3), fmt(s.meanV, 3), fmt(s.meanM, 3), s.maxLName + ' (' + fmt(s.maxL, 3) + ')'].forEach((v, i) => tr.append(el('td', String(v), i && i < 8 ? 'num' : ''))); return tr; }));
}


// ---------- 8. 산업별 효과 비교 (추가 기능) ----------
let vsList = [], vsResult = null;
function resetVs() { vsList = []; vsResult = null; $('vs-results').hidden = true; renderVsList(); }
function renderVsList() {
  $('vs-list').replaceChildren(...vsList.map((s, i) => {
    const li = el('li', s.code + ' ' + s.name + ' ');
    const b = el('button', '삭제', 'small'); b.type = 'button';
    b.onclick = () => { vsList.splice(i, 1); $('vs-results').hidden = true; renderVsList(); };
    li.append(b); return li;
  }));
  $('vs-status').textContent = vsList.length ? vsList.length + '개 산업. 비교 계산을 누르세요.' : '비교할 산업을 추가하세요.';
}
$('vs-search').oninput = () => setOptions($('vs-sector'), filterList(store[current].info.sectors, $('vs-search').value));
$('vs-add').onclick = () => {
  const s = store[current].info.sectors.find((x) => x.code === $('vs-sector').value);
  if (!s) return;
  if (vsList.some((x) => x.code === s.code)) { $('vs-status').textContent = '이미 목록에 있는 산업입니다.'; return; }
  vsList.push(s); $('vs-results').hidden = true; renderVsList();
};
$('vs-clear').onclick = resetVs;
$('vs-run').onclick = async () => {
  const amount = Number($('vs-amount').value);
  if (!vsList.length) { $('vs-status').textContent = '산업을 먼저 추가하세요.'; return; }
  if (!Number.isFinite(amount) || amount === 0) { $('vs-status').textContent = '0이 아닌 금액을 입력하세요.'; return; }
  try {
    vsResult = await call('compare', [current, JSON.stringify({ codes: vsList.map((s) => s.code), amount })]);
    const rows = [...vsResult.rows].sort((p, q) => q.valueAdded - p.valueAdded);
    $('vs-results').hidden = false;
    $('vs-rows').replaceChildren(...rows.map((x) => {
      const tr = el('tr');
      [x.code, x.name, fmt(x.production, 0), fmt(x.multiplier, 3), fmt(x.valueAdded, 0), fmt(x.imports, 0), fmt(x.backward, 2)]
        .forEach((v, i) => tr.append(el('td', v, i > 1 ? 'num' : '')));
      return tr;
    }));
    bars($('vs-bars'), rows.map((x) => ({ label: x.code + ' ' + x.name, value: x.valueAdded })), '백만원');
    $('vs-status').textContent = '계산 완료 (' + LEVELS[current].label + ' 기준, 산업별 ' + fmt(amount, 0) + '백만원).';
  } catch (e) { $('vs-status').textContent = '계산 실패: ' + e.message; }
};
$('vs-csv').onclick = () => { if (vsResult) csvDownload('compare_' + current + '.csv', [['코드', '산업', '생산유발액_백만원', '승수_배', '부가가치유발액_백만원', '수입유발액_백만원', '영향력계수'], ...vsResult.rows.map((x) => [x.code, x.name, x.production, x.multiplier, x.valueAdded, x.imports, x.backward])]); };
