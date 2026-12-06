// 화면 동작: 버튼·입력을 받아 worker(Python)에 계산을 요청하고 결과를 표와 그림으로 표시한다.
const $ = id => document.getElementById(id);
const fmt = (x, d = 3) => Number(x).toLocaleString('ko-KR', { maximumFractionDigits: d });
const LEVEL_NAME = { basic: '기본부문', small: '소분류', mid: '중분류', large: '대분류' };
const TYPE_NAME = { key: '전·후방 모두 큼 (핵심 산업)', back: '후방 연쇄 큼', fwd: '전방 연쇄 큼', weak: '모두 작음' };
const TYPE_COLOR = { key: '#c2410c', back: '#168179', fwd: '#2563eb', weak: '#94a3b8' };
const METRIC_NAME = { production: '생산유발액', imports: '수입유발액', valueAdded: '부가가치유발액' };
const LOCKED = ['sheet', 'row', 'row-search', 'col-search', 'class-search', 'sector', 'sector-search', 'amount', 'add', 'run',
  'link-search', 'link-type', 'link-sort', 'fd-metric', 'fd-search', 'cmp-search', 'cmp-sector', 'cmp-amount', 'cmp-run'];

let worker, nextId = 0, requests = new Map();
let info = null, level = 'basic', basket = [], result = null, linkData = null, fdData = null;
let rowChoices = [], cells = [];

function text(tag, value) { const e = document.createElement(tag); e.textContent = value; return e; }
function call(type, payload) {
  return new Promise((resolve, reject) => {
    const id = ++nextId; requests.set(id, { resolve, reject }); worker.postMessage({ id, type, payload });
  });
}
function startWorker() {
  worker = new Worker('./worker.js');
  worker.onmessage = ({ data: d }) => {
    if (d.type === 'status') { $('status').textContent = d.text; return; }
    const p = requests.get(d.id); if (!p) return; requests.delete(d.id);
    d.ok ? p.resolve(d.result) : p.reject(Error(d.error));
  };
  worker.onerror = e => { for (const p of requests.values()) p.reject(Error(e.message || 'Worker 실행 오류')); requests.clear(); };
}
function options(el, list) {
  el.replaceChildren(...list.map(x => {
    const o = document.createElement('option'); o.value = x.code;
    o.textContent = x.code + ' ' + x.name + (x.dead ? ' (전량 수입)' : ''); o.disabled = !!x.dead; return o;
  }));
  const first = [...el.options].find(o => !o.disabled); if (first) el.value = first.value;
}
function lockAll(on) { for (const id of LOCKED) $(id).disabled = on; $('levelbox').disabled = on; }
function td(tr, v, cls) { const c = text('td', v); if (cls) c.className = cls; tr.append(c); }
function csvCell(v) { let s = String(v); if (/^[=+@-]/.test(s) && typeof v !== 'number') s = "'" + s; return '"' + s.replaceAll('"', '""') + '"'; }
function downloadCsv(name, rows) {
  const url = URL.createObjectURL(new Blob(['﻿' + rows.map(r => r.map(csvCell).join(',')).join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  const a = document.createElement('a'); a.href = url; a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/* ---------- 자료 불러오기 ---------- */
async function load(buffer, classText) {
  invalidate(); basket = []; renderBasket(); lockAll(true);
  if (worker) worker.terminate();
  for (const p of requests.values()) p.reject(Error('데이터 다시 로드')); requests.clear(); startWorker();
  try {
    info = await call('init', { buffer, classText });
    level = 'basic'; document.querySelector('input[name=level][value=basic]').checked = true;
    $('validation').textContent = Object.entries(info.residuals).map(([k, v]) => v.toExponential(2) + '   ' + k).join('\n') +
      '\n\n허용값: 계수 잔차 1e-8 미만, 금액 상대오차 1e-9 미만 — 모두 통과';
    $('sheet').replaceChildren(...info.sheets.map(s => { const o = text('option', s); o.value = s; return o; }));
    $('row-search').value = ''; $('col-search').value = ''; $('class-search').value = '';
    lockAll(false); applyLevelToForms();
    options($('cmp-sector'), info.classification.map(c => ({ code: c.code, name: c.name, dead: info.deadBasic.includes(c.code) })));
    renderClasses();
    await Promise.all([explore(), refreshLevel()]);
    $('status').textContent = '준비 완료 · 시트 ' + info.sheets.length + '개 · 분류 4종(' +
      ['basic', 'small', 'mid', 'large'].map(k => LEVEL_NAME[k] + ' ' + info.levels[k].n).join(' / ') + ') · 계수 검증 통과';
  } catch (e) { $('status').textContent = '준비 실패: ' + e.message + ' — 새로고침 후 재시도하세요.'; }
}
$('load-basic').onclick = async () => {
  const b = $('load-basic'); b.disabled = true; b.textContent = '불러오는 중…';
  try {
    $('status').textContent = '기본 Excel 내려받는 중…';
    // data 폴더 안(권장)과 저장소 맨 바깥 두 위치를 차례로 찾는다.
    const get = async (name, label) => {
      let last = 404;
      for (const url of ['./data/' + name, './' + name]) { const r = await fetch(url); if (r.ok) return r; last = r.status; }
      throw Error(label + ' 다운로드 실패 (HTTP ' + last + ')');
    };
    const [x, c] = await Promise.all([get('io-2023.xlsx', '기본 Excel'), get('classification.csv', '분류표')]);
    await load(await x.arrayBuffer(), await c.text());
  } catch (e) { $('status').textContent = '준비 실패: ' + e.message + ' — 연결 상태를 확인하고 새로고침하세요.'; }
  finally { const ready = !$('sheet').disabled; b.textContent = ready ? '자료 불러오기 완료' : '자료 다시 불러오기'; b.disabled = ready; }
};

/* ---------- 분류 수준 ---------- */
document.querySelectorAll('input[name=level]').forEach(r => r.onchange = async () => {
  level = r.value; basket = []; invalidate(); renderBasket(); applyLevelToForms(); await refreshLevel();
});
function applyLevelToForms() {
  for (const id of ['sim-level', 'link-level', 'fd-level']) $(id).textContent = LEVEL_NAME[level];
  $('sector-search').value = ''; options($('sector'), info.levels[level].sectors);
}
async function refreshLevel() {
  const lv = level;
  try {
    const [lk, fd] = await Promise.all([call('linkage', { level: lv }), call('final_demand', { level: lv })]);
    if (lv !== level) return;
    linkData = lk; fdData = fd; renderLinkage(); renderFD();
  } catch (e) { $('status').textContent = e.message; }
}

/* ---------- 1. 원자료 탐색 ---------- */
let exploreSeq = 0;
async function explore() {
  const seq = ++exploreSeq;
  try {
    const d = await call('explore', { sheet: $('sheet').value, row: $('row').value });
    if (seq !== exploreSeq) return;
    rowChoices = d.rows; filterRows(d.selected); cells = d.cells; $('unit').textContent = d.unit;
    $('explore-caption').textContent = $('sheet').value + ' / 행: ' + d.selected + ' ' + d.name; renderCells();
  } catch (e) { $('status').textContent = e.message; }
}
function filterRows(selected) {
  const q = $('row-search').value.trim();
  options($('row'), rowChoices.filter(r => (r.code + ' ' + r.name).includes(q)));
  if ([...$('row').options].some(o => o.value === selected)) $('row').value = selected;
}
function renderCells() {
  const q = $('col-search').value.trim();
  $('cells').replaceChildren(...cells.filter(c => (c.code + ' ' + c.name).includes(q)).map(c => {
    const tr = document.createElement('tr');
    for (const v of [c.code, c.name, c.value === null ? '빈 셀' : typeof c.value === 'number' ? fmt(c.value) : c.value]) tr.append(text('td', v));
    return tr;
  }));
}
$('sheet').onchange = () => { $('row-search').value = ''; $('row').replaceChildren(); explore(); };
$('row').onchange = explore;
$('row-search').oninput = () => {
  filterRows(); if ($('row').value) explore(); else { $('cells').replaceChildren(); $('explore-caption').textContent = '일치하는 행이 없습니다.'; }
};
$('col-search').oninput = renderCells;

/* ---------- 2. 분류 체계 ---------- */
function renderClasses() {
  const q = $('class-search').value.trim();
  const list = info.classification.filter(c => (c.code + ' ' + c.name + ' ' + c.small + ' ' + c.mid + ' ' + c.large).includes(q));
  $('class-caption').textContent = '기본부문 ' + info.classification.length + '개 중 ' + list.length + '개 표시';
  $('class-rows').replaceChildren(...list.map(c => {
    const tr = document.createElement('tr'); for (const v of [c.code + ' ' + c.name, c.small, c.mid, c.large]) td(tr, v); return tr;
  }));
}
$('class-search').oninput = renderClasses;

/* ---------- 3. 수요충격 시뮬레이터 ---------- */
function invalidate() { result = null; $('results').hidden = true; }
$('sector-search').oninput = () => {
  const q = $('sector-search').value.trim();
  options($('sector'), info.levels[level].sectors.filter(s => (s.code + ' ' + s.name).includes(q)));
};
function renderBasket() {
  $('basket').replaceChildren(...basket.map((s, i) => {
    const li = text('li', s.code + ' ' + s.name + ' / ' + fmt(s.amount) + '백만원 ');
    const b = text('button', '삭제'); b.type = 'button';
    b.onclick = () => { basket.splice(i, 1); invalidate(); renderBasket(); }; li.append(b); return li;
  }));
  $('sim-status').textContent = basket.length ? basket.length + '개 입력 준비. 계산 버튼을 누르세요.' : '시나리오를 추가하세요.';
}
$('scenario').onsubmit = e => {
  e.preventDefault();
  const amount = Number($('amount').value), s = info.levels[level].sectors.find(s => s.code === $('sector').value);
  if (!s || s.dead || !Number.isFinite(amount) || amount <= 0) { $('sim-status').textContent = '산업과 양의 증가액을 확인하세요.'; return; }
  basket.push({ code: s.code, name: s.name, amount }); invalidate(); renderBasket();
};
$('clear').onclick = () => { basket = []; invalidate(); renderBasket(); };
$('run').onclick = async () => {
  if (!basket.length) { $('sim-status').textContent = '시나리오를 먼저 추가하세요.'; return; }
  const snapshot = JSON.stringify({ level, shocks: basket.map(s => ({ code: s.code, amount: s.amount })) });
  $('run').disabled = true; $('sim-status').textContent = '계산 중…';
  try {
    const r = await call('simulate', JSON.parse(snapshot));
    if (snapshot !== JSON.stringify({ level, shocks: basket.map(s => ({ code: s.code, amount: s.amount })) })) {
      $('sim-status').textContent = '입력이 변경되었습니다. 다시 계산하세요.'; return;
    }
    result = { ...r, level }; renderResult(); $('sim-status').textContent = '계산 완료. 아래 결과는 현재 시나리오에 대응합니다.';
  } catch (e) { invalidate(); $('sim-status').textContent = '계산 실패: ' + e.message; }
  finally { $('run').disabled = false; }
};
function renderResult() {
  $('results').hidden = false;
  $('cards').replaceChildren(...[
    ['수요 증가액', result.demand, '백만원'], ['생산유발액', result.production, '백만원'],
    ['수입유발액', result.imports, '백만원'], ['부가가치유발액', result.valueAdded, '백만원'],
    ['생산유발승수', result.multiplier, '생산유발액 ÷ 수요 증가액'], ['부가가치유발계수', result.vaRate, '부가가치유발액 ÷ 수요 증가액']
  ].map(([title, v, unit]) => { const d = text('div', title); d.className = 'card'; d.append(text('strong', fmt(v, v < 10 ? 4 : 3)), text('span', unit)); return d; }));
  const max = Math.max(...result.rows.map(r => r.production), 1);
  $('bars').replaceChildren(...result.rows.slice(0, 15).map(r => {
    const d = text('div', r.name + ' · ' + fmt(r.production) + '백만원'); d.className = 'bar';
    const t = document.createElement('div'); t.className = 'track'; const f = document.createElement('div'); f.className = 'fill';
    f.style.width = Math.max(0, r.production / max * 100) + '%'; t.append(f); d.append(t); return d;
  }));
  $('result-caption').textContent = LEVEL_NAME[result.level] + ' 기준 산업별 유발액 — 백만원, 생산유발액 내림차순 (직접효과 = 입력한 수요, 간접효과 = 생산유발 − 직접효과)';
  $('download').textContent = '전체 ' + result.rows.length + '개 산업 CSV 다운로드';
  $('result-rows').replaceChildren(...result.rows.map(r => {
    const tr = document.createElement('tr');
    [r.code, r.name, fmt(r.direct), fmt(r.indirect), fmt(r.production), fmt(r.imports), fmt(r.valueAdded)].forEach(v => td(tr, v)); return tr;
  }));
}
$('download').onclick = () => {
  if (!result) return;
  downloadCsv('io-2023-' + result.level + '-results.csv', [
    ['산업코드', '산업명', '직접효과_백만원', '간접효과_백만원', '생산유발액_백만원', '수입유발액_백만원', '부가가치유발액_백만원'],
    ...result.rows.map(r => [r.code, r.name, r.direct, r.indirect, r.production, r.imports, r.valueAdded])]);
};

/* ---------- 4. 연쇄효과 ---------- */
function renderLinkage() {
  if (!linkData) return;
  const rows = linkData.rows;
  const cnt = k => rows.filter(r => r.type === k).length;
  $('link-cards').replaceChildren(...Object.keys(TYPE_NAME).map(k => {
    const d = text('div', TYPE_NAME[k]); d.className = 'card'; d.style.borderLeft = '6px solid ' + TYPE_COLOR[k];
    d.append(text('strong', cnt(k) + '개'), text('span', '전체 ' + rows.length + '개 중')); return d;
  }));
  drawScatter(rows);
  const q = $('link-search').value.trim(), t = $('link-type').value, s = $('link-sort').value;
  let list = rows.filter(r => (!t || r.type === t) && (r.code + ' ' + r.name).includes(q));
  if (s !== 'code') list = [...list].sort((a, b) => b[s] - a[s]);
  $('link-rows').replaceChildren(...list.map(r => {
    const tr = document.createElement('tr');
    [r.code, r.name + (r.dead ? ' (전량 수입)' : ''), fmt(r.backward, 4), fmt(r.forward, 4), TYPE_NAME[r.type]].forEach(v => td(tr, v)); return tr;
  }));
}
for (const id of ['link-search', 'link-type', 'link-sort']) $(id).oninput = renderLinkage;
function drawScatter(rows) {
  const NS = 'http://www.w3.org/2000/svg', W = 640, H = 420, m = { l: 56, r: 16, t: 16, b: 48 };
  const xmax = Math.max(1.5, ...rows.map(r => r.backward)) * 1.05, ymax = Math.max(1.5, ...rows.map(r => r.forward)) * 1.05;
  const X = v => m.l + v / xmax * (W - m.l - m.r), Y = v => H - m.b - v / ymax * (H - m.t - m.b);
  const el = (n, a, t) => { const e = document.createElementNS(NS, n); for (const k in a) e.setAttribute(k, a[k]); if (t) e.textContent = t; return e; };
  const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, role: 'img', 'aria-label': '영향력계수(가로)와 감응도계수(세로) 산점도' });
  svg.append(el('line', { x1: X(1), y1: m.t, x2: X(1), y2: H - m.b, stroke: '#64748b', 'stroke-dasharray': '4 4' }),
    el('line', { x1: m.l, y1: Y(1), x2: W - m.r, y2: Y(1), stroke: '#64748b', 'stroke-dasharray': '4 4' }),
    el('rect', { x: m.l, y: m.t, width: W - m.l - m.r, height: H - m.t - m.b, fill: 'none', stroke: '#cbd5e1' }));
  for (let v = 0; v <= xmax; v += xmax > 6 ? 2 : 0.5) svg.append(el('text', { x: X(v), y: H - m.b + 16, 'text-anchor': 'middle', 'font-size': 11, fill: '#526478' }, v.toFixed(1)));
  for (let v = 0; v <= ymax; v += ymax > 6 ? 2 : 0.5) svg.append(el('text', { x: m.l - 6, y: Y(v) + 4, 'text-anchor': 'end', 'font-size': 11, fill: '#526478' }, v.toFixed(1)));
  svg.append(el('text', { x: (m.l + W - m.r) / 2, y: H - 8, 'text-anchor': 'middle', 'font-size': 12, fill: '#172d42' }, '영향력계수 (후방연쇄, 평균 = 1)'),
    el('text', { x: 14, y: H / 2, 'text-anchor': 'middle', 'font-size': 12, fill: '#172d42', transform: `rotate(-90 14 ${H / 2})` }, '감응도계수 (전방연쇄, 평균 = 1)'));
  const r = rows.length > 150 ? 2.8 : 4.5;
  for (const p of rows) { const c = el('circle', { cx: X(p.backward), cy: Y(p.forward), r, fill: TYPE_COLOR[p.type], 'fill-opacity': 0.75 }); c.append(el('title', {}, p.name + ' — 영향력 ' + p.backward.toFixed(3) + ', 감응도 ' + p.forward.toFixed(3))); svg.append(c); }
  const legend = document.createElement('p'); legend.className = 'note legend';
  for (const k of Object.keys(TYPE_NAME)) { const s = text('span', '● ' + TYPE_NAME[k]); s.style.color = TYPE_COLOR[k]; legend.append(s); }
  $('scatter-box').replaceChildren(svg, legend);
}

/* ---------- 5. 최종수요 항목별 유발 ---------- */
function renderFD() {
  if (!fdData) return;
  const m = $('fd-metric').value, short = info.fdNames.map(n => n.split(' ')[0]);
  $('fd-metric-th').textContent = METRIC_NAME[m];
  const tot = fdData.items.reduce((a, i) => a + i[m], 0), dem = fdData.items.reduce((a, i) => a + i.demand, 0);
  const trs = fdData.items.map(i => {
    const tr = document.createElement('tr');
    [i.name, fmt(i.demand, 0), fmt(i[m], 0), i.demand ? fmt(i[m] / i.demand, 4) : '-', tot ? fmt(i[m] / tot * 100, 2) : '-'].forEach(v => td(tr, v)); return tr;
  });
  const sum = document.createElement('tr'); sum.className = 'sum';
  [['합계'], [fmt(dem, 0)], [fmt(tot, 0)], [fmt(tot / dem, 4)], ['100']].forEach(([v]) => td(sum, v));
  $('fd-items').replaceChildren(...trs, sum);
  const head = document.createElement('tr'); ['코드', '산업', ...short, '합계', '수출 비중(%)'].forEach(h => head.append(text('th', h)));
  $('fd-head').replaceChildren(head);
  $('fd-sector-caption').textContent = LEVEL_NAME[level] + ' 산업별 ' + METRIC_NAME[m] + ' (백만원) — 합계 큰 순. 수출 비중 = 수출이 유발한 몫';
  const q = $('fd-search').value.trim(), ex = info.fdNames.findIndex(n => n.includes('수출'));
  const list = fdData.sectors.map(s => ({ s, t: s[m].reduce((a, b) => a + b, 0) })).filter(o => (o.s.code + ' ' + o.s.name).includes(q)).sort((a, b) => b.t - a.t);
  $('fd-rows').replaceChildren(...list.map(({ s, t }) => {
    const tr = document.createElement('tr');
    [s.code, s.name, ...s[m].map(v => fmt(v, 0)), fmt(t, 0), t > 0 ? fmt(s[m][ex] / t * 100, 1) : '-'].forEach(v => td(tr, v)); return tr;
  }));
}
$('fd-metric').onchange = renderFD; $('fd-search').oninput = renderFD;

/* ---------- 6. 분류별 비교 ---------- */
$('cmp-search').oninput = () => {
  const q = $('cmp-search').value.trim();
  options($('cmp-sector'), info.classification.filter(c => (c.code + ' ' + c.name).includes(q)).map(c => ({ code: c.code, name: c.name, dead: info.deadBasic.includes(c.code) })));
};
$('cmp-form').onsubmit = async e => {
  e.preventDefault();
  const amount = Number($('cmp-amount').value), code = $('cmp-sector').value;
  if (!code || !Number.isFinite(amount) || amount <= 0) { $('cmp-status').textContent = '산업과 양의 증가액을 확인하세요.'; return; }
  $('cmp-run').disabled = true; $('cmp-status').textContent = '계산 중…';
  try {
    const r = await call('compare', { shocks: [{ code, amount }] });
    $('cmp-rows').replaceChildren(...r.rows.map(x => {
      const tr = document.createElement('tr');
      [x.name, x.n, x.group, fmt(x.demand), fmt(x.production), fmt(x.imports), fmt(x.valueAdded), fmt(x.multiplier, 4)].forEach(v => td(tr, v)); return tr;
    }));
    $('cmp-status').textContent = '계산 완료. 분류가 거칠수록 충격이 묶음 전체의 수요 증가로 취급됩니다.';
  } catch (err) { $('cmp-status').textContent = '계산 실패: ' + err.message; }
  finally { $('cmp-run').disabled = false; }
};
/* 7. 연구용 비교: 집적회로와 승용차 */
(() => {
  const section = text('section', '');
  section.className = 'card';

  const amount = document.createElement('input');
  amount.type = 'number';
  amount.min = '1';
  amount.step = '1';
  amount.value = '10000';

  const label = text('label', '각 부문의 최종수요 증가액 (백만원) ');
  label.append(amount);

  const run = text('button', '집적회로·승용차 비교');
  const save = text('button', '결과 CSV 저장');
  save.disabled = true;

  const status = text('p', '먼저 상단에서 자료를 불러오세요.');
  status.setAttribute('aria-live', 'polite');

  const output = text('div', '');
  output.style.overflowX = 'auto';

  section.append(
    text('h2', '7. 연구용 비교: 집적회로와 승용차'),
    label, run, 
