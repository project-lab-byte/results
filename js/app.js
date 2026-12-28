import { toRecords, isZsd039, treat, mergeTreated, CANAIS, TIPOS, ORIGENS, TIPO_DEP, EXCLUDED_DEPS, EXCLUDED_CLIENT, O_PROPRIO } from './zsd039.js';
import { readXlsx, isZip } from './xlsx.js';
import { dayStart, addDays, sum, mean, quantile, groupBy, summarize, dist, daysBetween } from './metrics.js';
import { fetchPublished, publish, checkToken, getToken, saveToken, clearToken, extractionTime, freshness, ago, FRESH } from './publish.js';
import { requireLogin, logout, displayName } from './auth.js';
import { columnChart, hbarChart, donutChart, heatmap, sparkline, fmtInt, fmtPct, fmtNum, fmtCompact, hideTip } from './charts.js';

// ---------------------------------------------------------------- estado
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const LS = (k, v) => (v === undefined ? JSON.parse(localStorage.getItem('cx-' + k) || 'null') : localStorage.setItem('cx-' + k, JSON.stringify(v)));
const KEYS = ['canal', 'tipo', 'dep', 'transp', 'uf'];
const state = {
  all: [], now: 0, source: null, matrix: null,
  view: 'overview',
  preset: 'all', from: null, to: null,
  sel: { canal: null, tipo: null, dep: null, transp: null, uf: null }, // Set ou null (= todos)
  options: {},
  docSearch: '',
  com: LS('com') || { canal: 'Lojas', tipo: 'PA' }, // recorte da visão Comitê
};

const C_CANAL = { 'E-commerce': 'var(--series-1)', Lojas: 'var(--series-2)', Garantia: 'var(--series-3)' };
const C_TIPO = { PA: 'var(--series-7)', 'Peças': 'var(--series-4)' };
const colorCanal = (c) => C_CANAL[c] || 'var(--neutral-fill)';
const colorTipo = (t) => C_TIPO[t] || 'var(--neutral-fill)';
const REF = 'data de referência: <b>Emissão da NF</b>';
const VIEWS = {
  overview: ['Visão geral', `Documentos expedidos (ZSD039) · ${REF}`],
  comite: ['Comitê', `PA e peças por canal, no formato das reuniões de comitê · ${REF}`],
  ecommerce: ['E-commerce', `Canal 24 · ${REF}`],
  lojas: ['Lojas', `Canais 32 e 40 · ${REF}`],
  garantia: ['Garantia', `Canal 19 e depósito B416 (Blue Service) · ${REF}`],
  depositos: ['Depósitos', 'Produto acabado e peças, depósito a depósito'],
  prazos: ['Prazos', 'Do pedido à remessa e da remessa à nota fiscal, em dias corridos'],
  carriers: ['Transportadoras', 'Volume, valor e prazo por transportadora'],
  destinos: ['Destinos', 'Para onde a expedição vai: região, UF e cidade'],
  transf: ['Transferências', 'Transportadora <b>O PROPRIO</b> · Incoterms esperado: FOB'],
  docs: ['Documentos', 'Lista detalhada das notas do recorte'],
  data: ['Base & Metodologia', 'Tratamento da base e definições dos indicadores'],
};
const CANAL_VIEW = { ecommerce: 'E-commerce', lojas: 'Lojas', garantia: 'Garantia' };
const WD = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];
const d2 = (t) => new Date(t).toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' });
const d3 = (t) => new Date(t).toLocaleDateString('pt-BR');
const dt = (t) => (t == null ? '–' : new Date(t).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', year: '2-digit', hour: '2-digit', minute: '2-digit' }));
const isoDay = (t) => { const d = new Date(t); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const fromIso = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d).getTime(); };
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
function tt(title, rows) {
  return `<div class="tt-title">${title}</div>` + rows.map(([c, l, v]) => `<div class="tt-row"><span>${c ? `<i style="background:${c}"></i>` : ''}${l}</span><b>${v}</b></div>`).join('');
}
const ICON_SHEET = '<svg class="ico-sheet" viewBox="0 0 32 32" aria-hidden="true"><path d="M8 3h11l7 7v17a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z" fill="#1d7a46"/><path d="M19 3v5a2 2 0 0 0 2 2h5z" fill="#5fbf86"/><path d="M11.5 15l3.2 4.5-3.4 4.5h2.6l2.1-3 2.1 3h2.6l-3.4-4.5 3.2-4.5h-2.6l-1.9 2.8-1.9-2.8z" fill="#fff"/></svg>';
const legend = (items) => `<div class="legend">${items.map(([c, l, line]) => `<span><i class="${line ? 'line' : ''}" style="background:${c}"></i>${l}</span>`).join('')}</div>`;

// ---------------------------------------------------------------- base local (IndexedDB)
const DB = 'cockpit-expedicao', STORE = 'base';
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE);
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function idbGet(k) { const db = await idb(); return new Promise((res) => { const q = db.transaction(STORE).objectStore(STORE).get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(null); }); }
async function idbSet(k, v) { const db = await idb(); return new Promise((res, rej) => { const t = db.transaction(STORE, 'readwrite'); t.objectStore(STORE).put(v, k); t.oncomplete = res; t.onerror = () => rej(t.error); }); }

async function loadInitial() {
  const pub = await fetchPublished();
  let saved = null;
  try { saved = await idbGet('dataset'); } catch (e) { console.warn('IndexedDB indisponível', e); }
  const localNewer = saved?.matrix && saved.meta?.unpublished && (!pub || (saved.meta.loadedAt || 0) > (pub.meta.publishedAt || 0));
  if (localNewer) return ingest(saved.matrix, saved.meta);
  if (pub) return ingest(pub.matrix, { ...pub.meta, origin: 'published' });
  if (saved?.matrix) return ingest(saved.matrix, saved.meta);
  showEmpty();
}

async function handleFiles(files) {
  const list = [...files];
  if (!list.length) return;
  $('#loading').hidden = false;
  await new Promise((r) => setTimeout(r, 30));
  try {
    const parts = [];
    for (const f of list) {
      const buf = await f.arrayBuffer();
      if (!isZip(buf)) throw new Error(`${f.name}: salve a extração da ZSD039 em .xlsx.`);
      const m = await readXlsx(buf);
      if (!m.length || !isZsd039(m[0])) throw new Error(`${f.name}: as colunas não são da ZSD039.`);
      parts.push(treat(m));
    }
    const { matrix, stats } = mergeTreated(parts);
    const file = list.map((f) => f.name).join(' + ');
    const meta = { file, stats, loadedAt: Date.now(), unpublished: true, origin: 'local' };
    if (!ingest(matrix, meta)) return;
    meta.extractedAt = state.source.extractedAt;
    await idbSet('dataset', { matrix, meta }).catch(() => toast('Base carregada, mas não foi possível guardá-la neste navegador.'));
    toast('Base carregada ✓');
    openPublish(true);
  } catch (e) {
    console.error(e);
    alert('Não foi possível ler o arquivo.\n\n' + e.message);
  } finally { $('#loading').hidden = true; }
}

function ingest(matrix, meta = {}) {
  const all = toRecords(matrix);
  if (!all.length) { alert('Nenhum documento restou depois do tratamento da base.'); if (!state.all.length) showEmpty(); return false; }
  state.matrix = matrix;
  state.all = all;
  state.now = all.reduce((m, r) => Math.max(m, r.emiAt || 0), 0);
  state.source = { ...meta, rows: all.length, extractedAt: meta.extractedAt || extractionTime(meta.file, state.now) };
  const count = (k) => [...groupBy(all, k)].map(([value, g]) => ({ value, n: g.length })).sort((a, b) => b.n - a.n);
  state.options = Object.fromEntries(KEYS.map((k) => [k, count(k)]));
  const saved = LS('filters');
  KEYS.forEach((k) => {
    const v = (saved?.[k] || []).filter((x) => state.options[k].some((o) => o.value === x));
    state.sel[k] = v.length ? new Set(v) : null;
  });
  state.preset = saved?.preset || 'all';
  if (state.preset === 'custom') {
    const days = all.map((r) => r.emiDay).filter((d) => d != null);
    if (saved.from && days.some((d) => d >= saved.from && d <= saved.to)) { state.from = saved.from; state.to = saved.to; } else state.preset = 'all';
  }
  applyPreset(state.preset);
  $('#empty').hidden = true;
  $('#filters').hidden = false;
  $('#srcInfo').innerHTML = `<b>${esc(meta.file || 'Base')}</b><br>${fmtInt(all.length)} documentos · dados até ${dt(state.now)}`;
  hideBanner();
  renderStatus();
  buildFilters();
  render();
  return true;
}

// ---------------------------------------------------------------- selo de atualização e publicação
function renderStatus() {
  const s = state.source;
  const box = $('#status');
  if (!s) { box.innerHTML = ''; return; }
  const lvl = freshness(s.extractedAt);
  const label = { good: 'Base atualizada', warn: 'Base com atraso', bad: 'Base desatualizada' }[lvl];
  const who = s.publishedBy ? ` por ${esc(s.publishedBy)}` : '';
  const tip = [`Arquivo: ${s.file || '–'}`, `Extraída do SAP: ${dt(s.extractedAt)}`, s.publishedAt ? `Publicada${s.publishedBy ? ' por ' + s.publishedBy : ''}: ${dt(s.publishedAt)}` : 'Ainda não publicada para o time', `Verde até ${FRESH.greenH} h · amarelo até ${FRESH.yellowH} h`].join('\n');
  const local = s.unpublished
    ? `<button class="pill pill-local" id="stPub" title="Esta base está só neste navegador">● Só neste navegador · Publicar</button>` : '';
  box.innerHTML = `<button class="pill pill-${lvl}" id="stFresh" title="${esc(tip)}"><span class="pill-dot"></span><span><b>${label}</b> · extraída ${ago(s.extractedAt)}</span></button>
    <div class="pill-sub">${s.publishedAt ? `Publicada${who} em ${dt(s.publishedAt)}` : `Dados até ${dt(state.now)}`}</div>${local}`;
  $('#stFresh').onclick = () => checkForUpdate(true);
  if ($('#stPub')) $('#stPub').onclick = () => openPublish(false);
  document.title = `${lvl === 'good' ? '🟢' : lvl === 'warn' ? '🟡' : '🔴'} Cockpit Expedição`;
}
setInterval(() => state.source && renderStatus(), 60000);

function showBanner(kind, html, action) {
  const b = $('#banner');
  b.className = 'banner banner-' + kind;
  b.innerHTML = `<div>${html}</div>${action ? `<button class="btn primary" id="bnAct">${action.label}</button>` : ''}<button class="bn-x" id="bnX" aria-label="Fechar">×</button>`;
  b.hidden = false;
  if (action) $('#bnAct').onclick = action.fn;
  $('#bnX').onclick = hideBanner;
}
function hideBanner() { $('#banner').hidden = true; }

/** Procura base nova publicada por outra pessoa (sem token). */
let lastSeenPub = 0;
const CODE = document.querySelector('meta[name="cx-version"]')?.content;
/** Há uma versão mais nova do painel no ar? (código, não base) */
async function newCode() {
  try {
    const r = await fetch('index.html', { cache: 'no-store' });
    const v = r.ok && (await r.text()).match(/name="cx-version" content="([^"]+)"/)?.[1];
    return !!(CODE && v && v !== CODE);
  } catch { return false; }
}
async function checkForUpdate(manual = false) {
  if (await newCode()) {
    showBanner('info', '<b>Nova versão do painel disponível</b> — recarregue para ver as mudanças.', { label: 'Recarregar', fn: () => location.reload() });
    return;
  }
  const pub = await fetchPublished();
  const cur = state.source?.publishedAt || 0;
  if (!pub) { if (manual) toast('Nenhuma base publicada ainda.'); return; }
  const t = pub.meta.publishedAt || 0;
  if (t > cur && !(state.source?.unpublished && (state.source.loadedAt || 0) > t)) {
    if (manual) { ingest(pub.matrix, { ...pub.meta, origin: 'published' }); toast('Base atualizada ✓'); return; }
    if (t === lastSeenPub) return;
    lastSeenPub = t;
    showBanner('info', `<b>Nova base disponível</b> — publicada${pub.meta.publishedBy ? ' por ' + esc(pub.meta.publishedBy) : ''} em ${dt(t)} (extraída ${ago(pub.meta.extractedAt || t)}).`,
      { label: 'Atualizar agora', fn: () => ingest(pub.matrix, { ...pub.meta, origin: 'published' }) });
  } else if (manual) toast('Você já está vendo a base mais recente.');
}
setInterval(() => document.visibilityState === 'visible' && checkForUpdate(), 120000);
document.addEventListener('visibilitychange', () => document.visibilityState === 'visible' && checkForUpdate());
function toast(msg) {
  const t = $('#toast');
  t.textContent = msg;
  t.hidden = false;
  clearTimeout(toast.h);
  toast.h = setTimeout(() => (t.hidden = true), 4000);
}

function openPublish(afterImport) {
  const d = $('#pubDialog');
  const s = state.source;
  const token = getToken();
  $('#pubIntro').innerHTML = afterImport
    ? `<b>Base carregada:</b> ${fmtInt(s.rows)} documentos de expedição. Por enquanto ela está só neste navegador.`
    : `Envie a base atual (${fmtInt(s.rows)} documentos de expedição) para que todo o time veja os mesmos números.`;
  $('#pubTokenBox').hidden = !!token;
  $('#pubTokenOk').hidden = !token;
  $('#pubToken').value = '';
  $('#pubErr').hidden = true;
  $('#pubName').value = localStorage.getItem('cx-pub-name') || '';
  d.showModal();
}

async function doPublish() {
  const btn = $('#pubGo');
  const err = $('#pubErr');
  err.hidden = true;
  let token = getToken();
  const typed = $('#pubToken').value.trim();
  const name = $('#pubName').value.trim();
  if (!name) { err.textContent = 'Informe seu nome.'; err.hidden = false; return; }
  if (!token && !typed) { err.textContent = 'Informe o token.'; err.hidden = false; return; }
  localStorage.setItem('cx-pub-name', name);
  btn.disabled = true; btn.textContent = 'Publicando…';
  try {
    const chk = await checkToken(token || typed);
    if (!chk.ok) { if (token) { clearToken(); $('#pubTokenBox').hidden = false; $('#pubTokenOk').hidden = true; } throw new Error(chk.erro); }
    if (!token) { token = typed; if ($('#pubRemember').checked) saveToken(token); }
    const meta = { ...state.source, unpublished: false, origin: 'published', publishedAt: Date.now(), publishedBy: name };
    delete meta.rows;
    const payload = { meta, matrix: state.matrix };
    await publish(token, payload);
    state.source = { ...state.source, ...meta };
    await idbSet('dataset', { matrix: state.matrix, meta }).catch(() => {});
    lastSeenPub = meta.publishedAt;
    $('#pubDialog').close();
    renderStatus();
    showBanner('ok', `<b>Base publicada ✓</b> O site do time é atualizado em cerca de 1 minuto — quem estiver com o painel aberto verá o aviso de nova base.`);
    waitDeploy(meta.publishedAt);
  } catch (e) {
    err.textContent = e.message; err.hidden = false;
  } finally { btn.disabled = false; btn.textContent = 'Publicar para o time'; }
}

/** Confirma (sem token) quando o site já está servindo a base enviada. */
function waitDeploy(t) {
  let n = 0;
  const id = setInterval(async () => {
    n++;
    const pub = await fetchPublished();
    if (pub && pub.meta.publishedAt >= t) { clearInterval(id); showBanner('ok', `<b>Pronto: o time já está vendo a base nova</b> (publicada em ${dt(t)}).`); }
    else if (n >= 15) { clearInterval(id); showBanner('warn', 'A base foi enviada, mas o site ainda não refletiu a mudança. Recarregue a página em alguns minutos.'); }
  }, 20000);
}

function showEmpty() {
  $('#empty').hidden = false;
  $('#filters').hidden = true;
  $$('.view').forEach((v) => (v.hidden = true));
}

// ---------------------------------------------------------------- filtros
function applyPreset(p) {
  const today = dayStart(state.now);
  const days = state.all.map((r) => r.emiDay).filter((v) => v != null);
  let from, to = today;
  if (p === 'all') { from = Math.min(...days); to = Math.max(today, Math.max(...days)); }
  else if (p === 'today') from = today;
  else if (p === 'mtd') { const d = new Date(today); from = new Date(d.getFullYear(), d.getMonth(), 1).getTime(); }
  else if (p === 'lastm') { const d = new Date(today); from = new Date(d.getFullYear(), d.getMonth() - 1, 1).getTime(); to = new Date(d.getFullYear(), d.getMonth(), 0).getTime(); }
  else if (p === 'custom') return;
  else from = addDays(today, -(+p - 1));
  state.from = from; state.to = to;
}

function saveFilters() {
  const f = { preset: state.preset, from: state.from, to: state.to };
  KEYS.forEach((k) => (f[k] = state.sel[k] ? [...state.sel[k]] : []));
  LS('filters', f);
}

function buildFilters() {
  $('#fPreset').value = state.preset;
  $('#fFrom').value = isoDay(state.from);
  $('#fTo').value = isoDay(state.to);
  $$('.ms').forEach((box) => buildMS(box, box.dataset.key));
}

function buildMS(box, key) {
  const opts = state.options[key];
  const label = (v) => v;
  const cur = () => state.sel[key];
  const caption = () => {
    const s = cur();
    if (!s || s.size === opts.length) return 'Todos';
    if (s.size === 1) return label([...s][0]);
    return s.size + ' selecionados';
  };
  box.innerHTML = `<button class="ctrl" type="button" aria-haspopup="true"><span class="cap"></span><span class="caret">▼</span></button>
    <div class="ms-pop"><div class="ms-actions"><button data-a="all">Todos</button><button data-a="none">Limpar</button></div>
    ${opts.map((o) => `<label><input type="checkbox" value="${esc(o.value)}"> <span>${esc(label(o.value))}</span><span class="ms-count">${fmtInt(o.n)}</span></label>`).join('')}</div>`;
  const sync = () => {
    box.querySelector('.cap').textContent = caption();
    const s = cur();
    $$('input', box).forEach((i) => (i.checked = !s || s.has(i.value)));
  };
  sync();
  box.querySelector('.ctrl').addEventListener('click', (e) => {
    e.stopPropagation();
    $$('.ms.open').forEach((m) => m !== box && m.classList.remove('open'));
    box.classList.toggle('open');
  });
  box.querySelector('.ms-pop').addEventListener('click', (e) => e.stopPropagation());
  box.querySelector('.ms-pop').addEventListener('change', () => {
    const vals = $$('input', box).filter((i) => i.checked).map((i) => i.value);
    state.sel[key] = vals.length === opts.length ? null : new Set(vals);
    sync(); saveFilters(); render();
  });
  $$('.ms-actions button', box).forEach((b) => b.addEventListener('click', () => {
    state.sel[key] = b.dataset.a === 'all' ? null : new Set();
    sync(); saveFilters(); render();
  }));
}
document.addEventListener('click', () => $$('.ms.open').forEach((m) => m.classList.remove('open')));
/** Linha passa pelos filtros? `skip` lista as dimensões que a visão ignora. */
function pass(r, skip = []) {
  return r.emiDay != null && r.emiDay >= state.from && r.emiDay <= state.to
    && KEYS.every((k) => !state.sel[k] || skip.includes(k) || state.sel[k].has(r[k]));
}
/** Expedição (sem as transferências, que têm visão própria). */
const filtered = (skip) => state.all.filter((r) => !r.transf && pass(r, skip));
const transfers = () => state.all.filter((r) => r.transf && pass(r, ['transp']));

// ---------------------------------------------------------------- tabela genérica
const sortState = {};
function table(container, id, cols, rows, opts = {}) {
  const st = sortState[id] || (sortState[id] = { key: opts.sortKey || cols[1].key, dir: opts.sortDir || -1 });
  const sorted = [...rows].sort((a, b) => {
    const va = a[st.key], vb = b[st.key];
    if (va == null) return 1; if (vb == null) return -1;
    return (typeof va === 'string' ? va.localeCompare(vb, 'pt-BR') : va - vb) * st.dir;
  });
  const limit = opts.limit || 1e9;
  const maxes = {};
  cols.filter((c) => c.bar).forEach((c) => (maxes[c.key] = Math.max(1e-9, ...rows.map((r) => r[c.key] || 0))));
  const cell = (c, r) => {
    const v = r[c.key];
    const txt = c.html ? c.html(r) : c.fmt ? c.fmt(v, r) : esc(v);
    if (c.bar) return `<td class="num"><div class="cellbar">${txt}<span class="b" style="width:${Math.round((60 * (v || 0)) / maxes[c.key])}px"></span></div></td>`;
    return `<td class="${c.num ? 'num' : ''}">${txt}</td>`;
  };
  container.innerHTML = `<div class="table-wrap"><table class="data"><thead><tr>${cols.map((c) => `<th class="${c.num ? 'num' : ''}" data-k="${c.key}" title="${esc(c.title || '')}">${c.label} <span class="arrow">${st.key === c.key ? (st.dir < 0 ? '▼' : '▲') : ''}</span></th>`).join('')}</tr></thead>
    <tbody>${sorted.slice(0, limit).map((r, i) => `<tr data-i="${i}" class="${opts.onRow ? 'clickable' : ''}">${cols.map((c) => cell(c, r)).join('')}</tr>`).join('')}</tbody>
    ${opts.footer ? `<tfoot><tr>${cols.map((c) => cell(c, opts.footer)).join('')}</tr></tfoot>` : ''}</table></div>
    ${sorted.length > limit ? `<div class="note" style="margin-top:8px">Exibindo ${fmtInt(limit)} de ${fmtInt(sorted.length)} linhas — use a busca ou exporte o CSV para ver tudo.</div>` : ''}`;
  $$('th', container).forEach((th) => th.addEventListener('click', () => {
    const k = th.dataset.k;
    if (st.key === k) st.dir *= -1; else { st.key = k; st.dir = typeof rows[0]?.[k] === 'string' ? 1 : -1; }
    table(container, id, cols, rows, opts);
  }));
  if (opts.onRow) $$('tbody tr', container).forEach((tr) => tr.addEventListener('click', () => opts.onRow(sorted[+tr.dataset.i])));
}

function exportCSV(name, cols, rows) {
  const lines = [cols.map((c) => c.label).join(';')].concat(rows.map((r) => cols.map((c) => {
    const v = c.csv ? c.csv(r) : r[c.key];
    return typeof v === 'number' ? String(v).replace('.', ',') : '"' + String(v ?? '').replace(/"/g, '""') + '"';
  }).join(';')));
  const blob = new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

function setFilterOnly(key, value) {
  state.sel[key] = new Set([value]);
  $$('.ms').forEach((b) => b.dataset.key === key && buildMS(b, key));
  saveFilters(); render();
}

// ---------------------------------------------------------------- render
function goto(view) { location.hash = view; }

function render() {
  if (!state.all.length) return;
  hideTip();
  const v = state.view;
  const [title, sub] = VIEWS[v];
  $('#viewTitle').textContent = title;
  $('#viewSub').innerHTML = sub;
  $$('#nav button').forEach((b) => b.classList.toggle('active', b.dataset.view === v));
  $$('.view').forEach((s) => (s.hidden = s.id !== 'v-' + v));
  $('#fCanalWrap').hidden = !!CANAL_VIEW[v] || v === 'comite';
  $('#fTipoWrap').hidden = v === 'comite';
  $('#fTranspWrap').hidden = v === 'transf';
  const box = $('#v-' + v);
  if (v === 'data') return renderData(box);
  if (v === 'comite') return renderComite(box);
  const F = CANAL_VIEW[v] ? filtered(['canal']).filter((r) => r.canal === CANAL_VIEW[v]) : v === 'transf' ? transfers() : filtered();
  if (!F.length) { box.innerHTML = '<div class="card"><h3>Sem documentos neste recorte</h3><div class="desc">Ajuste o período ou os filtros acima.</div></div>'; return; }
  if (CANAL_VIEW[v]) return renderCanal(box, F, CANAL_VIEW[v]);
  ({ overview: renderOverview, depositos: renderDepositos, prazos: renderPrazos, carriers: renderCarriers, destinos: renderDestinos, transf: renderTransf, docs: renderDocs })[v](box, F);
}

function kpi(id, label, value, sub, help) {
  return `<div class="card kpi" id="${id}"><div class="k-label">${label} <span class="info" title="${esc(help)}">?</span></div><div class="k-value">${value}</div><div class="k-sub">${sub}</div><div class="k-spark"></div></div>`;
}
const brl = (v, compact = true) => {
  if (v == null || isNaN(v)) return '–';
  if (compact && Math.abs(v) >= 1e6) return 'R$ ' + fmtNum(v / 1e6, 2) + ' mi';
  if (compact && Math.abs(v) >= 1e4) return 'R$ ' + fmtNum(v / 1e3, 0) + ' mil';
  return 'R$ ' + fmtInt(v);
};
const dias = (v) => (v == null ? '–' : `${fmtNum(v, 1)} d`);
const share = (a, b) => (b ? a / b : 0);
const canalDot = (c) => `<span class="badge"><i class="cdot" style="background:${colorCanal(c)}"></i>${esc(c)}</span>`;
const tipoDot = (t) => `<span class="badge"><i class="cdot" style="background:${colorTipo(t)}"></i>${esc(t)}</span>`;
const present = (rows, key, order) => { const s = new Set(rows.map((r) => r[key])); return [...order.filter((o) => s.has(o)), ...[...s].filter((o) => !order.includes(o))]; };
const byKey = (rows, key) => [...groupBy(rows, key)].map(([name, g]) => ({ name, rows: g, ...summarize(g), share: share(g.length, rows.length) })).sort((a, b) => b.docs - a.docs);

function chips(F, extra = []) {
  const parts = [state.from === state.to ? `NF de ${d3(state.from)}` : `NF de ${d3(state.from)} a ${d3(state.to)}`, `${fmtInt(F.length)} documentos no recorte`, ...extra];
  return `<div class="chips">${parts.map((p) => `<span class="chip">${p}</span>`).join('')}</div>`;
}
/** KPIs comuns a todas as visões de expedição. */
function kpiRow(S, last) {
  return `<div class="grid g-kpi">
    ${kpi('k-docs', 'Documentos', fmtInt(S.docs), `${fmtInt(S.docsDay)} por dia com emissão`, 'Notas fiscais emitidas no período, uma por documento da ZSD039.')}
    ${kpi('k-valor', 'Valor expedido', brl(S.valor), `${brl(share(S.valor, S.days))} por dia`, 'Soma do valor das notas fiscais.')}
    ${kpi('k-vol', 'Volumes', fmtInt(S.vol), `${fmtNum(S.volDoc, 2)} por documento`, 'Soma dos volumes das notas.')}
    ${kpi('k-ticket', 'Ticket médio', brl(S.ticket, false), 'valor por documento', 'Valor expedido ÷ documentos.')}
    ${kpi('k-rem', 'Remessa → NF', dias(S.remAvg), `${fmtPct(S.d0)} no mesmo dia`, 'Média de dias corridos entre a data da remessa e a emissão da NF.')}
    ${last || kpi('k-ped', 'Pedido → NF', dias(S.pedAvg), `mediana ${dias(S.pedMed)}`, 'Média de dias corridos entre a criação do pedido e a emissão da NF.')}
  </div>`;
}
function kpiSparks(F) {
  const g = groupBy(F, 'emiDay');
  const days = daysBetween(state.from, state.to).filter((d) => g.has(d));
  if (days.length < 3) return;
  const put = (id, f) => { const el = $(`#v-${state.view} #${id} .k-spark`); if (el) sparkline(el, days.map((d) => f(g.get(d))), 'var(--series-1)'); };
  put('k-docs', (r) => r.length); put('k-valor', (r) => sum(r.map((x) => x.valor))); put('k-vol', (r) => sum(r.map((x) => x.vol)));
}
function pickDay(day) {
  state.preset = 'custom'; state.from = state.to = day;
  buildFilters(); saveFilters(); render();
}
/** Colunas diárias empilhadas por canal ou tipo. */
function dailyChart(box, F, key, order, color) {
  const days = daysBetween(state.from, state.to);
  const g = groupBy(F, 'emiDay');
  const names = present(F, key, order);
  const n = (d, k) => (g.get(d) || []).filter((r) => r[key] === k).length;
  const tot = days.map((d) => (g.get(d) || []).length);
  columnChart(box, {
    categories: days.map(d2), stacked: true, height: 280,
    series: names.map((k) => ({ key: k, label: k, color: color(k), values: days.map((d) => n(d, k)) })),
    xLabel: (i) => d2(days[i]), xLabel2: (i) => WD[new Date(days[i]).getDay()],
    topLabel: (i) => (tot[i] && days.length <= 31 ? fmtCompact(tot[i]) : ''),
    tooltip: (i) => tt(`${WD[new Date(days[i]).getDay()]}, ${d3(days[i])}`, [...names.map((k) => [color(k), esc(k), fmtInt(n(days[i], k))]), ['', 'Total', fmtInt(tot[i])], ['', 'Valor', brl(sum((g.get(days[i]) || []).map((r) => r.valor)))]]),
    onClick: (i) => tot[i] && pickDay(days[i]),
  });
}
const legendOf = (F, key, order, color) => legend(present(F, key, order).map((k) => [color(k), esc(k)]));
/** Ranking em barras: documentos, com valor e prazo no detalhe. */
function rankBars(box, rows, { color, onClick, value = 'docs' } = {}) {
  hbarChart(box, rows.map((r) => ({
    label: esc(r.name), raw: r.name, value: r[value], color: color ? color(r.name) : 'var(--series-1)',
    display: value === 'valor' ? brl(r.valor) : value === 'vol' ? fmtInt(r.vol) : `${fmtInt(r.docs)} · ${fmtPct(r.share)}`,
    tooltip: tt(esc(r.name), [['', 'Documentos', fmtInt(r.docs)], ['', '% dos documentos', fmtPct(r.share)], ['', 'Valor', brl(r.valor)], ['', 'Volumes', fmtInt(r.vol)], ['', 'Remessa → NF', dias(r.remAvg)]]),
  })), onClick ? { onClick: (d) => onClick(d.raw) } : {});
}
const metricCols = [
  { key: 'docs', label: 'Docs', num: true, bar: true, fmt: fmtInt },
  { key: 'share', label: '% docs', num: true, fmt: (v) => fmtPct(v) },
  { key: 'valor', label: 'Valor', num: true, fmt: (v) => brl(v) },
  { key: 'vol', label: 'Volumes', num: true, fmt: fmtInt },
  { key: 'ticket', label: 'Ticket', num: true, fmt: (v) => brl(v, false) },
  { key: 'remAvg', label: 'Remessa → NF', num: true, fmt: dias, title: 'Média em dias corridos' },
  { key: 'pedAvg', label: 'Pedido → NF', num: true, fmt: dias, title: 'Média em dias corridos' },
];
const totalRow = (F, name = 'Total') => ({ name, dep: name, tipo: '', canal: '', regiao: '', uf: '', ...summarize(F), share: 1 });
function depRows(F) {
  return [...groupBy(F, (r) => `${r.canal}|${r.tipo}|${r.dep}`)].map(([k, g]) => {
    const [canal, tipo, dep] = k.split('|');
    return { canal, tipo, dep, ...summarize(g), share: share(g.length, F.length) };
  });
}
const blankIf = (r, html) => (r.canal === '' && r.tipo === '' ? '' : html);

// ---------------------------------------------------------------- Visão geral
function renderOverview(box, F) {
  const S = summarize(F), T = transfers();
  box.innerHTML = `${chips(F)}
  ${kpiRow(S, kpi('k-transf', 'Transferências', fmtInt(T.length), `${brl(sum(T.map((r) => r.valor)))} · fora dos demais números`, 'Documentos da transportadora O PROPRIO, analisados só na visão Transferências.'))}
  <div class="grid g3">
    <div class="card"><div class="card-head"><div><h3>Expedição por dia</h3><div class="desc">Documentos por canal</div></div>${legendOf(F, 'canal', CANAIS, colorCanal)}</div><div class="chart-box" id="o-day"></div></div>
    <div class="card"><h3>Leitura automática</h3><div class="desc">Destaques do recorte</div><div id="o-ins">${insights(F, S)}</div></div>
  </div>
  <div class="grid g-3 mt">
    <div class="card"><h3>Documentos por canal</h3><div class="desc">Participação nas notas</div><div id="o-canal"></div></div>
    <div class="card"><h3>Valor por canal</h3><div class="desc">Participação no valor expedido, em R$</div><div id="o-valor"></div></div>
    <div class="card"><h3>Remessa → NF</h3><div class="desc">Documentos por dia corrido</div><div id="o-dia"></div></div>
  </div>
  <div class="card mt"><h3>SLA por canal</h3><div class="desc">Dias corridos, NF emitidas de ${d3(state.from)} a ${d3(state.to)}</div><div id="o-sla"></div></div>
  <div class="card mt"><h3>Canais, tipo e depósitos</h3><div class="desc">Cada canal com seus depósitos de produto acabado (PA) e peças</div><div id="o-tab"></div></div>
  ${validarCard(F)}`;
  kpiSparks(F); validarTable(F, box);
  dailyChart($('#o-day'), F, 'canal', CANAIS, colorCanal);
  const cs = byKey(F, 'canal');
  const open = (c) => { const v = Object.keys(CANAL_VIEW).find((k) => CANAL_VIEW[k] === c); if (v) goto(v); };
  const part = (id, k, f, opts) => donutChart($(id), cs.map((r) => ({ label: esc(r.name), color: colorCanal(r.name), value: r[k], display: f(r[k]), name: r.name })), { ...opts, onClick: (d) => open(d.name), tooltip: (d, p) => tt(d.label, [['', opts.nome, f(d.value)], ['', '% do total', fmtPct(p)]]) });
  part('#o-canal', 'docs', fmtInt, { nome: 'Documentos', label: 'documentos' });
  part('#o-valor', 'valor', brl, { nome: 'Valor', label: 'valor expedido', total: brl(S.valor).replace('R$ ', '') });
  diaDonut($('#o-dia', box), S);
  table($('#o-sla'), 'ov-sla', [{ key: 'name', label: 'Canal', html: (r) => (r.name ? canalDot(r.name) : '<b>Total</b>') }, ...slaCols], cs, { sortKey: 'docs', footer: { ...S, name: '' }, onRow: (r) => open(r.name) });
  table($('#o-tab'), 'ov-dep', [
    { key: 'canal', label: 'Canal', html: (r) => (r.canal ? canalDot(r.canal) : '<b>Total</b>') },
    { key: 'tipo', label: 'Tipo', html: (r) => blankIf(r, tipoDot(r.tipo)) },
    { key: 'dep', label: 'Depósito', html: (r) => blankIf(r, `<b>${esc(r.dep)}</b>`) }, ...metricCols,
  ], depRows(F), { sortKey: 'docs', footer: totalRow(F), onRow: (r) => open(r.canal) });
}

function insights(F, S) {
  const out = [];
  const add = (k, h) => out.push(`<div class="insight"><span class="ico ${k}">${{ good: '✓', bad: '!', info: 'i' }[k]}</span><div>${h}</div></div>`);
  const cs = byKey(F, 'canal'), byVal = [...cs].sort((a, b) => b.valor - a.valor)[0];
  add('info', `<b>${esc(cs[0].name)}</b> responde por ${fmtPct(cs[0].share)} dos documentos${byVal.name === cs[0].name ? ` e ${fmtPct(share(byVal.valor, S.valor))} do valor` : `; <b>${esc(byVal.name)}</b> lidera em valor, com ${fmtPct(share(byVal.valor, S.valor))}`}.`);
  const days = byKey(F, 'emiDay');
  if (days.length > 1) add('info', `Pico em <b>${d2(days[0].name)}</b>: ${fmtInt(days[0].docs)} documentos, ${fmtNum(days[0].docs / S.docsDay, 1)}× a média diária.`);
  const ca = byKey(F, 'transp');
  if (ca.length > 1) add('info', `<b>${esc(ca[0].name)}</b> leva ${fmtPct(ca[0].share)} dos documentos; as 3 maiores somam ${fmtPct(sum(ca.slice(0, 3).map((c) => c.share)))}.`);
  if (S.d1 != null) add(S.d1 >= 0.5 ? 'good' : 'info', `${fmtPct(S.d1)} das remessas viram nota até o dia seguinte; 90% saem em até ${fmtNum(S.remP90, 0)} dias.`);
  const slow = depRows(F).filter((d) => d.docs >= 30 && d.remAvg != null).sort((a, b) => b.remAvg - a.remAvg)[0];
  if (slow && slow.remAvg > S.remAvg * 1.2) add('bad', `Maior prazo de faturamento: <b>${esc(slow.dep)}</b> (${esc(slow.canal)}), ${dias(slow.remAvg)} em média após a remessa.`);
  const val = F.filter((r) => r.validar);
  if (val.length) add('bad', `<b>${fmtInt(val.length)} ${val.length === 1 ? 'documento' : 'documentos'} a validar</b> com o comercial: ${esc([...new Set(val.map((r) => r.validar))].join('; '))}.`);
  const uf = byKey(F, 'uf');
  if (uf.length > 1) add('info', `<b>${esc(uf[0].name)}</b> é o principal destino, com ${fmtPct(uf[0].share)} dos documentos.`);
  return out.join('');
}

// ---------------------------------------------------------------- documentos a validar com o comercial
const validarCard = (rows) => (rows.some((r) => r.validar) ? '<div class="card mt"><h3>A validar com o comercial</h3><div class="desc">Depósito em canal diferente do esperado; o documento segue contado no canal do SAP</div><div class="val-tab"></div></div>' : '');
function validarTable(rows, box) {
  const el = $('.val-tab', box);
  if (el) table(el, 'validar', [
    { key: 'nf', label: 'NF', html: (r) => `<b>${esc(r.nf)}</b>` }, { key: 'emiAt', label: 'Emissão', fmt: (v) => dt(v) }, { key: 'pedido', label: 'Pedido' },
    { key: 'validar', label: 'Motivo' }, { key: 'canalCod', label: 'Canal SAP' }, { key: 'canal', label: 'Contado em', html: (r) => canalDot(r.canal) }, { key: 'centro', label: 'Centro' },
    { key: 'vol', label: 'Vol.', num: true, fmt: fmtInt }, { key: 'valor', label: 'Valor', num: true, fmt: (v) => brl(v, false) },
  ], rows.filter((r) => r.validar), { sortKey: 'emiAt', limit: 50 });
}

// ---------------------------------------------------------------- Comitê
const C_DIA = ['var(--series-3)', 'var(--series-1)', 'var(--series-4)', 'var(--series-2)'];
const C_VOL = 'var(--series-2)';
function renderComite(box) {
  const { canal, tipo } = state.com;
  const all = filtered(['canal', 'tipo']).filter((r) => r.canal === canal);
  const F = all.filter((r) => r.tipo === tipo);
  const S = summarize(F);
  // mesmo período do mês anterior, só quando a base carregada o cobre
  const back = (t) => { const d = new Date(t), last = new Date(d.getFullYear(), d.getMonth(), 0).getDate(); return new Date(d.getFullYear(), d.getMonth() - 1, Math.min(d.getDate(), last)).getTime(); };
  const p0 = back(state.from), p1 = back(state.to);
  const covered = state.from > p1 && state.all.some((r) => r.emiDay != null && r.emiDay <= p0);
  const P = covered ? summarize(state.all.filter((r) => !r.transf && r.canal === canal && r.tipo === tipo && r.emiDay >= p0 && r.emiDay <= p1 && ['dep', 'transp', 'uf'].every((k) => !state.sel[k] || state.sel[k].has(r[k])))) : null;
  const vs = (k, alt) => { if (!P || !P[k]) return alt; const g = S[k] / P[k] - 1; return `${g >= 0 ? '+' : '−'}${fmtPct(Math.abs(g))} vs ${d2(p0)} a ${d2(p1)}`; };
  const seg = (key, items, cur) => `<div class="seg" role="group" data-seg="${key}">${items.map((c) => `<button class="${c === cur ? 'on' : ''}" aria-pressed="${c === cur}" data-v="${esc(c)}">${esc(c)}</button>`).join('')}</div>`;
  const head = `<div class="com-bar">${seg('canal', CANAIS, canal)}${seg('tipo', TIPOS, tipo)}${chips(F)}</div>`;
  const wire = () => $$('[data-seg] button', box).forEach((b) => (b.onclick = () => { state.com = { ...state.com, [b.parentNode.dataset.seg]: b.dataset.v }; LS('com', state.com); render(); }));
  if (!F.length) { box.innerHTML = `${head}<div class="card"><h3>Sem ${tipo === 'PA' ? 'PA' : 'peças'} em ${esc(canal)}</h3><div class="desc">Nenhum documento no período e filtros atuais.</div></div>`; wire(); return; }
  const lojas = canal === 'Lojas', by = lojas ? 'origem' : 'centro';
  const origLbl = lojas ? 'Nacional × importado' : 'Centro emissor';
  const fil = F.filter((r) => r.filial), cli = F.filter((r) => !r.filial);
  const nome = tipo === 'PA' ? 'produto acabado' : 'peças';
  box.innerHTML = `${head}
  <div class="grid g-2k">
    ${kpi('k-docs', 'Documentos', fmtInt(S.docs), vs('docs', `${fmtInt(S.docsDay)} por dia com emissão`), 'Notas fiscais emitidas no período.')}
    ${kpi('k-vol', 'Volumes', fmtInt(S.vol), vs('vol', `${fmtNum(S.volDoc, 2)} por documento`), 'Soma dos volumes das notas.')}
    ${kpi('k-valor', 'Valor expedido', brl(S.valor), vs('valor', `ticket ${brl(S.ticket, false)}`), 'Soma do valor das notas fiscais.')}
    ${kpi('k-part', `${esc(tipo)} no canal`, fmtPct(share(S.docs, all.length)), `dos documentos de ${esc(canal)}`, 'Documentos deste tipo ÷ documentos do canal.')}
  </div>
  <div class="grid g-3">
    <div class="card"><h3>Remessa → NF</h3><div class="desc">Documentos por dia corrido</div><div id="m-dia"></div></div>
    <div class="card"><h3>${origLbl}: documentos</h3><div class="desc">Participação nas notas</div><div id="m-odoc"></div></div>
    <div class="card"><h3>${origLbl}: volumes</h3><div class="desc">Participação nos volumes</div><div id="m-ovol"></div></div>
  </div>
  <div class="card mt"><div class="card-head"><div><h3>Documentos × volumes por dia</h3><div class="desc">Dias com emissão, ${nome}</div></div>${legend([['var(--series-1)', 'Documentos'], [C_VOL, 'Volumes']])}</div><div class="chart-box" id="m-day"></div></div>
  <div class="grid g3 mt">
    <div class="card"><h3>Transportadoras</h3><div class="desc">10 maiores em volumes</div><div class="chart-box" id="m-carr"></div></div>
    <div class="card"><h3>3 maiores cidades</h3><div class="desc">${fil.length ? 'Clientes, em volumes' : 'Em volumes'}</div>${podium(cli)}
    ${fil.length ? `<h3 class="mt">3 maiores filiais</h3><div class="desc">Filiais próprias, em volumes</div>${podium(fil)}` : ''}</div>
  </div>
  ${validarCard(F)}`;
  wire(); kpiSparks(F); validarTable(F, box);
  diaDonut($('#m-dia', box), S);
  const names = lojas ? [...ORIGENS, null] : byKey(F, 'centro').map((r) => r.name);
  const pal = ['var(--series-1)', 'var(--series-4)', 'var(--series-3)', 'var(--series-7)', 'var(--series-2)'];
  const parts = names.map((n, i) => ({ n: n ?? 'Outros centros', g: F.filter((r) => r[by] === n), color: n == null ? 'var(--neutral-fill)' : pal[i] || 'var(--neutral-fill)' })).filter((x) => x.g.length);
  const donut = (id, f, label) => donutChart($(id), parts.map((x) => ({ label: esc(x.n), color: x.color, value: f(x.g) })), { label, tooltip: (d, p) => tt(d.label, [['', label === 'volumes' ? 'Volumes' : 'Documentos', fmtInt(d.value)], ['', '% do total', fmtPct(p)]]) });
  donut('#m-odoc', (g) => g.length, 'documentos');
  donut('#m-ovol', (g) => sum(g.map((r) => r.vol)), 'volumes');
  const g = groupBy(F, 'emiDay'), days = daysBetween(state.from, state.to).filter((d) => g.has(d));
  const vols = days.map((d) => sum(g.get(d).map((r) => r.vol)));
  columnChart($('#m-day'), {
    categories: days.map(d2), stacked: false, barLabels: true, height: 290,
    series: [{ key: 'd', color: 'var(--series-1)', values: days.map((d) => g.get(d).length) }, { key: 'v', color: C_VOL, values: vols }],
    xLabel: (i) => d2(days[i]), xLabel2: (i) => WD[new Date(days[i]).getDay()],
    tooltip: (i) => tt(`${WD[new Date(days[i]).getDay()]}, ${d3(days[i])}`, [['var(--series-1)', 'Documentos', fmtInt(g.get(days[i]).length)], [C_VOL, 'Volumes', fmtInt(vols[i])], ['', 'Valor', brl(sum(g.get(days[i]).map((r) => r.valor)))]]),
    onClick: (i) => pickDay(days[i]),
  });
  rankBars($('#m-carr'), byKey(F, 'transp').sort((a, b) => b.vol - a.vol).slice(0, 10), { value: 'vol', onClick: (v) => setFilterOnly('transp', v) });
}
/** Três maiores cidades de destino em volumes. */
function podium(rows) {
  const top = [...groupBy(rows, (r) => `${r.cidade || '–'} / ${r.uf}`)].map(([name, g]) => ({ name, ...summarize(g) })).sort((a, b) => b.vol - a.vol || b.docs - a.docs).slice(0, 3);
  return top.length ? `<ol class="podium">${top.map((r, i) => `<li><span class="pos">${i + 1}</span><div><b>${esc(r.name)}</b><div class="note">${fmtInt(r.docs)} docs · ${brl(r.valor)}</div></div><span class="q">${fmtInt(r.vol)}</span></li>`).join('')}</ol>` : '<div class="note">Sem movimento no recorte</div>';
}

// ---------------------------------------------------------------- E-commerce, Lojas e Garantia
function renderCanal(box, F, canal) {
  const S = summarize(F);
  const filiais = F.filter((r) => r.filial);
  const extra = canal === 'Lojas' ? [`${fmtInt(filiais.length)} para filiais próprias`] : [];
  const tipos = present(F, 'tipo', TIPOS);
  const deps = depRows(F);
  box.innerHTML = `${chips(F, extra)}${kpiRow(S)}
  <div class="grid g3">
    <div class="card"><div class="card-head"><div><h3>Expedição por dia</h3><div class="desc">Documentos de PA e peças</div></div>${legendOf(F, 'tipo', TIPOS, colorTipo)}</div><div class="chart-box" id="c-day"></div></div>
    <div class="card"><h3>PA e peças</h3><div class="desc">Produto acabado e peças no canal</div>${TIPOS.concat(tipos.filter((t) => !TIPOS.includes(t))).map((t) => {
      const s = summarize(F.filter((r) => r.tipo === t));
      return `<div class="split"><div class="split-h">${tipoDot(t)}<b>${fmtPct(share(s.docs, S.docs))}</b></div><div class="split-bar"><i style="width:${(100 * share(s.docs, S.docs)).toFixed(1)}%;background:${colorTipo(t)}"></i></div><div class="note">${s.docs ? `${fmtInt(s.docs)} docs · ${brl(s.valor)} · ${fmtInt(s.vol)} volumes · remessa → NF ${dias(s.remAvg)}` : 'Sem movimento no recorte'}</div></div>`;
    }).join('')}</div>
  </div>
  <div class="card mt"><h3>Depósitos do canal</h3><div class="desc">Produto acabado (PA) e peças</div><div id="c-dep"></div></div>
  <div class="grid g2 mt">
    <div class="card"><h3>Transportadoras</h3><div class="desc">10 maiores em documentos</div><div class="chart-box" id="c-carr"></div></div>
    <div class="card"><h3>UF de destino</h3><div class="desc">10 maiores em documentos</div><div class="chart-box" id="c-uf"></div></div>
  </div>
  <div class="grid g2 mt">
    <div class="card"><h3>Centros</h3><div class="desc">Centro emissor da nota</div><div id="c-centro"></div></div>
    <div class="card"><h3>Remessa → NF</h3><div class="desc">Documentos por dia corrido</div><div id="c-dist"></div></div>
  </div>
  ${canal === 'Lojas' ? '<div class="card mt"><h3>Canais 32 e 40</h3><div class="desc">Abertura dos dois códigos que formam Lojas</div><div id="c-cod"></div></div>' : ''}
  ${validarCard(F)}`;
  kpiSparks(F); validarTable(F, box);
  dailyChart($('#c-day', box), F, 'tipo', TIPOS, colorTipo);
  table($('#c-dep', box), 'dep-' + canal, [
    { key: 'dep', label: 'Depósito', html: (r) => `<b>${esc(r.dep)}</b>` },
    { key: 'tipo', label: 'Tipo', html: (r) => (r.tipo ? tipoDot(r.tipo) : '') }, ...metricCols,
  ], deps, { sortKey: 'docs', footer: totalRow(F) });
  rankBars($('#c-carr', box), byKey(F, 'transp').slice(0, 10), { onClick: (v) => setFilterOnly('transp', v) });
  rankBars($('#c-uf', box), byKey(F, 'uf').slice(0, 10), { onClick: (v) => setFilterOnly('uf', v) });
  table($('#c-centro', box), 'cen-' + canal, [{ key: 'name', label: 'Centro' }, ...metricCols.slice(0, 3), metricCols[5]], byKey(F, 'centro'), { sortKey: 'docs' });
  diaDonut($('#c-dist', box), S);
  if (canal === 'Lojas') table($('#c-cod', box), 'cod-lojas', [{ key: 'name', label: 'Canal', html: (r) => `<b>${esc(r.name)}</b>` }, ...metricCols], byKey(F, 'canalCod'), { sortKey: 'docs' });
}

/** Rosca D+0, D+1, D+2 e D+3 ou mais, da remessa à NF. */
function diaDonut(el, S) {
  donutChart(el, dist(S.dRem, 3).map((v, i) => ({ label: i === 3 ? 'D+3 ou mais' : `D+${i}`, color: C_DIA[i], value: v })), { label: 'documentos', tooltip: (d, f) => tt(d.label, [['', 'Documentos', fmtInt(d.value)], ['', '% do total', fmtPct(f)]]) });
}
const slaCols = [
  { key: 'docs', label: 'Docs', num: true, fmt: fmtInt },
  { key: 'pedAvg', label: 'Pedido → NF', num: true, fmt: dias }, { key: 'remAvg', label: 'Remessa → NF', num: true, bar: true, fmt: dias },
  { key: 'remP90', label: 'P90 remessa → NF', num: true, fmt: dias, title: '90% dos documentos saem em até este prazo' },
  { key: 'd0', label: 'D+0', num: true, fmt: (v) => fmtPct(v) }, { key: 'd1', label: 'Até D+1', num: true, fmt: (v) => fmtPct(v) }, { key: 'd2', label: 'Até D+2', num: true, fmt: (v) => fmtPct(v) },
];

/** Distribuição D+0 … D+7 ou mais, em % de cada grupo. */
function distChart(box, groups, cap = 7) {
  const g = groups.filter((x) => x.values.length).map((x) => ({ ...x, n: dist(x.values, cap) }));
  const lab = (i) => (i === cap ? `D+${cap} ou mais` : `D+${i}`);
  columnChart(box, {
    categories: Array.from({ length: cap + 1 }, (_, i) => lab(i)), stacked: false, height: 240, yFormat: (v) => fmtPct(v, 0),
    series: g.map((x) => ({ key: x.name, label: x.name, color: x.color, values: x.n.map((v) => v / x.values.length) })),
    xLabel: (i) => (i === cap ? `D+${cap}…` : `D+${i}`),
    tooltip: (i) => tt(lab(i), g.map((x) => [x.color, esc(x.name), `${fmtPct(x.n[i] / x.values.length)} · ${fmtInt(x.n[i])}`])),
  });
}

// ---------------------------------------------------------------- Depósitos
function renderDepositos(box, F) {
  const tipos = [...TIPOS, ...present(F, 'tipo', TIPOS).filter((t) => !TIPOS.includes(t))];
  box.innerHTML = `${chips(F)}
  <div class="grid g2">${tipos.map((t, i) => {
    const s = summarize(F.filter((r) => r.tipo === t));
    return `<div class="card"><div class="card-head"><div><h3>${t === 'PA' ? 'Produto acabado (PA)' : esc(t)}</h3><div class="desc">${s.docs ? `${fmtInt(s.docs)} documentos · ${brl(s.valor)} · ${fmtInt(s.vol)} volumes` : 'Sem movimento no recorte'}</div></div></div><div class="chart-box" id="d-t${i}"></div></div>`;
  }).join('')}</div>
  <div class="card mt"><div class="card-head"><div><h3>Expedição por dia</h3><div class="desc">Documentos de PA e peças</div></div>${legendOf(F, 'tipo', TIPOS, colorTipo)}</div><div class="chart-box" id="d-day"></div></div>
  <div class="card mt"><h3>Depósito × canal</h3><div class="desc">Produtividade, valor e prazo</div><div id="d-tab"></div></div>`;
  tipos.forEach((t, i) => {
    const rows = F.filter((r) => r.tipo === t);
    if (rows.length) rankBars($('#d-t' + i), byKey(rows, 'dep'), { color: () => colorTipo(t), onClick: (v) => setFilterOnly('dep', v) });
  });
  dailyChart($('#d-day'), F, 'tipo', TIPOS, colorTipo);
  table($('#d-tab'), 'dep-all', [
    { key: 'dep', label: 'Depósito', html: (r) => `<b>${esc(r.dep)}</b>` },
    { key: 'tipo', label: 'Tipo', html: (r) => (r.tipo ? tipoDot(r.tipo) : '') },
    { key: 'canal', label: 'Canal', html: (r) => (r.canal ? canalDot(r.canal) : '') },
    ...metricCols, { key: 'docsDay', label: 'Docs/dia', num: true, fmt: (v) => fmtNum(v, 1) },
  ], depRows(F), { sortKey: 'docs', footer: totalRow(F) });
}

// ---------------------------------------------------------------- Prazos
function renderPrazos(box, F) {
  const S = summarize(F);
  const dSep = F.map((r) => r.dSep).filter((v) => v != null);
  const canais = present(F, 'canal', CANAIS);
  const hrs = F.filter((r) => r.hora != null).map((r) => Math.floor(r.hora / 60));
  const h0 = Math.min(...hrs), h1 = Math.max(...hrs);
  const hours = hrs.length ? Array.from({ length: h1 - h0 + 1 }, (_, i) => h0 + i) : [];
  box.innerHTML = `${chips(F)}
  <div class="grid g-kpi">
    ${kpi('p-sep', 'Pedido → remessa', dias(mean(dSep)), `mediana ${dias(quantile(dSep, 0.5))}`, 'Média de dias corridos entre a criação do pedido e a data da remessa.')}
    ${kpi('p-rem', 'Remessa → NF', dias(S.remAvg), `90% em até ${fmtNum(S.remP90, 0)} dias`, 'Média de dias corridos entre a data da remessa e a emissão da NF.')}
    ${kpi('p-ped', 'Pedido → NF', dias(S.pedAvg), `90% em até ${fmtNum(S.pedP90, 0)} dias`, 'Média de dias corridos entre a criação do pedido e a emissão da NF.')}
    ${kpi('p-d0', 'NF no dia da remessa', fmtPct(S.d0), 'D+0', 'Documentos com NF emitida na mesma data da remessa.')}
    ${kpi('p-d1', 'NF até D+1', fmtPct(S.d1), 'dias corridos', 'Documentos com NF emitida até 1 dia após a remessa.')}
    ${kpi('p-d2', 'NF até D+2', fmtPct(S.d2), 'dias corridos', 'Documentos com NF emitida até 2 dias após a remessa.')}
  </div>
  <div class="grid g2">
    <div class="card"><div class="card-head"><div><h3>Remessa → NF</h3><div class="desc">% dos documentos de cada canal</div></div>${legendOf(F, 'canal', CANAIS, colorCanal)}</div><div class="chart-box" id="p-dr"></div></div>
    <div class="card"><div class="card-head"><div><h3>Pedido → remessa</h3><div class="desc">% dos documentos de cada canal</div></div>${legendOf(F, 'canal', CANAIS, colorCanal)}</div><div class="chart-box" id="p-ds"></div></div>
  </div>
  <div class="card mt"><h3>Prazo por canal e depósito</h3><div class="desc">Dias corridos</div><div id="p-tab"></div></div>
  <div class="card mt"><h3>Quando as notas são emitidas</h3><div class="desc">Documentos por dia da semana e hora</div><div id="p-heat"></div></div>
  <div class="card mt"><h3>Maiores prazos</h3><div class="desc">Documentos com mais dias entre pedido e NF</div><div id="p-slow"></div></div>`;
  const by = (k) => canais.map((c) => ({ name: c, color: colorCanal(c), values: F.filter((r) => r.canal === c && r[k] != null).map((r) => r[k]) }));
  distChart($('#p-dr'), by('dRem'));
  distChart($('#p-ds'), by('dSep'));
  const rows = depRows(F).map((r) => ({ ...r, sepAvg: mean(F.filter((x) => x.canal === r.canal && x.dep === r.dep && x.dSep != null).map((x) => x.dSep)) }));
  table($('#p-tab'), 'prazo', [
    { key: 'canal', label: 'Canal', html: (r) => canalDot(r.canal) }, { key: 'dep', label: 'Depósito', html: (r) => `<b>${esc(r.dep)}</b>` },
    { key: 'tipo', label: 'Tipo', html: (r) => tipoDot(r.tipo) }, { key: 'docs', label: 'Docs', num: true, fmt: fmtInt },
    { key: 'sepAvg', label: 'Pedido → remessa', num: true, fmt: dias }, { key: 'remAvg', label: 'Remessa → NF', num: true, bar: true, fmt: dias },
    { key: 'remP90', label: 'P90 remessa → NF', num: true, fmt: dias, title: '90% dos documentos saem em até este prazo' },
    { key: 'pedAvg', label: 'Pedido → NF', num: true, fmt: dias }, { key: 'd0', label: 'D+0', num: true, fmt: (v) => fmtPct(v) },
    { key: 'd1', label: 'Até D+1', num: true, fmt: (v) => fmtPct(v) }, { key: 'd2', label: 'Até D+2', num: true, fmt: (v) => fmtPct(v) },
  ], rows, { sortKey: 'remAvg' });
  if (hours.length) {
    const vals = WD.map(() => hours.map(() => 0));
    F.forEach((r) => { if (r.hora != null) vals[new Date(r.emiDay).getDay()][Math.floor(r.hora / 60) - h0]++; });
    heatmap($('#p-heat'), { rows: WD, cols: hours.map((h) => `${h}h`), values: vals, tooltip: (i, j, v) => tt(`${WD[i]} · ${hours[j]}h`, [['', 'Documentos', fmtInt(v)]]) });
  }
  table($('#p-slow'), 'lentos', docCols, F.filter((r) => r.dPed != null).sort((a, b) => b.dPed - a.dPed).slice(0, 15), { sortKey: 'dPed' });
}

// ---------------------------------------------------------------- Transportadoras
function renderCarriers(box, F) {
  const rows = byKey(F, 'transp').map((r) => ({ ...r, ufs: new Set(r.rows.map((x) => x.uf)).size, canais: present(r.rows, 'canal', CANAIS).join(', '), cif: share(r.rows.filter((x) => x.inc === 'CIF').length, r.docs) }));
  const inc = byKey(F, 'inc').map((r) => ({ ...r, name: r.name || 'Não informado' }));
  box.innerHTML = `${chips(F, [`${fmtInt(rows.length)} transportadoras`])}
  <div class="grid g2">
    <div class="card"><h3>Documentos</h3><div class="desc">12 maiores</div><div class="chart-box" id="t-docs"></div></div>
    <div class="card"><h3>Valor</h3><div class="desc">12 maiores</div><div class="chart-box" id="t-val"></div></div>
  </div>
  <div class="grid g2 mt">
    <div class="card"><div class="card-head"><div><h3>Mix por canal</h3><div class="desc">Documentos das 8 maiores</div></div>${legendOf(F, 'canal', CANAIS, colorCanal)}</div><div class="chart-box" id="t-mix"></div></div>
    <div class="card"><h3>Incoterms</h3><div class="desc">Responsabilidade do frete</div><div class="chart-box" id="t-inc"></div></div>
  </div>
  <div class="card mt"><div class="card-head"><div><h3>Todas as transportadoras</h3><div class="desc">O PROPRIO fica em Transferências</div></div><div class="tools"><button class="btn" id="t-csv">Exportar CSV</button></div></div><div id="t-tab"></div></div>`;
  const pick = (v) => setFilterOnly('transp', v);
  rankBars($('#t-docs'), rows.slice(0, 12), { onClick: pick });
  rankBars($('#t-val'), [...rows].sort((a, b) => b.valor - a.valor).slice(0, 12), { value: 'valor', onClick: pick });
  const top = rows.slice(0, 8), names = present(F, 'canal', CANAIS);
  const cnt = (r, c) => r.rows.filter((x) => x.canal === c).length;
  const short = (s) => (s.length > 11 ? s.slice(0, 10) + '…' : s);
  columnChart($('#t-mix'), {
    categories: top.map((r) => r.name), stacked: true, height: 260, xLabel: (i) => short(top[i].name),
    series: names.map((c) => ({ key: c, label: c, color: colorCanal(c), values: top.map((r) => cnt(r, c)) })),
    tooltip: (i) => tt(esc(top[i].name), names.map((c) => [colorCanal(c), esc(c), fmtInt(cnt(top[i], c))])), onClick: (i) => pick(top[i].name),
  });
  rankBars($('#t-inc'), inc);
  const cols = [{ key: 'name', label: 'Transportadora', html: (r) => `<b>${esc(r.name)}</b>` }, ...metricCols, { key: 'ufs', label: 'UFs', num: true, fmt: fmtInt }, { key: 'canais', label: 'Canais' }];
  table($('#t-tab'), 'carr', cols, rows, { sortKey: 'docs' });
  $('#t-csv').onclick = () => exportCSV('zsd039_transportadoras.csv', cols, rows);
}

// ---------------------------------------------------------------- Destinos
function renderDestinos(box, F) {
  const cidades = [...groupBy(F, (r) => `${r.cidade}|${r.uf}`)].map(([k, g]) => ({ name: k.split('|')[0] || 'Não informada', uf: k.split('|')[1], ...summarize(g), share: share(g.length, F.length) }));
  const ufs = byKey(F, 'uf').map((r) => ({ ...r, regiao: r.rows[0].regiao, transp: byKey(r.rows, 'transp')[0].name }));
  box.innerHTML = `${chips(F, [`${fmtInt(ufs.filter((u) => u.name !== '–').length)} UFs`, `${fmtInt(cidades.length)} cidades`])}
  <div class="grid g2">
    <div class="card"><h3>Regiões</h3><div class="desc">Documentos por região de destino</div><div class="chart-box" id="r-reg"></div></div>
    <div class="card"><h3>UFs</h3><div class="desc">12 maiores em documentos</div><div class="chart-box" id="r-uf"></div></div>
  </div>
  <div class="card mt"><h3>Detalhe por UF</h3><div class="desc">Volume, valor, prazo e principal transportadora</div><div id="r-tab"></div></div>
  <div class="card mt"><div class="card-head"><div><h3>Cidades</h3><div class="desc">30 maiores</div></div><div class="tools"><button class="btn" id="r-csv">Exportar CSV</button></div></div><div id="r-cid"></div></div>`;
  rankBars($('#r-reg'), byKey(F, (r) => r.regiao || 'Não informada'));
  rankBars($('#r-uf'), ufs.slice(0, 12), { onClick: (v) => setFilterOnly('uf', v) });
  table($('#r-tab'), 'ufs', [{ key: 'name', label: 'UF', html: (r) => `<b>${esc(r.name)}</b>` }, { key: 'regiao', label: 'Região' }, ...metricCols, { key: 'transp', label: 'Principal transportadora' }], ufs, { sortKey: 'docs', onRow: (r) => setFilterOnly('uf', r.name) });
  const cols = [{ key: 'name', label: 'Cidade', html: (r) => `<b>${esc(r.name)}</b>` }, { key: 'uf', label: 'UF' }, ...metricCols];
  table($('#r-cid'), 'cid', cols, cidades, { sortKey: 'docs', limit: 30 });
  $('#r-csv').onclick = () => exportCSV('zsd039_cidades.csv', cols, cidades);
}

// ---------------------------------------------------------------- Transferências (O PROPRIO)
function renderTransf(box, F) {
  const S = summarize(F), fora = F.filter((r) => r.inc !== 'FOB');
  box.innerHTML = `${chips(F)}
  <div class="grid g-kpi">
    ${kpi('k-docs', 'Transferências', fmtInt(S.docs), `em ${fmtInt(S.days)} ${S.days === 1 ? 'dia' : 'dias'}`, 'Documentos com transportadora O PROPRIO.')}
    ${kpi('k-valor', 'Valor transferido', brl(S.valor), `${brl(S.ticket)} por documento`, 'Soma do valor das notas fiscais.')}
    ${kpi('k-vol', 'Volumes', fmtInt(S.vol), `${fmtNum(S.volDoc, 1)} por documento`, 'Soma dos volumes das notas.')}
    ${kpi('k-rem', 'Remessa → NF', dias(S.remAvg), `90% em até ${fmtNum(S.remP90, 0)} dias`, 'Média de dias corridos entre a data da remessa e a emissão da NF.')}
    ${kpi('k-fob', 'Incoterms FOB', fmtPct(share(S.docs - fora.length, S.docs)), fora.length ? `<span class="badge bad">${fmtInt(fora.length)} fora da regra</span>` : '<span class="badge good">todas em FOB</span>', 'Toda transferência O PROPRIO deve ser FOB.')}
  </div>
  <div class="grid g3">
    <div class="card"><div class="card-head"><div><h3>Transferências por dia</h3><div class="desc">Documentos de PA e peças</div></div>${legendOf(F, 'tipo', TIPOS, colorTipo)}</div><div class="chart-box" id="x-day"></div></div>
    <div class="card"><h3>Depósito de origem</h3><div class="desc">Documentos</div><div class="chart-box" id="x-dep"></div></div>
  </div>
  <div class="grid g2 mt">
    <div class="card"><h3>Centro de origem</h3><div class="desc">Documentos</div><div class="chart-box" id="x-cen"></div></div>
    <div class="card"><h3>Destino</h3><div class="desc">Cidade e UF</div><div class="chart-box" id="x-dest"></div></div>
  </div>
  <div class="card mt"><div class="card-head"><div><h3>Documentos</h3><div class="desc">Transferências do recorte</div></div><div class="tools"><button class="btn" id="x-csv">Exportar CSV</button></div></div><div id="x-tab"></div></div>`;
  dailyChart($('#x-day'), F, 'tipo', TIPOS, colorTipo);
  rankBars($('#x-dep'), byKey(F, 'dep'), { onClick: (v) => setFilterOnly('dep', v) });
  rankBars($('#x-cen'), byKey(F, 'centro'));
  rankBars($('#x-dest'), byKey(F, (r) => `${r.cidade || 'Não informada'} / ${r.uf}`).slice(0, 10));
  const cols = docCols.filter((c) => c.key !== 'transp');
  table($('#x-tab'), 'transf', cols, F, { sortKey: 'emiAt', limit: 200 });
  $('#x-csv').onclick = () => exportCSV('zsd039_transferencias.csv', cols, F);
}

// ---------------------------------------------------------------- Documentos
const docCols = [
  { key: 'nf', label: 'NF', html: (r) => `<b>${esc(r.nf)}</b>` },
  { key: 'emiAt', label: 'Emissão', fmt: (v) => dt(v), csv: (r) => dt(r.emiAt) },
  { key: 'pedido', label: 'Pedido' },
  { key: 'canal', label: 'Canal', html: (r) => canalDot(r.canal) },
  { key: 'dep', label: 'Depósito' },
  { key: 'tipo', label: 'Tipo', html: (r) => tipoDot(r.tipo) },
  { key: 'centro', label: 'Centro' },
  { key: 'transp', label: 'Transportadora' },
  { key: 'inc', label: 'Incoterms' },
  { key: 'cidade', label: 'Destino', fmt: (v, r) => `${esc(v || '–')} / ${esc(r.uf)}`, csv: (r) => `${r.cidade} / ${r.uf}` },
  { key: 'vol', label: 'Vol.', num: true, fmt: fmtInt },
  { key: 'valor', label: 'Valor', num: true, fmt: (v) => brl(v, false) },
  { key: 'dRem', label: 'Remessa → NF', num: true, fmt: (v) => (v == null ? '–' : `${v} d`) },
  { key: 'dPed', label: 'Pedido → NF', num: true, fmt: (v) => (v == null ? '–' : `${v} d`) },
];
function renderDocs(box, F) {
  box.innerHTML = `${chips(F)}<div class="card"><div class="card-head"><div><h3>Documentos</h3><div class="desc" id="l-n"></div></div><div class="tools"><input class="search" id="l-q" type="search" placeholder="NF, pedido, cidade, transportadora…" aria-label="Buscar documento" value="${esc(state.docSearch)}"><button class="btn" id="l-csv">Exportar CSV</button></div></div><div id="l-tab"></div></div>`;
  let rows = F;
  const draw = () => {
    const q = state.docSearch.trim().toLowerCase();
    rows = q ? F.filter((r) => [r.nf, r.pedido, r.doc, r.cidade, r.transp, r.dep, r.centro, r.uf].some((v) => String(v ?? '').toLowerCase().includes(q))) : F;
    $('#l-n').textContent = `${fmtInt(rows.length)} documentos · ${brl(sum(rows.map((r) => r.valor)))}`;
    table($('#l-tab'), 'docs', docCols, rows, { sortKey: 'emiAt', limit: 200 });
  };
  let t;
  $('#l-q').addEventListener('input', (e) => { state.docSearch = e.target.value; clearTimeout(t); t = setTimeout(draw, 200); });
  $('#l-csv').onclick = () => exportCSV('zsd039_documentos.csv', docCols, rows);
  draw();
}

// ---------------------------------------------------------------- Base & Metodologia
function renderData(box) {
  const s = state.source, st = s.stats, T = state.all.filter((r) => r.transf).length;
  const deps = (t) => Object.keys(TIPO_DEP).filter((d) => TIPO_DEP[d] === t).join(', ');
  const nc = [...new Set(state.all.filter((r) => !TIPOS.includes(r.tipo)).map((r) => r.dep || 'vazio'))];
  const row = (l, v, b) => `<tr><td>${b ? `<b>${l}</b>` : l}</td><td class="num">${b ? `<b>${v}</b>` : v}</td></tr>`;
  box.innerHTML = `<div class="grid g2">
    <div class="card"><h3>Tratamento da base</h3><div class="desc">${esc(s.file || 'Base')}</div>
      ${st ? `<div class="table-wrap"><table class="data"><tbody>
        ${row('Linhas da extração', fmtInt(st.total))}${row('Depósito DEVT', '− ' + fmtInt(st.devt))}${row('Depósito B145', '− ' + fmtInt(st.b145))}${row('Cliente B125 (Springer Carrier LTDA)', '− ' + fmtInt(st.b125))}${row('Repetidas entre arquivos', '− ' + fmtInt(st.dup))}
        ${row('Documentos analisados', fmtInt(state.all.length), true)}${row('Transferências (O PROPRIO)', fmtInt(T))}${row('Expedição por canal', fmtInt(state.all.length - T), true)}
      </tbody></table></div>` : ''}</div>
    <div class="card"><h3>Atualizar a base</h3><div class="desc">Extração da ZSD039 em Excel</div>
      <div class="drop" id="drop2">${ICON_SHEET}<p><b>Arraste o .xlsx da ZSD039</b></p><p class="note">Aceita mais de um arquivo; os períodos são somados sem repetir documentos.</p></div></div>
  </div>
  <div class="card mt"><div class="card-head"><div><h3>Publicação para o time</h3><div class="desc">O painel abre sempre na última base publicada</div></div>
    ${getToken() || s.unpublished ? '<div class="tools"><button class="btn primary" id="dPub">Publicar base atual</button></div>' : ''}</div>
    <dl class="def">
      <dt>Situação</dt><dd>${s.unpublished ? '<b>Só neste navegador</b>' : s.publishedAt ? `Publicada em ${dt(s.publishedAt)}` : 'Base local'}</dd>
      <dt>Extraída do SAP</dt><dd>${dt(s.extractedAt)} (${ago(s.extractedAt)})</dd>
      <dt>Selo de atualização</dt><dd>Verde até ${FRESH.greenH} h, amarelo até ${FRESH.yellowH} h, vermelho depois disso.</dd>
    </dl></div>
  <div class="card mt"><h3>Definições</h3><div class="desc">Regras aplicadas em todo o painel</div>
    <dl class="def">
      <dt>Documento</dt><dd>Cada linha da ZSD039: uma nota fiscal emitida. A transação traz só o que já foi faturado; pedidos pendentes não aparecem aqui.</dd>
      <dt>Canais</dt><dd>E-commerce = 24 · Lojas = 32 e 40 · Garantia = 19. O canal 22 segue o centro: B123, B124 e B125 em E-commerce; B158 e B159 em Lojas; B179 e B180 em Garantia.</dd>
      <dt>Depósito B416</dt><dd>Blue Service: sempre Garantia, qualquer que seja o canal no SAP.</dd>
      <dt>Depósito B137</dt><dd>Sem canal fixo: acompanha o canal do documento.</dd>
      <dt>Depósito B149</dt><dd>Esperado em E-commerce. Fora dele, o documento fica no canal do SAP e entra em "A validar com o comercial".</dd>
      <dt>Nacional × importado</dt><dd>Só em Lojas, pelo centro emissor: B158 nacional; B159 e B125 importado.</dd>
      <dt>Comitê</dt><dd>Mesmas exclusões do painel. A apresentação do comitê inclui o cliente B125 e as notas do O PROPRIO, por isso pode mostrar alguns documentos a mais.</dd>
      <dt>Produto acabado (PA)</dt><dd>${deps('PA')}</dd>
      <dt>Peças</dt><dd>${deps('Peças')}</dd>
      ${nc.length ? `<dt>Não classificados</dt><dd>${esc(nc.join(', '))}</dd>` : ''}
      <dt>Excluídos</dt><dd>Depósitos ${[...EXCLUDED_DEPS].join(' e ')} e cliente ${EXCLUDED_CLIENT}.</dd>
      <dt>Transferências</dt><dd>Transportadora ${O_PROPRIO}. Aparecem só na visão Transferências e não entram nos demais números.</dd>
      <dt>Pedido → remessa</dt><dd>Dias corridos da criação do pedido à data da remessa.</dd>
      <dt>Remessa → NF</dt><dd>Dias corridos da data da remessa à emissão da NF.</dd>
      <dt>Sem data de pedido</dt><dd>Documentos sem data de criação do pedido no SAP ficam fora de Pedido → remessa e Pedido → NF.</dd>
      <dt>P90</dt><dd>90% dos documentos ficam nesse prazo ou abaixo dele.</dd>
      <dt>Privacidade</dt><dd>Nome e código do cliente são descartados na leitura do arquivo.</dd>
    </dl></div>`;
  box.insertAdjacentHTML('beforeend', validarCard(state.all));
  validarTable(state.all, box);
  bindDrop($('#drop2'));
  if ($('#dPub')) $('#dPub').onclick = () => openPublish(false);
}

// ---------------------------------------------------------------- eventos
function bindDrop(zone) {
  zone.addEventListener('click', () => $('#fileInput').click());
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('over'));
  zone.addEventListener('drop', (e) => { e.preventDefault(); zone.classList.remove('over'); if (e.dataTransfer.files.length) handleFiles(e.dataTransfer.files); });
}

$('#nav').addEventListener('click', (e) => {
  const b = e.target.closest('button');
  if (!b) return;
  state.view = b.dataset.view;
  location.hash = state.view;
  document.documentElement.classList.remove('nav-open');
  render();
  window.scrollTo({ top: 0 });
});
$('#fPreset').addEventListener('change', (e) => { state.preset = e.target.value; applyPreset(state.preset); buildFilters(); saveFilters(); render(); });
['fFrom', 'fTo'].forEach((id) => $('#' + id).addEventListener('change', () => {
  if (!$('#fFrom').value || !$('#fTo').value) return;
  state.preset = 'custom';
  state.from = fromIso($('#fFrom').value);
  state.to = fromIso($('#fTo').value);
  if (state.to < state.from) [state.from, state.to] = [state.to, state.from];
  buildFilters(); saveFilters(); render();
}));
$('#fReset').addEventListener('click', () => {
  state.sel = { canal: null, tipo: null, dep: null, transp: null, uf: null };
  state.preset = 'all'; applyPreset('all');
  buildFilters(); saveFilters(); render();
});
// menu: desktop recolhe para trilho de ícones; em telas pequenas vira gaveta
const mobileNav = () => matchMedia('(max-width: 900px)').matches;
const root = document.documentElement;
function syncMenuAria() { $('#btnMenu').setAttribute('aria-expanded', String(mobileNav() ? root.classList.contains('nav-open') : !root.classList.contains('side-collapsed'))); }
$('#btnMenu').addEventListener('click', () => {
  if (mobileNav()) root.classList.toggle('nav-open');
  else { root.classList.toggle('side-collapsed'); localStorage.setItem('cx-collapsed', root.classList.contains('side-collapsed') ? '1' : '0'); setTimeout(render, 240); }
  syncMenuAria();
});
$('#scrim').addEventListener('click', () => { root.classList.remove('nav-open'); syncMenuAria(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && root.classList.contains('nav-open')) { root.classList.remove('nav-open'); syncMenuAria(); } });
syncMenuAria();
$('#btnUpload').addEventListener('click', () => $('#fileInput').click());
$('#pubGo').addEventListener('click', doPublish);
$('#pubLater').addEventListener('click', () => $('#pubDialog').close());
$('#pubForget').addEventListener('click', () => { clearToken(); $('#pubTokenBox').hidden = false; $('#pubTokenOk').hidden = true; toast('Token removido deste computador.'); });
$('#fileInput').addEventListener('change', (e) => { handleFiles(e.target.files); e.target.value = ''; });
$('#btnTheme').addEventListener('click', () => {
  const cur = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
  document.documentElement.dataset.theme = cur;
  localStorage.setItem('cx-theme', cur);
  render();
});
let rt;
window.addEventListener('resize', () => { clearTimeout(rt); rt = setTimeout(render, 150); });
bindDrop($('#drop'));

const h = location.hash.slice(1);
if (VIEWS[h]) state.view = h;
window.addEventListener('hashchange', () => { const v = location.hash.slice(1); if (VIEWS[v] && v !== state.view) { state.view = v; render(); } });
$('#btnLogout').addEventListener('click', logout);
requireLogin((sess) => {
  const name = displayName(sess.email);
  const ini = name.split(' ').map((p) => p[0]).slice(0, 2).join('');
  $('#sideUser').innerHTML = `<span class="avatar" title="${esc(sess.email)}">${esc(ini)}</span><span class="who"><b>${esc(name)}</b><span>${esc(sess.email)}</span></span>`;
  if (!localStorage.getItem('cx-pub-name')) localStorage.setItem('cx-pub-name', name);
  loadInitial();
});
