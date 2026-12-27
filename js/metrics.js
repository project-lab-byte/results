import { DAY } from './zsd039.js';

export const dayStart = (t) => { const d = new Date(t); return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); };
export const addDays = (t, n) => { const d = new Date(t); return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n).getTime(); };
export const sum = (a) => a.reduce((x, y) => x + y, 0);
export const mean = (a) => (a.length ? sum(a) / a.length : null);
export function quantile(a, q) {
  if (!a.length) return null;
  const s = [...a].sort((x, y) => x - y), p = (s.length - 1) * q, i = Math.floor(p);
  return s[i] + (s[Math.min(i + 1, s.length - 1)] - s[i]) * (p - i);
}
export function groupBy(rows, key) {
  const f = typeof key === 'function' ? key : (r) => r[key];
  const m = new Map();
  for (const r of rows) { const k = f(r); m.has(k) ? m.get(k).push(r) : m.set(k, [r]); }
  return m;
}

/** Indicadores de um conjunto de documentos de expedição. Prazos em dias corridos até a emissão da NF. */
export function summarize(rows) {
  const dRem = [], dPed = [], days = new Set();
  let valor = 0, vol = 0;
  for (const r of rows) {
    valor += r.valor; vol += r.vol;
    if (r.dRem != null) dRem.push(r.dRem);
    if (r.dPed != null) dPed.push(r.dPed);
    if (r.emiDay != null) days.add(r.emiDay);
  }
  const n = rows.length;
  const upTo = (a, d) => (a.length ? a.filter((v) => v <= d).length / a.length : null);
  return {
    docs: n, valor, vol, days: days.size,
    ticket: n ? valor / n : null, volDoc: n ? vol / n : null, docsDay: days.size ? n / days.size : null,
    dRem, dPed, remAvg: mean(dRem), remP90: quantile(dRem, 0.9), pedAvg: mean(dPed), pedMed: quantile(dPed, 0.5), pedP90: quantile(dPed, 0.9),
    d0: upTo(dRem, 0), d1: upTo(dRem, 1), d2: upTo(dRem, 2),
  };
}

/** Distribuição em D+0 … D+cap (o último acumula o restante). */
export function dist(values, cap = 6) {
  const out = Array(cap + 1).fill(0);
  values.forEach((v) => out[Math.min(cap, v)]++);
  return out;
}

export function daysBetween(a, b) { const out = []; for (let d = a; d <= b; d = addDays(d, 1)) out.push(d); return out; }
export { DAY };
