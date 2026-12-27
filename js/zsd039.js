// ZSD039 (SAP) – leitura, regras de tratamento e classificação.
// Só saem daqui as colunas de COLS: nome e código de cliente não entram na base do painel
// (de cliente fica apenas o código quando o destino é uma filial própria, ex.: B148).

export const DAY = 86400000;
export const COLS = ['doc', 'nf', 'pedido', 'centro', 'dep', 'canalCod', 'emi', 'hora', 'remessa', 'criacao', 'valor', 'vol', 'transp', 'inc', 'uf', 'cidade', 'filial'];

const HEAD = {
  doc: 'Doc. Exped.', nf: 'Nota Fiscal', pedido: 'Doc. vendas', centro: 'Centro', dep: 'Depós.', canalCod: 'Canal',
  emi: 'DT Emissão', hora: 'Hora de emissão NF-e', remessa: 'DT Doc. Exped.', criacao: 'Data criação', valor: 'Valor',
  vol: 'Qtd. Volumes', transp: 'Nome do Agente de Frete', inc: 'Tipo Incoterms NF-e', uf: 'UF Destino', cidade: 'Cidade Destino', cliente: 'Cliente',
};
const OPTIONAL = new Set(['nf', 'pedido', 'hora', 'criacao', 'vol', 'cidade', 'inc']);

// ---- regras de negócio
export const EXCLUDED_DEPS = ['DEVT', 'B145'];
export const EXCLUDED_CLIENT = 'B125'; // Springer Carrier LTDA
export const CANAIS = ['E-commerce', 'Lojas', 'Garantia'];
export const CANAL_COD = { 24: 'E-commerce', 40: 'Lojas', 32: 'Lojas', 19: 'Garantia' };
/** Canal 22 não tem canal próprio: acompanha o centro (mesma regra do Cockpit Logístico). */
const CANAL_22 = { B123: 'E-commerce', B124: 'E-commerce', B125: 'E-commerce', B158: 'Lojas', B159: 'Lojas', B179: 'Garantia', B180: 'Garantia' };
export const TIPOS = ['PA', 'Peças'];
export const TIPO_DEP = { B110: 'PA', B114: 'PA', B413: 'PA', B149: 'PA', B137: 'PA', B130: 'Peças', B412: 'Peças', B416: 'Peças' };
export const O_PROPRIO = 'O PROPRIO';
export const SEM_TRANSP = 'Não informada';

/** Depósito que define o canal, seja qual for o código do SAP: B416 = Blue Service. */
export const CANAL_DEP = { B416: 'Garantia' };
/** Depósito com canal esperado: fora dele o documento fica no canal do SAP e é sinalizado para validação. */
export const CANAL_ESPERADO = { B149: 'E-commerce' };
/** Origem do produto em Lojas, pelo centro emissor (conferida com o comitê de dez/2026). */
export const ORIGENS = ['Nacional', 'Importado'];
const ORIGEM_LOJAS = { B158: 'Nacional', B159: 'Importado', B125: 'Importado' };

export const canalOf = (cod, centro, dep) => CANAL_DEP[dep] || CANAL_COD[cod] || (cod === '22' ? CANAL_22[centro] : null) || 'Outros';
export const validarOf = (dep, canal) => (CANAL_ESPERADO[dep] && CANAL_ESPERADO[dep] !== canal ? `${dep} fora de ${CANAL_ESPERADO[dep]}` : null);
export const origemOf = (canal, centro) => (canal === 'Lojas' && ORIGEM_LOJAS[centro]) || null;
export const tipoOf = (dep) => TIPO_DEP[dep] || 'Não classificado';

const norm = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();

const CARRIERS = [
  [/^O PROPRIO/, O_PROPRIO], [/^RODONAVES/, 'Rodonaves'], [/^BRASPRESS/, 'Braspress'], [/^VENKON/, 'Venkon'], [/^RODOBRAS/, 'Rodobras'],
  [/^FAVORITA/, 'Favorita'], [/^BRASIL WEB/, 'Brasil Web'], [/^MODULAR/, 'Modular'], [/^CAXIAS/, 'Caxias'], [/^ANEG/, 'Aneg'],
];
export function carrierOf(name) {
  const n = norm(name);
  if (!n) return SEM_TRANSP;
  const k = CARRIERS.find(([re]) => re.test(n));
  if (k) return k[1];
  const short = n.replace(/\b(TRANSPORTES?|TRANSPORTADORA|TRANSP|RODOVIARIOS?|LTDA|LT|E ENCOMENDAS|E LOGISTICA|S\/?A|ME|EPP)\b\.?/g, '').replace(/\s+/g, ' ').trim() || n;
  return title(short);
}
const SMALL = new Set(['DE', 'DA', 'DO', 'DAS', 'DOS', 'E']);
export const title = (s) => norm(s).split(' ').map((w, i) => (i && SMALL.has(w) ? w.toLowerCase() : w.charAt(0) + w.slice(1).toLowerCase())).join(' ');

/** Número do SAP: "1199.00" (xlsx) ou "1.199,00" (texto pt-BR). */
export function num(v) {
  let s = String(v ?? '').trim();
  if (!s) return 0;
  const neg = /-$/.test(s);
  s = s.replace(/-$/, '');
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
  const n = Number(s);
  return Number.isFinite(n) ? (neg ? -n : n) : 0;
}
/** Dia em serial do Excel (inteiro) a partir de serial, dd.mm.aaaa ou dd/mm/aaaa. null se vazio. */
export function daySerial(v) {
  const s = String(v ?? '').trim();
  if (!s || /^0+$/.test(s) || /^00[./]00/.test(s)) return null;
  const m = /^(\d{2})[./](\d{2})[./](\d{4})/.exec(s);
  if (m) return Math.round(Date.UTC(+m[3], +m[2] - 1, +m[1]) / DAY) + 25569;
  const n = Number(s);
  return Number.isFinite(n) && n > 20000 ? Math.floor(n) : null;
}
/** Minutos do dia a partir de fração do Excel ou hh:mm[:ss]. */
export function minutes(v) {
  const s = String(v ?? '').trim();
  if (!s) return null;
  const m = /^(\d{1,2}):(\d{2})/.exec(s);
  if (m) return +m[1] * 60 + +m[2];
  const n = Number(s);
  return Number.isFinite(n) ? Math.min(1439, Math.floor((n - Math.floor(n)) * 1440 + 1e-6)) : null;
}
/** Serial do Excel -> meia-noite local (ms). */
export function serialToMs(n) {
  if (n == null) return null;
  const d = new Date((n - 25569) * DAY);
  return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()).getTime();
}

function headIndex(row) {
  const h = (row || []).map(norm);
  const ix = {};
  for (const [k, label] of Object.entries(HEAD)) ix[k] = h.indexOf(norm(label));
  return ix;
}
export const isZsd039 = (row) => { const ix = headIndex(row); return ['doc', 'dep', 'canalCod', 'cliente', 'emi'].every((k) => ix[k] >= 0); };

/**
 * Aplica o tratamento: tira a linha de total, os depósitos DEVT e B145 e o cliente B125.
 * Cada linha retirada conta em uma única regra, nessa ordem.
 */
export function treat(matrix) {
  const ix = headIndex(matrix[0]);
  const missing = Object.keys(HEAD).filter((k) => ix[k] < 0 && !OPTIONAL.has(k)).map((k) => HEAD[k]);
  if (missing.length) throw new Error('faltam colunas na ZSD039: ' + missing.join(', ') + '.');
  const stats = { total: 0, devt: 0, b145: 0, b125: 0, dup: 0, kept: 0 };
  const seen = new Set();
  const rows = [];
  for (let i = 1; i < matrix.length; i++) {
    const r = matrix[i];
    const g = (k) => (ix[k] < 0 ? '' : String(r[ix[k]] ?? '').trim());
    const doc = g('doc');
    if (!doc) continue; // linha de total do ALV
    stats.total++;
    const dep = g('dep').toUpperCase(), cli = g('cliente').toUpperCase();
    if (dep === 'DEVT') { stats.devt++; continue; }
    if (dep === 'B145') { stats.b145++; continue; }
    if (cli === EXCLUDED_CLIENT) { stats.b125++; continue; }
    if (seen.has(doc)) { stats.dup++; continue; }
    seen.add(doc);
    rows.push([doc, g('nf'), g('pedido'), g('centro').toUpperCase(), dep, g('canalCod'), daySerial(g('emi')), minutes(g('hora')), daySerial(g('remessa')), daySerial(g('criacao')),
      Math.round(num(g('valor')) * 100) / 100, num(g('vol')), carrierOf(g('transp')), g('inc').toUpperCase(), g('uf').toUpperCase(), title(g('cidade')), /^B\d{3}$/.test(cli) ? cli : '']);
  }
  stats.kept = rows.length;
  return { matrix: [COLS, ...rows], stats };
}

/** Junta extrações de períodos diferentes; o mesmo documento conta uma vez (vale a última). */
export function mergeTreated(list) {
  if (list.length === 1) return list[0];
  const byDoc = new Map();
  const stats = { total: 0, devt: 0, b145: 0, b125: 0, dup: 0, kept: 0 };
  let n = 0;
  for (const t of list) {
    for (const k of Object.keys(stats)) stats[k] += t.stats[k];
    for (const r of t.matrix.slice(1)) { n++; byDoc.set(r[0], r); }
  }
  stats.kept = byDoc.size;
  stats.dup += n - byDoc.size;
  return { matrix: [COLS, ...byDoc.values()], stats };
}

const REG = { N: ['AC', 'AM', 'AP', 'PA', 'RO', 'RR', 'TO'], NE: ['AL', 'BA', 'CE', 'MA', 'PB', 'PE', 'PI', 'RN', 'SE'], CO: ['DF', 'GO', 'MS', 'MT'], SE: ['ES', 'MG', 'RJ', 'SP'], S: ['PR', 'RS', 'SC'] };
export const REGIAO = { N: 'Norte', NE: 'Nordeste', CO: 'Centro-Oeste', SE: 'Sudeste', S: 'Sul' };
const UF_REG = Object.fromEntries(Object.entries(REG).flatMap(([k, ufs]) => ufs.map((u) => [u, REGIAO[k]])));

/** Matriz tratada -> registros do painel. */
export function toRecords(matrix) {
  const c = Object.fromEntries(matrix[0].map((k, i) => [k, i]));
  return matrix.slice(1).map((r) => {
    const o = {};
    for (const k of COLS) o[k] = r[c[k]] ?? null;
    const { emi, hora, remessa, criacao } = o;
    o.emiDay = serialToMs(emi);
    o.emiAt = o.emiDay == null ? null : o.emiDay + (hora ?? 0) * 60000;
    o.remDay = serialToMs(remessa);
    o.criDay = serialToMs(criacao);
    o.dRem = emi != null && remessa != null && emi >= remessa ? emi - remessa : null;
    o.dPed = emi != null && criacao != null && emi >= criacao ? emi - criacao : null;
    o.dSep = remessa != null && criacao != null && remessa >= criacao ? remessa - criacao : null;
    o.canal = canalOf(o.canalCod, o.centro, o.dep);
    o.validar = validarOf(o.dep, o.canal);
    o.origem = origemOf(o.canal, o.centro);
    o.tipo = tipoOf(o.dep);
    o.uf = o.uf || '–';
    o.regiao = UF_REG[o.uf] || '–';
    o.transf = o.transp === O_PROPRIO;
    return o;
  });
}
