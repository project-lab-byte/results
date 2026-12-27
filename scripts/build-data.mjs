// Gera data/publicado/zsd039.json (base tratada) a partir das extrações ZSD039 em data/raw ou na raiz.
// Uso: npm run build:data  [-- arquivo1.xlsx arquivo2.xlsx]
import { readFileSync, readdirSync, existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { join, basename } from 'node:path';
import { readXlsx } from '../js/xlsx.js';
import { isZsd039, treat, mergeTreated } from '../js/zsd039.js';
import { extractionTime, PUB_PATH } from '../js/publish.js';

let files = process.argv.slice(2);
if (!files.length) {
  files = ['data/raw', '.'].filter(existsSync).flatMap((d) => readdirSync(d).filter((f) => /\.xlsx$/i.test(f) && !f.startsWith('~$')).map((f) => join(d, f)));
}
const done = [], used = [];
for (const f of files) {
  const b = readFileSync(f);
  const m = await readXlsx(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength));
  if (!isZsd039(m[0])) { console.log('ignorado (não é ZSD039):', f); continue; }
  done.push(treat(m)); used.push(f);
}
if (!done.length) { console.error('Nenhuma extração ZSD039 encontrada.'); process.exit(1); }
const { matrix, stats } = mergeTreated(done);
const names = used.map((f) => basename(f));
const now = Date.now();
const meta = { file: names.join(' + '), stats, extractedAt: Math.max(...names.map((n) => extractionTime(n, 0))) || now, publishedAt: now };
mkdirSync('data/publicado', { recursive: true });
writeFileSync(PUB_PATH, JSON.stringify({ meta, matrix }));
console.log(PUB_PATH, stats);
