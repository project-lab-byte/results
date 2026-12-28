// Carimba a versão do código em index.html, para o navegador nunca misturar arquivos antigos e novos.
// Uso: npm run version:stamp (antes de cada commit que mexa em js/ ou css/)
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const root = new URL('../', import.meta.url);
const read = (p) => readFileSync(new URL(p, root), 'utf8').replace(/\r\n/g, '\n');
export const modules = () => readdirSync(new URL('js/', root)).filter((f) => f.endsWith('.js')).sort();
const strip = (html) => html.replace(/\?v=[0-9a-f]+/g, '').replace(/(name="cx-version" content=")[^"]*/, '$1');

export function codeVersion() {
  const h = createHash('sha256').update(strip(read('index.html'))).update(read('css/styles.css'));
  modules().forEach((f) => h.update(f).update(read('js/' + f)));
  return h.digest('hex').slice(0, 8);
}
export const stamped = (v) => strip(read('index.html'))
  .replace(/(name="cx-version" content=")/, `$1${v}`)
  .replace('href="css/styles.css"', `href="css/styles.css?v=${v}"`)
  .replace(/"(\.\/js\/[\w-]+\.js)": "\1"/g, `"$1": "$1?v=${v}"`)
  .replace('src="js/app.js"', `src="js/app.js?v=${v}"`);

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const v = codeVersion();
  writeFileSync(new URL('index.html', root), stamped(v));
  console.log('Versão do painel:', v);
}
