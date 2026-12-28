import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { codeVersion, modules, stamped } from '../scripts/version.mjs';

const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8').replace(/\r\n/g, '\n');

test('index.html está com a versão atual do código (rode npm run version:stamp)', () => {
  assert.equal(html, stamped(codeVersion()));
});
test('todos os módulos importados estão no importmap com versão', () => {
  const v = codeVersion();
  const map = JSON.parse(html.match(/<script type="importmap">([\s\S]*?)<\/script>/)[1]).imports;
  modules().filter((f) => f !== 'app.js').forEach((f) => assert.equal(map['./js/' + f], `./js/${f}?v=${v}`));
});
