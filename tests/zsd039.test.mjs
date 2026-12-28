import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { canalOf, origemOf, tipoOf, treat, isZsd039, toRecords, COLS } from '../js/zsd039.js';
import { dist, summarize } from '../js/metrics.js';

test('canais: 24 e-commerce, 32 e 40 lojas, 19 garantia; 22 segue o centro', () => {
  assert.equal(canalOf('24', 'B123'), 'E-commerce');
  assert.equal(canalOf('32', 'B158'), 'Lojas');
  assert.equal(canalOf('40', 'B158'), 'Lojas');
  assert.equal(canalOf('19', 'B179'), 'Garantia');
  assert.equal(canalOf('22', 'B123'), 'E-commerce');
  assert.equal(canalOf('22', 'B158'), 'Lojas');
});

test('depósitos separados entre PA e peças', () => {
  for (const d of ['B110', 'B114', 'B413', 'B149', 'B137']) assert.equal(tipoOf(d), 'PA');
  for (const d of ['B130', 'B412', 'B416']) assert.equal(tipoOf(d), 'Peças');
});

test('arquivo que não é ZSD039 é recusado', () => {
  assert.equal(isZsd039(['Pedido', 'Status']), false);
  assert.throws(() => treat([['Pedido', 'Status'], ['1', 'x']]));
});

test('base publicada: colunas conhecidas, sem cliente, DEVT nem B145', () => {
  const { matrix, meta } = JSON.parse(readFileSync(new URL('../data/publicado/zsd039.json', import.meta.url)));
  assert.deepEqual(matrix[0], COLS);
  assert.equal(matrix.length - 1, meta.stats.kept);
  assert.equal(meta.stats.total - meta.stats.devt - meta.stats.b145 - meta.stats.b125 - meta.stats.dup, meta.stats.kept);
  const R = toRecords(matrix);
  assert.ok(R.every((r) => !['DEVT', 'B145'].includes(r.dep)));
  assert.ok(R.some((r) => r.transf));
});

test('distribuição de prazo acumula o último grupo', () => {
  assert.deepEqual(dist([0, 1, 1, 9], 3), [1, 2, 0, 1]);
  assert.equal(summarize([]).docs, 0);
});

test('B416 é sempre Garantia; B137 acompanha o canal', () => {
  for (const cod of ['40', '32', '24', '22', '19']) assert.equal(canalOf(cod, 'B159', 'B416'), 'Garantia');
  assert.equal(canalOf('40', 'B158', 'B137'), 'Lojas');
  assert.equal(canalOf('22', 'B124', 'B137'), 'E-commerce');
  assert.equal(canalOf('19', 'B179', 'B137'), 'Garantia');
});

test('B149 é sempre E-commerce', () => {
  for (const cod of ['40', '32', '24', '22', '19']) assert.equal(canalOf(cod, 'B158', 'B149'), 'E-commerce');
});

test('centros B179 e B180 são sempre Garantia', () => {
  for (const centro of ['B179', 'B180']) for (const cod of ['40', '32', '24', '22', '19']) assert.equal(canalOf(cod, centro, 'B413'), 'Garantia');
  assert.equal(canalOf('40', 'B158', 'B413'), 'Lojas');
});

test('origem nacional ou importado só em Lojas', () => {
  assert.equal(origemOf('Lojas', 'B158'), 'Nacional');
  assert.equal(origemOf('Lojas', 'B159'), 'Importado');
  assert.equal(origemOf('Lojas', 'B125'), 'Importado');
  assert.equal(origemOf('E-commerce', 'B125'), null);
});
