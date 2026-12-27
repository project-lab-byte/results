import { test } from 'node:test';
import assert from 'node:assert/strict';
import { extractionTime, freshness, ago } from '../js/publish.js';

test('horário de extração vem do carimbo no nome do arquivo', () => {
  assert.equal(extractionTime('EXPORT_20261227_194438.xlsx', 5), new Date(2026, 11, 27, 19, 44, 38).getTime());
  assert.equal(extractionTime('ZSD039.xlsx', 5), 5);
});

test('selo: verde até 2 h, amarelo até 4 h, vermelho acima', () => {
  const now = 1_800_000_000_000, h = 3600000;
  assert.equal(freshness(now - 1.5 * h, now), 'good');
  assert.equal(freshness(now - 3 * h, now), 'warn');
  assert.equal(freshness(now - 5 * h, now), 'bad');
  assert.equal(ago(now - 90 * 60000, now), 'há 1 h 30 min');
});
