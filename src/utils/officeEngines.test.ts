import test from 'node:test';
import assert from 'node:assert/strict';
import { evaluateCellValue, expandRange, gridToCsv } from './formulaEngine';
import { computeLineDiff, summarizeDiff } from './versionDiff';
import { buildDocxBlob } from './docxExporter';
import { extractDocxText } from '../services/googleDrive';

test('formulaEngine evaluates SUM, AVERAGE, MIN, MAX, COUNT, IF, arithmetic, and detects cycles', () => {
  const grid = {
    A1: 'Модуль',
    B1: 'Дни',
    A2: 'Word',
    B2: '6',
    A3: 'Excel',
    B3: '8',
    A4: 'Slides',
    B4: '4',
    B5: '=SUM(B2:B4)',
    B6: '=AVERAGE(B2:B4)',
    B7: '=MIN(B2:B4)',
    B8: '=MAX(B2:B4)',
    B9: '=COUNT(B2:B4)',
    B10: '=B5*2+1',
    B11: '=IF(B5>15, "Сложный", "Быстрый")',
    C1: '=C2+1',
    C2: '=C1+1',
  };

  assert.equal(evaluateCellValue('B5', grid), '18');
  assert.equal(evaluateCellValue('B6', grid), '6');
  assert.equal(evaluateCellValue('B7', grid), '4');
  assert.equal(evaluateCellValue('B8', grid), '8');
  assert.equal(evaluateCellValue('B9', grid), '3');
  assert.equal(evaluateCellValue('B10', grid), '37');
  assert.equal(evaluateCellValue('B11', grid), 'Сложный');
  assert.equal(evaluateCellValue('C1', grid), '#CYCLE!');
  assert.deepEqual(expandRange('A1', 'B2'), ['A1', 'B1', 'A2', 'B2']);

  const csv = gridToCsv(grid, 5, 2);
  assert.ok(csv.includes('Модуль,Дни'));
  assert.ok(csv.includes(',18'));
});

test('versionDiff accurately tracks added, removed, and unchanged lines', () => {
  const diff = computeLineDiff('Строка 1\nСтарая строка\nСтрока 3', 'Строка 1\nНовая строка\nСтрока 3\nСтрока 4');
  const stats = summarizeDiff(diff);
  assert.equal(stats.unchanged, 2);
  assert.equal(stats.removed, 1);
  assert.equal(stats.added, 2);
});

test('buildDocxBlob creates a valid OpenXML archive readable back by extractDocxText', async () => {
  const blob = await buildDocxBlob('ТЗ OmniOffice', '1. Введение\nГибридный MS Office для Омникора.');
  const buffer = await blob.arrayBuffer();
  const extracted = await extractDocxText(buffer);
  assert.ok(extracted.includes('ТЗ OmniOffice'));
  assert.ok(extracted.includes('Гибридный MS Office для Омникора.'));
});
