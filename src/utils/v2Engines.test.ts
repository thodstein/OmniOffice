import test from 'node:test';
import assert from 'node:assert/strict';
import * as Y from 'yjs';
import {
  computeSha256Hex,
  parseSha256Sums,
  verifyBufferSha256,
} from '../services/autoUpdateService';
import {
  buildPivotTable,
  filterVirtualLedgerRows,
  generateVirtualLedgerRows,
  pivotResultToCellGrid,
} from './excelPivotDonor';
import { classifyMerchantCategory, parseReceiptOrStatementToRows } from './receiptParser';
import {
  applyTypographyFixes,
  buildFootnotesHtmlBlock,
  checkRussianEnglishTypography,
  createTrackRevision,
  renumberFootnotes,
  resolveTrackRevision,
} from './wordProEngine';
import {
  decryptVaultPayload,
  encryptVaultPayload,
  parseVaultEnvelope,
  serializeVaultEnvelope,
} from './vaultCrypto';
import { createGlobalSearchIndex, rankEmbeddingChunks } from './globalSearchEngine';
import { convertSingleDocument, runBatchConversionZip } from './batchConverter';

test('autoUpdateService: parses SHA256SUMS.txt and verifies SHA-256 buffer', async () => {
  const bytes = new TextEncoder().encode('OmniOffice-v2.0-test');
  const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  const hex = await computeSha256Hex(buf);
  assert.equal(hex.length, 64);

  const sums = parseSha256Sums(`${hex}  OmniOffice_Setup.exe\n`);
  assert.equal(sums['OmniOffice_Setup.exe'], hex);

  assert.equal(await verifyBufferSha256(buf, hex), true);
  assert.equal(await verifyBufferSha256(buf, '0'.repeat(64)), false);
});

test('excelPivotDonor: aggregates cross-tab with slicers and generates 10K virtual rows', () => {
  const records: Record<string, string>[] = [
    { Отдел: 'ИТ', Квартал: 'Q1', Сумма: '100' },
    { Отдел: 'ИТ', Квартал: 'Q2', Сумма: '200' },
    { Отдел: 'Продажи', Квартал: 'Q1', Сумма: '150' },
    { Отдел: 'Продажи', Квартал: 'Q2', Сумма: '50' },
  ];
  const pivot = buildPivotTable(records, {
    rowField: 'Отдел',
    colField: 'Квартал',
    valueField: 'Сумма',
    agg: 'sum',
    slicerField: 'Отдел',
  });
  assert.equal(pivot.grandTotal, 500);
  assert.deepEqual(pivot.colHeaders, ['Q1', 'Q2']);
  const exported = pivotResultToCellGrid(pivot);
  assert.ok(Object.keys(exported).length >= 3);

  const filtered = buildPivotTable(records, {
    rowField: 'Отдел',
    colField: 'Квартал',
    valueField: 'Сумма',
    agg: 'avg',
    slicerField: 'Отдел',
    slicerValues: ['ИТ'],
  });
  assert.equal(filtered.rows.length, 1);
  assert.equal(filtered.grandTotal, 150);

  const ledger = generateVirtualLedgerRows(10_000);
  assert.equal(ledger.length, 10_000);
  assert.ok(ledger[0].plan > 0);
});

test('wordProEngine: Track Changes, footnote numbering, and RU/EN typography fixes', () => {
  const rev = createTrackRevision('Алексей', '', 'новый пункт договора');
  assert.equal(rev.status, 'pending');
  assert.equal(rev.kind, 'insert');
  const resolved = resolveTrackRevision([rev], rev.id, 'accepted');
  assert.equal(resolved[0].status, 'accepted');

  const notes = renumberFootnotes([
    { id: 'f2', text: 'Вторая сноска' },
    { id: 'f1', text: 'Первая сноска' },
  ]);
  assert.equal(notes[0].number, 1);
  assert.equal(notes[1].number, 2);
  const html = buildFootnotesHtmlBlock(notes);
  assert.ok(html.includes('<sup>1</sup>'));
  assert.ok(html.includes('Вторая сноска'));

  const messy = 'Привет  , мир - тест "кавычки" .';
  const issues = checkRussianEnglishTypography(messy);
  assert.ok(issues.length > 0);
  const fixed = applyTypographyFixes(messy);
  assert.ok(!fixed.includes('  '));
  assert.ok(fixed.includes('«кавычки»'));
});

test('vaultCrypto: AES-256-GCM encrypt/decrypt round-trip and wrong password rejection', async () => {
  const secretText = 'Секретный контракт OmniOffice №42 на сумму 1 500 000 ₽';
  const env = await encryptVaultPayload(secretText, 'strong-pass-2026', {
    label: 'test-vault',
    iterations: 15_000,
  });
  const serialized = serializeVaultEnvelope(env);
  const parsed = parseVaultEnvelope(serialized);

  const restored = await decryptVaultPayload(parsed, 'strong-pass-2026');
  assert.equal(restored, secretText);

  await assert.rejects(
    () => decryptVaultPayload(parsed, 'wrong-password'),
    /Неверный пароль/
  );
});

test('globalSearchEngine: MiniSearch + cosine embedding ranking across documents', () => {
  const index = createGlobalSearchIndex([
    {
      id: 'w1',
      module: 'word',
      title: 'Договор поставки',
      content: '<h2>Условия</h2><p>Спецификация оборудования и гарантийный срок 24 месяца.</p>',
    },
    {
      id: 'e1',
      module: 'excel',
      title: 'Бюджет Q4',
      content: 'Смета разработка Rust Tauri маркетинг логистика',
    },
    {
      id: 's1',
      module: 'powerpoint',
      title: 'Питч OmniOffice',
      content: 'Производительность 100K строк и локальный сейф',
    },
  ]);
  assert.equal(index.count, 3);
  const hits1 = index.search('гарант');
  assert.equal(hits1[0]?.id, 'w1');
  const hits2 = index.search('бюджет');
  assert.equal(hits2[0]?.id, 'e1');
  const hits3 = index.search('100k');
  assert.equal(hits3[0]?.id, 's1');

  const sem = rankEmbeddingChunks([1, 0, 0], [
    { id: 'c1', module: 'excel', title: 'Другое', snippet: '...', vector: [0, 1, 0] },
    { id: 'c2', module: 'word', title: 'Совпадение', snippet: '...', vector: [0.95, 0.05, 0] },
  ]);
  assert.equal(sem[0]?.id, 'c2');
  assert.ok(sem[0].score > 0.99);
});

test('batchConverter: converts CSV/MD to YAML/DOCX and packages ZIP', async () => {
  const enc = new TextEncoder();
  const csvBytes = enc.encode('Отдел;План\nИТ;120000\nПродажи;95000');
  const csvBuf = csvBytes.buffer.slice(csvBytes.byteOffset, csvBytes.byteOffset + csvBytes.byteLength);

  const yamlOut = await convertSingleDocument({ name: 'report.csv', buffer: csvBuf }, 'yaml');
  assert.equal(yamlOut.outputName, 'report.yaml');
  const yamlText = new TextDecoder().decode(yamlOut.bytes);
  assert.ok(yamlText.includes('120000'));

  const mdBytes = enc.encode('# Договор\n\nПункт 1: Локальный движок.');
  const mdBuf = mdBytes.buffer.slice(mdBytes.byteOffset, mdBytes.byteOffset + mdBytes.byteLength);
  const { converted, zipBlob } = await runBatchConversionZip(
    [{ name: 'contract.md', buffer: mdBuf }],
    'docx'
  );
  assert.equal(converted.length, 1);
  assert.equal(converted[0].outputName, 'contract.docx');
  assert.ok(zipBlob.size > 100);
});

test('Yjs CRDT: concurrent offline edits merge cleanly with zero loss', () => {
  const docA = new Y.Doc();
  const docB = new Y.Doc();
  docA.getText('shared-note').insert(0, 'Начало ');
  Y.applyUpdate(docB, Y.encodeStateAsUpdate(docA));

  // Concurrent offline edits
  docA.getText('shared-note').insert(7, '[ПК] ');
  docB.getText('shared-note').insert(7, '[Телефон] ');

  const updA = Y.encodeStateAsUpdate(docA);
  const updB = Y.encodeStateAsUpdate(docB);
  Y.applyUpdate(docA, updB);
  Y.applyUpdate(docB, updA);

  const mergedA = docA.getText('shared-note').toString();
  const mergedB = docB.getText('shared-note').toString();
  assert.equal(mergedA, mergedB);
  assert.ok(mergedA.includes('[ПК]'));
  assert.ok(mergedA.includes('[Телефон]'));
});

test('excelPivotDonor: filterVirtualLedgerRows filters 100K ledger rows by query and status', () => {
  const rows = generateVirtualLedgerRows(1_200);
  const resAll = filterVirtualLedgerRows(rows, '', 'all');
  assert.equal(resAll.filteredRows.length, 1_200);
  assert.ok(resAll.totalPlan > 0 && resAll.totalFact > 0);

  const resMoscowRisk = filterVirtualLedgerRows(rows, 'Москва', 'Риск');
  assert.ok(resMoscowRisk.filteredRows.length > 0);
  assert.ok(
    resMoscowRisk.filteredRows.every(
      (r) => r.status === 'Риск' && r.region.toLowerCase().includes('москва')
    )
  );
});

test('receiptParser: parses OCR receipt & bank statement lines into categorized formula CellGrid', () => {
  assert.equal(classifyMerchantCategory('Яндекс.Го Такси'), 'Транспорт');
  assert.equal(classifyMerchantCategory('Selectel Cloud Server'), 'IT и Связь');

  const rawText = [
    '12.04.2026 Яндекс.Го Такси 640.50 ₽',
    '13.04.2026 Кофемания Кафе 1 250,00 руб',
    '14.04.2026 +Поступление от ООО Альфа 45000 RUB',
    '2026-04-15 AWS Cloud Hosting $120.00',
  ].join('\n');

  const parsed = parseReceiptOrStatementToRows(rawText);
  assert.equal(parsed.entries.length, 4);
  assert.equal(parsed.entries[0].category, 'Транспорт');
  assert.equal(parsed.entries[1].category, 'Питание');
  assert.equal(parsed.entries[1].amount, 1250);
  assert.equal(parsed.entries[2].kind, 'Поступление');
  assert.equal(parsed.entries[3].currency, 'USD');
  assert.equal(parsed.grid.A1, 'Дата');
  assert.equal(parsed.grid.E6, '=SUM(E2:E5)');
  assert.equal(parsed.totalAmount, 2010.5);
});
