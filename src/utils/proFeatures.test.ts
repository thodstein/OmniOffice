import test from 'node:test';
import assert from 'node:assert/strict';
import {
  applyWordReplaceText,
  applyWordTextRedlines,
  formatCommandSummary,
  parseAiCommandEnvelope,
} from './aiDocumentActions';
import {
  applySmartRussianTypography,
  auditExcelSheetHealth,
  buildLoanAnnuitySchedule,
  buildMarginBreakEvenSheet,
  buildMatrix2x2Slide,
  buildPresenterHandoutHtml,
  buildRussianInvoiceHtml,
  buildUtmUrl,
  buildVCardPayload,
  compareSnapshotsDiff,
  computeAbcAnalysisSheet,
  computeTypingSpeedCpm,
  evaluateSmartQuickCalc,
  extractTemplateVariables,
  formatPomodoroClock,
  generateSyntheticBusinessDataset,
  lintSlideDeck,
  numberHeadingsAndBuildToc,
  numberToRussianWords,
  parseHtmlOrMarkdownTableToGrid,
  redactPiiLocal,
  regexFindReplaceGrid,
  replaceDocumentVariables,
  rowsToCellGrid,
  transformGridCaseOrTrim,
  wrapFormulaWithIferror,
} from './proOfficeFeatures';
import { evaluateCellValue, type CellGrid } from './formulaEngine';

test('parseAiCommandEnvelope validates safe commands and filters invalid ops', () => {
  const envelope = parseAiCommandEnvelope({
    reply: 'Готово, заменил название и обновил Excel.',
    operations: [
      { type: 'word_replace_text', find: 'OmniOffice', replace: 'АльфаОфис' },
      { type: 'excel_set_cells', updates: { c2: '25000', bad_ref: '999', D7: '=SUM(D2:D6)' } },
      { type: 'word_append_html', html: '<p>Итоги</p><script>alert(1)</script>' },
      { type: 'unknown_hack', foo: 'bar' },
    ],
  });

  assert.equal(envelope.reply, 'Готово, заменил название и обновил Excel.');
  assert.equal(envelope.operations.length, 3);
  assert.equal(envelope.operations[1].type, 'excel_set_cells');
  if (envelope.operations[1].type === 'excel_set_cells') {
    assert.deepEqual(envelope.operations[1].updates, { C2: '25000', D7: '=SUM(D2:D6)' });
  }
  if (envelope.operations[2].type === 'word_append_html') {
    assert.equal(envelope.operations[2].html, '<p>Итоги</p>');
  }
  assert.match(formatCommandSummary(envelope.operations[0]), /Word: заменить/);
});

test('applyWordReplaceText and applyWordTextRedlines preserve HTML tags', () => {
  const html = '<h1 class="OmniOffice">OmniOffice</h1><p>Пакет OmniOffice работает быстро.</p>';
  const res = applyWordReplaceText(html, 'OmniOffice', 'АльфаОфис');
  assert.equal(res.count, 2);
  assert.ok(res.html.includes('class="OmniOffice"'), 'Must not corrupt HTML attributes');
  assert.ok(res.html.includes('>АльфаОфис</h1>'));

  const red = applyWordTextRedlines(res.html, [
    { before: 'работает быстро', after: 'работает в 3 раза быстрее' },
    { before: 'несуществующий текст', after: 'что-то' },
  ]);
  assert.equal(red.appliedCount, 1);
  assert.deepEqual(red.missed, ['несуществующий текст']);
  assert.ok(red.html.includes('работает в 3 раза быстрее'));
});

test('Word Pro: TOC numbering, numberToRussianWords, Invoice+VAT, variables, typography, PII, diff', () => {
  const toc = numberHeadingsAndBuildToc('<h1>Введение</h1><p>Текст</p><h2>Цели</h2><h3>Этап</h3>');
  assert.equal(toc.headingsCount, 3);
  assert.ok(toc.html.includes('data-omni-toc="1"'));
  assert.ok(toc.html.includes('<h1>1. Введение</h1>'));
  assert.ok(toc.html.includes('<h2>1.1. Цели</h2>'));
  assert.ok(toc.html.includes('<h3>1.1.1. Этап</h3>'));

  assert.equal(
    numberToRussianWords(125400.5),
    'Сто двадцать пять тысяч четыреста рублей 50 копеек'
  );

  const inv = buildRussianInvoiceHtml({
    invoiceNumber: '42',
    dateStr: '29.12.2026',
    supplier: 'ООО «Вектор»',
    customer: 'АО «Альфа»',
    vatRate: 20,
    vatMode: 'on_top',
    items: [{ name: 'Лицензия OmniOffice', qty: 2, unit: 'шт.', price: 50000 }],
  });
  assert.equal(inv.subtotal, 100000);
  assert.equal(inv.vatAmount, 20000);
  assert.equal(inv.total, 120000);
  assert.ok(inv.html.includes('Сто двадцать тысяч рублей 00 копеек'));

  const tplHtml = '<p>Договор с {{Компания}} на сумму {{Сумма}}.</p>';
  assert.deepEqual(extractTemplateVariables(tplHtml), ['Компания', 'Сумма']);
  const filled = replaceDocumentVariables(tplHtml, { Компания: 'ООО «Старт»', Сумма: '90 000 ₽' });
  assert.equal(filled.replacedCount, 2);
  assert.ok(filled.html.includes('ООО «Старт»'));

  const typo = applySmartRussianTypography('<p class="q-1">Компания "Альфа" - лидер... 500 ₽</p>');
  assert.ok(typo.html.includes('«Альфа» — лидер…'));
  assert.ok(typo.html.includes('class="q-1"'));

  const pii = redactPiiLocal('<p>Иван +7 (999) 123-45-67, mail@test.ru, ИНН 7701234567</p>');
  assert.equal(pii.stats.phones, 1);
  assert.equal(pii.stats.emails, 1);
  assert.equal(pii.stats.innOrSnils, 1);
  assert.ok(pii.output.includes('[ТЕЛЕФОН_СКРЫТ]'));

  const diff = compareSnapshotsDiff('Строка 1\nСтарая строка', 'Строка 1\nНовая строка');
  assert.equal(diff.unchanged, 1);
  assert.equal(diff.removed, 1);
  assert.equal(diff.added, 1);

  assert.equal(formatPomodoroClock(1500), '25:00');
  assert.equal(computeTypingSpeedCpm(120, 60), 120);
});

test('Excel Pro: Loan schedule, break-even, synthetic data, audit, transform, regex, ABC, table import', () => {
  const loan = buildLoanAnnuitySchedule(120000, 12, 12);
  assert.equal(loan.length, 14); // header + 12 months + ИТОГО
  assert.ok(loan[1][2].startsWith('=ROUND('));

  const be = buildMarginBreakEvenSheet(1000, 400, 60000);
  assert.equal(be.length, 9);

  const ds = generateSyntheticBusinessDataset(15);
  assert.equal(ds.length, 16);

  const grid: CellGrid = {
    A1: '  товар а  ',
    B1: '10',
    C1: '=B1/D1',
    D1: '0',
    E1: '15 000',
  };
  const audit = auditExcelSheetHealth(grid, evaluateCellValue);
  assert.equal(audit.errorCount, 1);
  assert.ok(audit.issues.some((i) => i.kind === 'space-number'));
  assert.equal(wrapFormulaWithIferror('=B1/D1'), '=IFERROR(B1/D1, 0)');

  const trimmed = transformGridCaseOrTrim(grid, 'trim');
  assert.equal(trimmed.nextGrid.A1, 'товар а');
  const cleaned = transformGridCaseOrTrim(grid, 'clean-numbers');
  assert.equal(cleaned.nextGrid.E1, '15000');

  const reg = regexFindReplaceGrid({ A1: 'ООО Вектор', B1: '=A1' }, 'Вектор', 'Альфа');
  assert.equal(reg.replacedCount, 1);
  assert.equal(reg.nextGrid.A1, 'ООО Альфа');
  assert.equal(reg.nextGrid.B1, '=A1');

  const abc = computeAbcAnalysisSheet(
    [
      { Товар: 'Сервер', Выручка: '80000' },
      { Товар: 'Монитор', Выручка: '15000' },
      { Товар: 'Кабель', Выручка: '5000' },
    ],
    'Товар',
    'Выручка'
  );
  assert.equal(abc[1][4], 'A');
  assert.equal(abc[2][4], 'B');
  assert.equal(abc[3][4], 'C');

  const parsedTbl = parseHtmlOrMarkdownTableToGrid('| Товар | Цена |\n| --- | --- |\n| Ноут | 95000 |');
  assert.deepEqual(parsedTbl, [
    ['Товар', 'Цена'],
    ['Ноут', '95000'],
  ]);
});

test('Slides & Workspace Pro: Linter, Handout, Matrix 2x2, vCard/UTM, Smart Quick Calc', () => {
  const lint = lintSlideDeck([
    { id: '1', title: 'Итоги Q4', subtitle: 'KPI', body: '• Рост +30%', notes: 'Говорить чётко' },
    { id: '2', title: '', subtitle: '', body: Array(80).fill('слово').join(' '), notes: '' },
  ]);
  assert.equal(lint.items[0].status, 'ok');
  assert.equal(lint.items[1].status, 'warn');
  assert.ok(lint.score < 100);

  const handout = buildPresenterHandoutHtml('Питч', [
    { id: '1', title: 'Старт', subtitle: 'Обзор', body: '• Пункт 1', notes: 'Комментарий' },
  ]);
  assert.ok(handout.includes('Раздаточный материал: Питч'));
  assert.ok(handout.includes('Комментарий'));

  const m2 = buildMatrix2x2Slide({
    title: 'Приоритеты',
    q1: 'Фича A',
    q2: 'Фича B',
    q3: 'Фича C',
    q4: 'Фича D',
  });
  assert.equal(m2.layout, 'two-col');
  assert.ok(m2.body.includes('Фича A'));

  const vcard = buildVCardPayload({ fullName: 'Иван Петров', phone: '+79991112233' });
  assert.ok(vcard.includes('BEGIN:VCARD'));
  assert.ok(vcard.includes('FN:Иван Петров'));

  const utm = buildUtmUrl({
    baseUrl: 'omnioffice.ru',
    source: 'telegram',
    medium: 'cpc',
    campaign: 'launch',
  });
  assert.equal(utm, 'https://omnioffice.ru/?utm_source=telegram&utm_medium=cpc&utm_campaign=launch');

  const pct = evaluateSmartQuickCalc('15% от 200000');
  assert.equal(pct?.rawValue, '30000');

  const plusPct = evaluateSmartQuickCalc('1000 + 20%');
  assert.equal(plusPct?.rawValue, '1200');

  const fx = evaluateSmartQuickCalc('100 USD в RUB');
  assert.equal(fx?.rawValue, '9150');

  const unit = evaluateSmartQuickCalc('100 км в миль');
  assert.ok(unit && Number(unit.rawValue) > 62 && Number(unit.rawValue) < 63);
});

test('Pro 8b: 24-month loan annuity schedule evaluates fast without exponential slowdown', () => {
  const rows = buildLoanAnnuitySchedule(1500000, 16, 24);
  const grid = rowsToCellGrid(rows);
  const t0 = Date.now();
  const totalPayments = Number(evaluateCellValue('C26', grid));
  const endBalance = Number(evaluateCellValue('F26', grid));
  const elapsedMs = Date.now() - t0;
  assert.ok(totalPayments > 1700000 && totalPayments < 1850000);
  assert.ok(endBalance >= 0 && endBalance < 5);
  assert.ok(elapsedMs < 1500, `Expected <1500ms, got ${elapsedMs}ms`);
});
