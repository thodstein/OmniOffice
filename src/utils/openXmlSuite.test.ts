import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildPptxBlob,
  buildXlsxBlob,
  parseCsvToGrid,
  parsePptxBuffer,
  parseXlsxBuffer,
  type ExcelSheetData,
} from './openXmlCodecs';
import { evaluateCellValue, EXCEL_FUNCTION_CATALOG } from './formulaEngine';
import { BUILTIN_MACROS, runExcelMacro, runWordMacro } from './macroEngine';
import { OFFICE_TEMPLATES, resolveLiveWordFormulas } from './wordFormulaBridge';
import {
  buildSlidesHtmlHandout,
  buildWordTocMarkdown,
  computeWordReadability,
  extractWordHeadings,
} from './wordAnalytics';

test('buildXlsxBlob and parseXlsxBuffer perform full round-trip preserving formulas and values', async () => {
  const sheets: ExcelSheetData[] = [
    {
      id: 's1',
      name: 'Смета',
      grid: {
        A1: 'Задача',
        B1: 'Дни',
        A2: 'Word',
        B2: '5',
        A3: 'Excel',
        B3: '7',
        A4: 'Итого',
        B4: '=SUM(B2:B3)',
      },
    },
    {
      id: 's2',
      name: 'Платформы',
      grid: { A1: 'Windows', B1: 'Android' },
    },
  ];

  const blob = await buildXlsxBlob(sheets);
  const parsed = await parseXlsxBuffer(await blob.arrayBuffer());

  assert.equal(parsed.length, 2);
  assert.equal(parsed[0].name, 'Смета');
  assert.equal(parsed[0].grid.A2, 'Word');
  assert.equal(parsed[0].grid.B2, '5');
  assert.equal(parsed[0].grid.B4, '=SUM(B2:B3)');
  assert.equal(parsed[1].name, 'Платформы');
  assert.equal(parsed[1].grid.B1, 'Android');
});

test('buildPptxBlob and parsePptxBuffer perform full round-trip preserving slides', async () => {
  const slides = [
    {
      id: 'sl1',
      title: 'OmniOffice Windows + Android',
      subtitle: 'Без зависимости от Google',
      body: 'Строка 1\nСтрока 2',
    },
    {
      id: 'sl2',
      title: 'Архитектура',
      subtitle: 'Local-First',
      body: 'OpenXML экспорт',
    },
  ];

  const blob = await buildPptxBlob(slides);
  const parsed = await parsePptxBuffer(await blob.arrayBuffer());

  assert.equal(parsed.length, 2);
  assert.equal(parsed[0].title, 'OmniOffice Windows + Android');
  assert.equal(parsed[0].subtitle, 'Без зависимости от Google');
  assert.ok(parsed[0].body.includes('Строка 2'));
  assert.equal(parsed[1].title, 'Архитектура');
});

test('parseCsvToGrid handles semicolon and quoted values cleanly', () => {
  const grid = parseCsvToGrid('Имя;Оценка\n"Модуль;Word";6\nExcel;8');
  assert.equal(grid.A1, 'Имя');
  assert.equal(grid.A2, 'Модуль;Word');
  assert.equal(grid.B3, '8');
});

test('macroEngine transforms Word text and Excel grid accurately across all 8 macros', () => {
  assert.equal(BUILTIN_MACROS.length, 8);

  const cleaned = runWordMacro('word-clean-spacing', 'Привет   мир\n\n\n\nКонец  ');
  assert.equal(cleaned, 'Привет мир\n\nКонец');

  const numbered = runWordMacro('word-auto-number', '# Введение\nТекст\n## Детали');
  assert.ok(numbered.includes('# 1. Введение'));
  assert.ok(numbered.includes('## 2. Детали'));

  const smartQuoted = runWordMacro('word-smart-quotes', 'Проект "OmniOffice" без "Google"');
  assert.equal(smartQuoted, 'Проект «OmniOffice» без «Google»');

  const extracted = runWordMacro('word-extract-tasks', 'План:\n- [ ] Собрать APK\n2. Проверить Windows');
  assert.ok(extracted.includes('## Сводка задач (2)'));
  assert.ok(extracted.includes('- [ ] Собрать APK'));

  const grid = { A2: 'word ядро', C2: '5', A3: 'excel ядро', C3: '15' };
  const sorted = runExcelMacro('excel-sort-col-c-desc', grid, 3);
  assert.equal(sorted.A2, 'excel ядро');
  assert.equal(sorted.C2, '15');

  const bumped = runExcelMacro('excel-add-10-percent', { C2: '10' }, 3);
  assert.equal(bumped.C2, '11');

  const caps = runExcelMacro('excel-normalize-caps', grid, 3);
  assert.equal(caps.A2, 'Word ядро');
  assert.equal(caps.A3, 'Excel ядро');

  const shares = runExcelMacro('excel-fill-share', grid, 4);
  assert.equal(shares.D1, 'Доля %');
  assert.equal(shares.D2, '25%');
  assert.equal(shares.D3, '75%');
});

test('formulaEngine supports all 12 newly added Excel functions', () => {
  const grid: Record<string, string> = {
    A1: 'omni',
    A2: 'OFFICE',
    B1: '3.14159',
    B2: '-9',
    C1: '2',
    C2: '4',
    C3: '10',
    C4: '12',
    D1: '=ROUND(B1, 2)',
    D2: '=ABS(B2)',
    D3: '=SQRT(C2)',
    D4: '=MEDIAN(C1:C4)',
    D5: '=PRODUCT(C1:C3)',
    D6: '=COUNTA(A1:A2)',
    D7: '=COUNTIF(C1:C4, ">5")',
    D8: '=SUMIF(C1:C4, ">=10")',
    D9: '=CONCAT(A1, "-", A2)',
    D10: '=LEN(A1)',
    D11: '=UPPER(A1)',
    D12: '=LOWER(A2)',
  };

  assert.equal(evaluateCellValue('D1', grid), '3.14');
  assert.equal(evaluateCellValue('D2', grid), '9');
  assert.equal(evaluateCellValue('D3', grid), '2');
  assert.equal(evaluateCellValue('D4', grid), '7');
  assert.equal(evaluateCellValue('D5', grid), '80');
  assert.equal(evaluateCellValue('D6', grid), '2');
  assert.equal(evaluateCellValue('D7', grid), '2');
  assert.equal(evaluateCellValue('D8', grid), '22');
  assert.equal(evaluateCellValue('D9', grid), 'omni-OFFICE');
  assert.equal(evaluateCellValue('D10', grid), '4');
  assert.equal(evaluateCellValue('D11', grid), 'OMNI');
  assert.equal(evaluateCellValue('D12', grid), 'office');
});

test('wordAnalytics extracts outline, builds TOC, computes readability, and builds HTML handout', () => {
  const doc = '# Главный заголовок\nПервый абзац. Второе предложение!\n## Подтема\nТекст подтемы.';
  const headings = extractWordHeadings(doc);
  assert.equal(headings.length, 2);
  assert.equal(headings[0].level, 1);
  assert.equal(headings[1].text, 'Подтема');

  const toc = buildWordTocMarkdown(doc);
  assert.ok(toc.includes('## Оглавление'));
  assert.ok(toc.includes('1. Главный заголовок'));
  assert.ok(toc.includes('  2. Подтема'));

  const stats = computeWordReadability(doc);
  assert.ok(stats.words >= 8);
  assert.ok(stats.sentences >= 2);
  assert.equal(stats.readingMinutes, 1);

  const html = buildSlidesHtmlHandout('Тестовая презентация', [
    { id: '1', title: 'Титул', subtitle: 'Подзаголовок', body: 'Строка 1', notes: 'Сказать важное' },
  ]);
  assert.ok(html.includes('<!doctype html>'));
  assert.ok(html.includes('Титул'));
  assert.ok(html.includes('Сказать важное'));
});

test('resolveLiveWordFormulas evaluates {{Excel!C7}} and {{=AVERAGE(...)}} tokens live', () => {
  const grid = { C2: '10', C3: '20', C7: '=SUM(C2:C3)' };
  const resolved = resolveLiveWordFormulas(
    'Итого: {{Excel!C7}} дн., среднее: {{=AVERAGE(C2:C3)}} дн.',
    grid
  );
  assert.equal(resolved, 'Итого: 30 дн., среднее: 15 дн.');
  assert.ok(OFFICE_TEMPLATES.length >= 4);
});

test('formulaEngine supports VLOOKUP, IFERROR, AVERAGEIF, STDEV, math and text functions', () => {
  const grid: Record<string, string> = {
    A1: 'Word',
    B1: '100',
    A2: 'Excel',
    B2: '250',
    A3: 'Slides',
    B3: '150',
    C1: '=VLOOKUP("Excel", A1:B3, 2, FALSE)',
    C2: '=IFERROR(10/0, "Деление на 0")',
    C3: '=AVERAGEIF(B1:B3, ">=150")',
    C4: '=POWER(2, 5)',
    C5: '=MOD(17, 5)',
    C6: '=FLOOR(4.9)',
    C7: '=CEILING(4.1)',
    C8: '=INT(7.8)',
    C9: '=LEFT("OmniOffice", 4)',
    C10: '=RIGHT("OmniOffice", 6)',
    C11: '=MID("OmniOffice", 5, 6)',
    C12: '=PROPER("привет мир")',
    C13: '=TRIM("   rust   tauri   ")',
    C14: '=ROUND(STDEV(B1:B3), 2)',
    C15: '=TODAY()',
  };

  assert.equal(evaluateCellValue('C1', grid), '250');
  assert.equal(evaluateCellValue('C2', grid), 'Деление на 0');
  assert.equal(evaluateCellValue('C3', grid), '200');
  assert.equal(evaluateCellValue('C4', grid), '32');
  assert.equal(evaluateCellValue('C5', grid), '2');
  assert.equal(evaluateCellValue('C6', grid), '4');
  assert.equal(evaluateCellValue('C7', grid), '5');
  assert.equal(evaluateCellValue('C8', grid), '7');
  assert.equal(evaluateCellValue('C9', grid), 'Omni');
  assert.equal(evaluateCellValue('C10', grid), 'Office');
  assert.equal(evaluateCellValue('C11', grid), 'Office');
  assert.equal(evaluateCellValue('C12', grid), 'Привет Мир');
  assert.equal(evaluateCellValue('C13', grid), 'rust tauri');
  assert.equal(evaluateCellValue('C14', grid), '76.38');
  assert.match(evaluateCellValue('C15', grid), /^\d{2}\.\d{2}\.\d{4}$/);
});

test('formulaEngine supports 50+ pro functions (XLOOKUP, INDEX/MATCH, SUMIFS, COUNTIFS, PMT, FV, NPV, RANK, LOGIC, TEXTJOIN)', () => {
  const grid: Record<string, string> = {
    A1: 'Сервер',
    B1: 'IT',
    C1: '100',
    A2: 'Rust Core',
    B2: 'IT',
    C2: '300',
    A3: 'Дизайн',
    B3: 'UX',
    C3: '200',
    D1: '=XLOOKUP("Дизайн", A1:A3, C1:C3, "Нет")',
    D2: '=XLOOKUP("Отсутствует", A1:A3, C1:C3, "Нет")',
    D3: '=INDEX(A1:C3, 2, 3)',
    D4: '=MATCH("Rust Core", A1:A3, 0)',
    D5: '=SUMIFS(C1:C3, B1:B3, "IT", C1:C3, ">150")',
    D6: '=COUNTIFS(B1:B3, "IT", C1:C3, ">=100")',
    D7: '=IF(AND(C2>200, C1=100), "OK", "NO")',
    D8: '=OR(C1>500, C3=200)',
    D9: '=NOT(C1>500)',
    D10: '=ROUND(PMT(0.12/12, 12, -12000), 2)',
    D11: '=ROUND(FV(0.1, 2, -1000), 2)',
    D12: '=ROUND(NPV(0.1, C1:C3), 2)',
    D13: '=RANK(200, C1:C3)',
    D14: '=LARGE(C1:C3, 2)',
    D15: '=SMALL(C1:C3, 1)',
    D16: '=TEXTJOIN(" / ", TRUE, A1:A3)',
    D17: '=SUBSTITUTE(A2, "Core", "Engine")',
    D18: '=FIND("Core", A2)',
  };

  assert.equal(evaluateCellValue('D1', grid), '200');
  assert.equal(evaluateCellValue('D2', grid), 'Нет');
  assert.equal(evaluateCellValue('D3', grid), '300');
  assert.equal(evaluateCellValue('D4', grid), '2');
  assert.equal(evaluateCellValue('D5', grid), '300');
  assert.equal(evaluateCellValue('D6', grid), '2');
  assert.equal(evaluateCellValue('D7', grid), 'OK');
  assert.equal(evaluateCellValue('D8', grid), 'TRUE');
  assert.equal(evaluateCellValue('D9', grid), 'TRUE');
  assert.equal(evaluateCellValue('D10', grid), '1066.19');
  assert.equal(evaluateCellValue('D11', grid), '2100');
  assert.equal(evaluateCellValue('D12', grid), '489.11');
  assert.equal(evaluateCellValue('D13', grid), '2');
  assert.equal(evaluateCellValue('D14', grid), '200');
  assert.equal(evaluateCellValue('D15', grid), '100');
  assert.equal(evaluateCellValue('D16', grid), 'Сервер / Rust Core / Дизайн');
  assert.equal(evaluateCellValue('D17', grid), 'Rust Engine');
  assert.equal(evaluateCellValue('D18', grid), '6');
});

test('formulaEngine supports 130+ pro functions (Math/Trig, Stats, Finance, Lookup, Date, Info) and Named Ranges', async () => {
  const { EXCEL_FUNCTION_CATALOG } = await import('./formulaEngine');
  assert.ok(EXCEL_FUNCTION_CATALOG.length >= 130, `Expected >=130 formulas, got ${EXCEL_FUNCTION_CATALOG.length}`);

  const grid: Record<string, string> = {
    A1: '10',
    A2: '20',
    A3: '30',
    A4: '40',
    B1: '2',
    B2: '4',
    B3: '6',
    B4: '8',
    C1: '-1000',
    C2: '400',
    C3: '400',
    C4: '400',
    D1: '=SUMPRODUCT(A1:A4, B1:B4)',
    D2: '=ROUND(SIN(RADIANS(30)), 2)',
    D3: '=FACT(5)',
    D4: '=COMBIN(8, 2)',
    D5: '=GCD(24, 36)',
    D6: '=LCM(12, 18)',
    D7: '=ROUND(CORREL(A1:A4, B1:B4), 4)',
    D8: '=FORECAST(50, B1:B4, A1:A4)',
    D9: '=ROUND(IRR(C1:C4), 3)',
    D10: '=SLN(100000, 10000, 5)',
    D11: '=IFS(A4>35, "Топ", A4>15, "Средний", TRUE, "Низкий")',
    D12: '=SWITCH("QA", "UX", "Дизайн", "QA", "Тесты", "Прочее")',
    D13: '=CHOOSE(2, "Раз", "Два", "Три")',
    D14: '=REPT("★", 3)',
    D15: '=REPLACE("OmniOffice", 1, 4, "Top")',
    D16: '=DAYS("2026-12-31", "2026-12-01")',
    D17: '=NETWORKDAYS("2026-12-01", "2026-12-07")',
    D18: '=ISNUMBER(A1)',
    D19: '=ISBLANK(Z99)',
    D20: '=SUM(Бюджет) + $A$1',
    D21: '=PERCENTILE(A1:A4, 0.5)',
    D22: '=ROWS(A1:B4)',
    D23: '=COLUMNS(A1:B4)',
    D24: '=TEXT(0.255, "0.0%")',
  };
  const named = { Бюджет: 'A1:A4' };

  assert.equal(evaluateCellValue('D1', grid, new Set(), named), '600');
  assert.equal(evaluateCellValue('D2', grid, new Set(), named), '0.5');
  assert.equal(evaluateCellValue('D3', grid, new Set(), named), '120');
  assert.equal(evaluateCellValue('D4', grid, new Set(), named), '28');
  assert.equal(evaluateCellValue('D5', grid, new Set(), named), '12');
  assert.equal(evaluateCellValue('D6', grid, new Set(), named), '36');
  assert.equal(evaluateCellValue('D7', grid, new Set(), named), '1');
  assert.equal(evaluateCellValue('D8', grid, new Set(), named), '10');
  assert.equal(evaluateCellValue('D9', grid, new Set(), named), '0.097');
  assert.equal(evaluateCellValue('D10', grid, new Set(), named), '18000');
  assert.equal(evaluateCellValue('D11', grid, new Set(), named), 'Топ');
  assert.equal(evaluateCellValue('D12', grid, new Set(), named), 'Тесты');
  assert.equal(evaluateCellValue('D13', grid, new Set(), named), 'Два');
  assert.equal(evaluateCellValue('D14', grid, new Set(), named), '★★★');
  assert.equal(evaluateCellValue('D15', grid, new Set(), named), 'TopOffice');
  assert.equal(evaluateCellValue('D16', grid, new Set(), named), '30');
  assert.equal(evaluateCellValue('D17', grid, new Set(), named), '5');
  assert.equal(evaluateCellValue('D18', grid, new Set(), named), 'TRUE');
  assert.equal(evaluateCellValue('D19', grid, new Set(), named), 'TRUE');
  assert.equal(evaluateCellValue('D20', grid, new Set(), named), '110');
  assert.equal(evaluateCellValue('D21', grid, new Set(), named), '25');
  assert.equal(evaluateCellValue('D22', grid, new Set(), named), '4');
  assert.equal(evaluateCellValue('D23', grid, new Set(), named), '2');
  assert.equal(evaluateCellValue('D24', grid, new Set(), named), '25.5%');
});

test('formulaEngine supports 200+ functions, Russian Excel aliases, precedent auditing, and Goal Seek', async () => {
  const { EXCEL_FUNCTION_CATALOG, extractPrecedentRefs, solveGoalSeek } = await import('./formulaEngine');
  assert.ok(EXCEL_FUNCTION_CATALOG.length >= 200, `Expected >=200 formulas, got ${EXCEL_FUNCTION_CATALOG.length}`);

  const grid: Record<string, string> = {
    A1: '10',
    A2: '20',
    A3: '30',
    B1: '=СУММ(A1:A3)',
    B2: '=ЕСЛИ(B1>50; "Премия"; "Норма")',
    B3: '=РИМСКОЕ(2026)',
    B4: '=АРАБСКОЕ("MMXXVI")',
    B5: '=DEC2HEX(255)',
    B6: '=HEX2DEC("FF")',
    B7: '=ROUND(CONVERT(100, "km", "mi"), 2)',
    B8: '=TEXTBEFORE("user@omnioffice.ru", "@")',
    B9: '=TEXTAFTER("user@omnioffice.ru", "@")',
    B10: '=ROUND(RRI(3, 100000, 133100), 4)',
    B11: '=SYD(100000, 10000, 5, 1)',
    B12: '=STANDARDIZE(85, 70, 10)',
    B13: '=ROUND(NORMDIST(1.96, 0, 1, TRUE), 3)',
    B14: '=TIME(14, 30, 5)',
    B15: '=HOUR("14:30:05")',
    B16: '=BITAND(13, 10)',
    B17: '=DELTA(5, 5)',
    B18: '=TYPE(A1)',
    C1: '1000',
    C2: '=C1 * 2 + 500',
  };

  assert.equal(evaluateCellValue('B1', grid), '60');
  assert.equal(evaluateCellValue('B2', grid), 'Премия');
  assert.equal(evaluateCellValue('B3', grid), 'MMXXVI');
  assert.equal(evaluateCellValue('B4', grid), '2026');
  assert.equal(evaluateCellValue('B5', grid), 'FF');
  assert.equal(evaluateCellValue('B6', grid), '255');
  assert.equal(evaluateCellValue('B7', grid), '62.14');
  assert.equal(evaluateCellValue('B8', grid), 'user');
  assert.equal(evaluateCellValue('B9', grid), 'omnioffice.ru');
  assert.equal(evaluateCellValue('B10', grid), '0.1');
  assert.equal(evaluateCellValue('B11', grid), '30000');
  assert.equal(evaluateCellValue('B12', grid), '1.5');
  assert.equal(evaluateCellValue('B13', grid), '0.975');
  assert.equal(evaluateCellValue('B14', grid), '14:30:05');
  assert.equal(evaluateCellValue('B15', grid), '14');
  assert.equal(evaluateCellValue('B16', grid), '8');
  assert.equal(evaluateCellValue('B17', grid), '1');
  assert.equal(evaluateCellValue('B18', grid), '1');

  const precedents = extractPrecedentRefs('=СУММ(A1:A3) + C1');
  assert.deepEqual(precedents, ['A1', 'A2', 'A3', 'C1']);

  const gs = solveGoalSeek(grid, 'C2', 3500, 'C1');
  assert.equal(gs.converged, true);
  assert.ok(Math.abs(gs.solutionValue - 1500) < 0.01);
});

test('formulaEngine supports 250+ functions including Dynamic Arrays, Complex, Hyperbolic, and Bond Finance', async () => {
  const { EXCEL_FUNCTION_CATALOG } = await import('./formulaEngine');
  assert.ok(EXCEL_FUNCTION_CATALOG.length >= 250, `Expected >=250 formulas, got ${EXCEL_FUNCTION_CATALOG.length}`);

  const grid: Record<string, string> = {
    A1: 'QA',
    A2: 'UX',
    A3: 'QA',
    A4: 'Dev',
    B1: '30',
    B2: '10',
    B3: '20',
    B4: '40',
    C1: '=UNIQUE(A1:A4)',
    C2: '=SORT(B1:B4, 1)',
    C3: '=FILTER(B1:B4, A1:A4, "QA")',
    C4: '=ADDRESS(3, 2, 4)',
    C5: '=INDIRECT("B4")',
    C6: '=OFFSET(A1, 1, 1)',
    C7: '=ROW(C7) + COLUMN(C7)',
    C8: '=TEXTSPLIT("Win-Android-Rust", "-", 3)',
    C9: '=COMPLEX(3, 4)',
    C10: '=IMABS("3+4i")',
    C11: '=IMCONJUGATE("3+4i")',
    C12: '=BIN2HEX("11111111")',
    C13: '=BITRSHIFT(16, 2)',
    C14: '=FACTDOUBLE(6)',
    C15: '=MULTINOMIAL(2, 3, 4)',
    C16: '=ROUND(NORMSINV(0.975), 2)',
    C17: '=DOLLARDE(1.02, 16)',
    C18: '=ROUND(ERF(1), 4)',
    C19: '=COMBINA(4, 3)',
    C20: '=УНИК(A1:A4)',
  };

  assert.equal(evaluateCellValue('C1', grid), 'QA, UX, Dev');
  assert.equal(evaluateCellValue('C2', grid), '10, 20, 30, 40');
  assert.equal(evaluateCellValue('C3', grid), '30, 20');
  assert.equal(evaluateCellValue('C4', grid), 'B3');
  assert.equal(evaluateCellValue('C5', grid), '40');
  assert.equal(evaluateCellValue('C6', grid), '10');
  assert.equal(evaluateCellValue('C7', grid), '10');
  assert.equal(evaluateCellValue('C8', grid), 'Rust');
  assert.equal(evaluateCellValue('C9', grid), '3+4i');
  assert.equal(evaluateCellValue('C10', grid), '5');
  assert.equal(evaluateCellValue('C11', grid), '3-4i');
  assert.equal(evaluateCellValue('C12', grid), 'FF');
  assert.equal(evaluateCellValue('C13', grid), '4');
  assert.equal(evaluateCellValue('C14', grid), '48');
  assert.equal(evaluateCellValue('C15', grid), '1260');
  assert.equal(evaluateCellValue('C16', grid), '1.96');
  assert.equal(evaluateCellValue('C17', grid), '1.125');
  assert.equal(evaluateCellValue('C18', grid), '0.8427');
  assert.equal(evaluateCellValue('C19', grid), '20');
  assert.equal(evaluateCellValue('C20', grid), 'QA, UX, Dev');
});

test('formulaEngine supports 300+ functions including LET, SEQUENCE, TAKE/DROP, complex algebra, Gamma, Bessel, and bond duration', () => {
  assert.ok(EXCEL_FUNCTION_CATALOG.length >= 305, `Expected >= 305 functions, got ${EXCEL_FUNCTION_CATALOG.length}`);

  const grid: Record<string, string> = {
    A1: 'Alpha',
    A2: 'Beta',
    A3: 'Gamma',
    B1: '10',
    B2: '20',
    B3: '30',
    C1: '=LET(x, 12, y, 5, x * y + 10)',
    C2: '=SEQUENCE(4, 1, 10, 5)',
    C3: '=TAKE(A1:A3, 2)',
    C4: '=DROP(A1:A3, 1)',
    C5: '=VSTACK(A1:A2, B1:B1)',
    C6: '=XMATCH("Gamma", A1:A3)',
    C7: '=IMSUM("1+2i", "3+4i")',
    C8: '=IMPRODUCT("1+2i", "3+4i")',
    C9: '=IMDIV("4+2i", "1+i")',
    C10: '=IMSQRT("3+4i")',
    C11: '=ROUND(GAMMA(5), 2)',
    C12: '=ROUND(BESSELJ(1.5, 0), 4)',
    C13: '=ROUND(NORMSDIST(1.96), 4)',
    C14: '=ROUND(NORMINV(0.975, 100, 15), 1)',
    C15: '=ROUND(CONFIDENCE.NORM(0.05, 10, 100), 2)',
    C16: '=ENCODEURL("Привет мир")',
    C17: '=ROUND(DURATION("2026-01-01", "2031-01-01", 0.08, 0.09, 2), 2)',
    C18: '=ROUND(PRICEDISC("2026-01-01", "2026-07-01", 0.06, 100), 2)',
    C19: '=ISO.CEILING(4.3, 1)',
    C20: '=ПУСТЬ(a, 7, b, 6, a * b)',
  };

  assert.equal(evaluateCellValue('C1', grid), '70');
  assert.equal(evaluateCellValue('C2', grid), '10, 15, 20, 25');
  assert.equal(evaluateCellValue('C3', grid), 'Alpha, Beta');
  assert.equal(evaluateCellValue('C4', grid), 'Beta, Gamma');
  assert.equal(evaluateCellValue('C5', grid), 'Alpha, Beta, 10');
  assert.equal(evaluateCellValue('C6', grid), '3');
  assert.equal(evaluateCellValue('C7', grid), '4+6i');
  assert.equal(evaluateCellValue('C8', grid), '-5+10i');
  assert.equal(evaluateCellValue('C9', grid), '3-i');
  assert.equal(evaluateCellValue('C10', grid), '2+i');
  assert.equal(evaluateCellValue('C11', grid), '24');
  assert.equal(evaluateCellValue('C12', grid), '0.5118');
  assert.equal(evaluateCellValue('C13', grid), '0.975');
  assert.equal(evaluateCellValue('C14', grid), '129.4');
  assert.equal(evaluateCellValue('C15', grid), '1.96');
  assert.equal(evaluateCellValue('C16', grid), '%D0%9F%D1%80%D0%B8%D0%B2%D0%B5%D1%82%20%D0%BC%D0%B8%D1%80');
  assert.equal(evaluateCellValue('C17', grid), '4.2');
  assert.equal(evaluateCellValue('C18', grid), '96.98');
  assert.equal(evaluateCellValue('C19', grid), '5');
  assert.equal(evaluateCellValue('C20', grid), '42');
});

test('Open-source donor engines: HyperFormula 450+, SheetJS XLSX/ODS, and PptxGenJS PPTX', async () => {
  const { MERGED_EXCEL_FUNCTION_CATALOG } = await import('./formulaEngine');
  const { buildSpreadsheetBlob } = await import('./openXmlCodecs');
  const { buildProPptxBlob } = await import('./pptxDonorCodec');

  assert.ok(
    MERGED_EXCEL_FUNCTION_CATALOG.length >= 450,
    `Expected >= 450 merged formulas with HyperFormula, got ${MERGED_EXCEL_FUNCTION_CATALOG.length}`
  );

  // Live HyperFormula delegation tests (statistical distributions, date diffs, finance, regression)
  const hfGrid: Record<string, string> = {
    A1: '-1000',
    A2: '400',
    A3: '500',
    A4: '600',
    C1: '2',
    C2: '4',
    C3: '6',
    D1: '5',
    D2: '9',
    D3: '13',
    E1: '=SLOPE(D1:D3, C1:C3)',
    E2: '=RSQ(D1:D3, C1:C3)',
    E3: '=ROUND(EFFECT(0.12, 12), 4)',
    E4: '=ROUND(POISSON.DIST(2, 5, FALSE), 4)',
    E5: '=ROUND(BINOM.DIST(3, 5, 0.5, FALSE), 4)',
    E6: '=DATEDIF("2026-01-01", "2026-07-01", "M")',
    E7: '=ROUND(YEARFRAC("2026-01-01", "2026-07-01"), 2)',
    E8: '=LET(k, SLOPE(D1:D3, C1:C3), k * 10 + 5)',
  };

  assert.equal(evaluateCellValue('E1', hfGrid), '2');
  assert.equal(evaluateCellValue('E2', hfGrid), '1');
  assert.equal(evaluateCellValue('E3', hfGrid), '0.1268');
  assert.equal(evaluateCellValue('E4', hfGrid), '0.0842');
  assert.equal(evaluateCellValue('E5', hfGrid), '0.3125');
  assert.equal(evaluateCellValue('E6', hfGrid), '6');
  assert.equal(evaluateCellValue('E7', hfGrid), '0.5');
  assert.equal(evaluateCellValue('E8', hfGrid), '25');

  // SheetJS multi-sheet XLSX & ODS round-trip
  const sheets: ExcelSheetData[] = [
    {
      id: 'sh-1',
      name: 'Финплан',
      grid: { A1: 'Статья', B1: 'Сумма', A2: 'Rust Core', B2: '1200', A3: 'Итого', B3: '=SUM(B2:B2)' },
    },
    {
      id: 'sh-2',
      name: 'KPI',
      grid: { A1: 'Метрика', B1: 'Значение', A2: 'Охват', B2: '99.5' },
    },
  ];
  const xlsxBlob = await buildSpreadsheetBlob(sheets, 'xlsx');
  assert.ok(xlsxBlob.size > 1000, 'SheetJS XLSX blob should be non-empty');
  const roundTrippedXlsx = await parseXlsxBuffer(await xlsxBlob.arrayBuffer());
  assert.equal(roundTrippedXlsx.length, 2);
  assert.equal(roundTrippedXlsx[0].grid.B3, '=SUM(B2:B2)');
  assert.equal(roundTrippedXlsx[1].grid.A2, 'Охват');

  const odsBlob = await buildSpreadsheetBlob(sheets, 'ods');
  assert.ok(odsBlob.size > 1000, 'SheetJS ODS blob should be non-empty');
  const roundTrippedOds = await parseXlsxBuffer(await odsBlob.arrayBuffer());
  assert.equal(roundTrippedOds.length, 2);
  assert.equal(roundTrippedOds[0].name, 'Финплан');

  // PptxGenJS native PowerPoint export with table, chart, metrics, timeline
  const pptxBlob = await buildProPptxBlob(
    [
      { id: '1', title: 'OmniOffice Pro', subtitle: 'Rust + Open-Source Donors', body: '• Word\n• Excel\n• PowerPoint', layout: 'title' },
      { id: '2', title: 'Ключевые KPI', subtitle: 'Q4', body: '450+ | Формул HyperFormula\n10 | ИИ-инструментов\n3 | Модуля MS Office', layout: 'metrics' },
      { id: '3', title: 'Сравнение', subtitle: 'Таблица', body: 'Модуль | Движок | Формат\nWord | Mammoth + TipTap | .docx\nExcel | HyperFormula + SheetJS | .xlsx/.ods', layout: 'table' },
      { id: '4', title: 'График бюджета', subtitle: 'Тыс. руб.', body: 'Word | 120\nExcel | 260\nSlides | 140', layout: 'chart' },
      { id: '5', title: 'Скрытый черновик', subtitle: 'Skip', body: '• Черновик', layout: 'bullets', hidden: true },
    ],
    {
      title: 'OmniOffice Pro',
      footerText: 'OmniOffice Confidential',
      masterLogo: 'OMNI',
      showSlideNumbers: true,
    }
  );
  assert.ok(pptxBlob.size > 4000, `Expected PptxGenJS blob > 4000 bytes, got ${pptxBlob.size}`);
  const pptxBytes = new Uint8Array(await pptxBlob.arrayBuffer());
  assert.equal(pptxBytes[0], 0x50, 'PPTX should start with ZIP magic P');
  assert.equal(pptxBytes[1], 0x4b, 'PPTX should start with ZIP magic K');
});

test('6 new donor engines: pdf-lib native PDF + merge, diff Redline, marked/turndown MD, QRCode, and Mermaid extractor', async () => {
  const { buildNativePdfBlob, mergePdfBuffers } = await import('./pdfDonorEngine');
  const {
    computeWordRedlineDiff,
    generateQrCodeDataUrl,
    markdownToWordHtml,
    wordHtmlToMarkdown,
  } = await import('./wordDiffDonor');
  const { extractMermaidFromAnswer } = await import('../services/aiCopilotService');

  // 1. Word-level Redline Diff (jsdiff)
  const diffRes = computeWordRedlineDiff(
    'Договор поставки на сумму 100 тысяч рублей',
    'Договор поставки на сумму 150 тысяч рублей сроком 30 дней'
  );
  assert.ok(diffRes.removedWords >= 1, 'Should detect removed word (100)');
  assert.ok(diffRes.addedWords >= 4, 'Should detect added words (150 + сроком 30 дней)');
  assert.ok(diffRes.unchangedWords >= 5, 'Should preserve unchanged words');
  assert.ok(diffRes.parts.some((p) => p.added && p.value.includes('150')));
  assert.ok(diffRes.parts.some((p) => p.removed && p.value.includes('100')));

  // 2. Bidirectional Markdown <-> Rich Word HTML (marked + turndown)
  const html = markdownToWordHtml('# Отчёт OmniOffice\n\n**Ключевой** результат:\n\n- Пункт 1\n- Пункт 2');
  assert.ok(html.includes('<h1>Отчёт OmniOffice</h1>'));
  assert.ok(html.includes('<strong>Ключевой</strong>'));
  assert.ok(html.includes('<li>Пункт 1</li>'));

  const backMd = wordHtmlToMarkdown(html);
  assert.ok(backMd.includes('# Отчёт OmniOffice'));
  assert.ok(backMd.includes('**Ключевой**'));
  assert.ok(backMd.includes('Пункт 2'));

  // 3. QRCode PNG Data URL
  const qrUrl = await generateQrCodeDataUrl('https://omnioffice.app');
  assert.ok(qrUrl.startsWith('data:image/png;base64,'), 'QR code must be PNG data URL');
  assert.ok(qrUrl.length > 200, 'QR code PNG payload should be non-trivial');

  // 4. pdf-lib native A4 PDF creation + PDF Studio merge with watermark & page numbers
  const pdf1 = await buildNativePdfBlob({
    title: 'Документ 1 — OmniOffice',
    plainText: 'Первый документ для проверки нативного PDF-экспорта.',
    watermark: 'DRAFT',
  });
  const pdf2 = await buildNativePdfBlob({
    title: 'Документ 2 — OmniOffice',
    plainText: 'Второй документ для склейки в PDF-Студии.',
  });
  const pdf1Bytes = new Uint8Array(await pdf1.arrayBuffer());
  assert.equal(
    new TextDecoder().decode(pdf1Bytes.slice(0, 5)),
    '%PDF-',
    'Generated PDF must start with %PDF- signature'
  );

  const merged = await mergePdfBuffers([await pdf1.arrayBuffer(), await pdf2.arrayBuffer()], {
    watermark: 'CONFIDENTIAL',
    addPageNumbers: true,
  });
  assert.equal(merged.pageCount, 2, 'Merged PDF should combine both 1-page PDFs into 2 pages');
  const mergedBytes = new Uint8Array(await merged.blob.arrayBuffer());
  assert.equal(new TextDecoder().decode(mergedBytes.slice(0, 5)), '%PDF-');
  assert.ok(mergedBytes.length > pdf1Bytes.length, 'Merged PDF should be larger than single page');

  // 5. Mermaid SmartArt extractor from AI Copilot answer
  const mermaid = extractMermaidFromAnswer(
    'Вот схема процесса:\n```mermaid\nflowchart TD\n  A["Старт"] --> B["Готово"]\n```\nВставьте её в документ.'
  );
  assert.ok(mermaid && mermaid.includes('flowchart TD') && mermaid.includes('Старт'));
});

test('Wave 4 open-source donors: PapaParse, Handlebars Mail Merge ZIP, JsBarcode, simple-statistics ToolPak, Fuse.js, 16:9 Slides PDF & Mozilla PDF.js round-trip', async () => {
  const {
    parseCsvAuto,
    renderMailMergeDocument,
    buildMailMergeZipBlob,
    generateBarcodeDataUrl,
  } = await import('./mailMergeDonor');
  const {
    computeDescriptiveStats,
    computeLinearRegressionReport,
    fuzzySearchItems,
  } = await import('./excelStatsDonor');
  const { buildSlidesPdfBlob, extractPdfTextToWordHtml } = await import('./pdfReaderDonor');
  const { MERGED_EXCEL_FUNCTION_CATALOG } = await import('./formulaEngine');

  // 1. PapaParse auto-delimiter CSV (semicolon Russian Excel + comma)
  const csvRu = parseCsvAuto('Имя;Компания;Сумма\nИван Петров;ООО "Вектор";150000\nАнна Смирнова;АО Альфа;240000');
  assert.equal(csvRu.delimiter, ';');
  assert.equal(csvRu.headers.length, 3);
  assert.equal(csvRu.records.length, 2);
  assert.equal(csvRu.records[0]['Компания'], 'ООО "Вектор"');

  const csvEn = parseCsvAuto('Name,City\nAlex,Moscow\nOlga,Kazan');
  assert.equal(csvEn.delimiter, ',');
  assert.equal(csvEn.records[1].City, 'Kazan');

  // 2. Handlebars Mail Merge rendering + batch .docx ZIP archive
  const tpl = '<h1>Договор для {{Компания}}</h1><p>Уважаемый(ая) {{Имя}}, сумма {{Сумма}} ₽.</p>';
  const rendered = renderMailMergeDocument(tpl, csvRu.records[0]);
  assert.ok(rendered.includes('Иван Петров') && rendered.includes('150000'));

  const mergeZip = await buildMailMergeZipBlob('Договор', tpl, csvRu.records);
  assert.equal(mergeZip.count, 2);
  const zipBytes = new Uint8Array(await mergeZip.blob.arrayBuffer());
  assert.equal(zipBytes[0], 0x50, 'Mail Merge ZIP must start with PK magic P');
  assert.equal(zipBytes[1], 0x4b, 'Mail Merge ZIP must start with PK magic K');
  assert.ok(zipBytes.length > 2000, 'Batch DOCX ZIP archive should be non-trivial');

  // 3. JsBarcode generator
  const barcodeUrl = generateBarcodeDataUrl('OMNIOFFICE-2026', 'CODE128');
  assert.ok(
    barcodeUrl.startsWith('data:image/svg+xml') || barcodeUrl.startsWith('data:image/png'),
    'Barcode must be an image Data URL'
  );

  // 4. simple-statistics Analysis ToolPak (Descriptive Stats + Outliers + Linear Regression)
  const stats = computeDescriptiveStats([10, 12, 11, 13, 12, 95]);
  assert.equal(stats.count, 6);
  assert.equal(stats.min, 10);
  assert.equal(stats.max, 95);
  assert.equal(stats.median, 12);
  assert.ok(stats.stdDev > 30, 'StdDev should reflect large outlier');
  assert.ok(stats.iqr >= 1, 'IQR should be positive');
  assert.ok(
    stats.outliers.some((o) => o.value === 95),
    'Z-score outlier detector should flag 95'
  );

  const reg = computeLinearRegressionReport([1, 2, 3, 4], [5, 7, 9, 11]);
  assert.ok(reg !== null);
  assert.equal(reg.slope, 2);
  assert.equal(reg.intercept, 3);
  assert.equal(reg.rSquared, 1);
  assert.equal(reg.correlation, 1);
  assert.equal(reg.predictNext, 13);

  // 5. Fuse.js typo-tolerant fuzzy search over 450+ Excel formulas
  const fuzzyHits = fuzzySearchItems(
    MERGED_EXCEL_FUNCTION_CATALOG,
    'сумесли',
    ['name', 'ruAlias', 'signature', 'description'],
    0.42
  );
  assert.ok(
    fuzzyHits.some((fn) => fn.name === 'SUMIF' || fn.name === 'SUMIFS'),
    'Fuse.js should match SUMIF/SUMIFS for misspelled Russian query "сумесли"'
  );

  // 6. PowerPoint 16:9 native binary PDF export (pdf-lib) + Mozilla PDF.js text extraction round-trip
  const slidesPdf = await buildSlidesPdfBlob('OmniSlides Architecture', [
    { id: 's1', title: 'OmniSlides PDF Export', subtitle: '16:9 Vector Deck', body: 'Slide one content line.' },
    { id: 's2', title: 'Financial Forecast', subtitle: 'Quarter Q4', body: 'Revenue growth plus 28 percent.' },
  ]);
  const slidesPdfBuf = await slidesPdf.arrayBuffer();
  const slidesPdfBytes = new Uint8Array(slidesPdfBuf);
  assert.equal(new TextDecoder().decode(slidesPdfBytes.slice(0, 5)), '%PDF-');

  const extracted = await extractPdfTextToWordHtml(slidesPdfBuf, 'OmniSlides_Deck.pdf');
  assert.equal(extracted.pageCount, 2, 'PDF.js should detect 2 slides in generated 16:9 PDF');
  assert.ok(
    extracted.plainText.includes('OmniSlides PDF Export') &&
      extracted.plainText.includes('Financial Forecast'),
    `PDF.js extracted text should include both slide titles, got: ${extracted.plainText}`
  );
  assert.ok(extracted.richHtml.includes('<h1>OmniSlides_Deck</h1>'));
  assert.ok(extracted.richHtml.includes('<h2>Страница 2</h2>'));
});

test('Wave 5 open-source donors: Math.js CAS/Matrices/Units, js-yaml + fast-xml-parser grid round-trip, and DOMPurify HTML sanitizer', async () => {
  const { solveMathCasExpression, MATH_CAS_PRESETS } = await import('./mathCasDonor');
  const {
    parseStructuredDataToGrid,
    exportGridToYaml,
    exportGridToXml,
    sanitizeOfficeHtml,
  } = await import('./structuredDataDonor');

  // 1. Math.js CAS: 3x3 determinant, symbolic derivative + LaTeX, simplify, units, complex
  assert.ok(MATH_CAS_PRESETS.length >= 6);

  const detRes = solveMathCasExpression('det([[4, 2, 1], [0, 3, -1], [2, 1, 5]])', 'evaluate');
  assert.equal(detRes.ok, true);
  assert.equal(detRes.resultText, '54');

  const derivRes = solveMathCasExpression('3*x^3 - 5*x^2', 'derivative', 'x');
  assert.equal(derivRes.ok, true);
  assert.ok(derivRes.resultText.includes('9 * x ^ 2'), `Unexpected derivative: ${derivRes.resultText}`);
  assert.ok(derivRes.latex.includes('\\frac{d}{dx}'), `Expected LaTeX derivative, got: ${derivRes.latex}`);

  const simpRes = solveMathCasExpression('2*x + 3*x', 'simplify');
  assert.equal(simpRes.ok, true);
  assert.equal(simpRes.resultText, '5 * x');

  const unitRes = solveMathCasExpression('120 km/h to m/s', 'evaluate');
  assert.equal(unitRes.ok, true);
  assert.ok(unitRes.resultText.includes('33.333'), `Unexpected unit conversion: ${unitRes.resultText}`);

  const complexRes = solveMathCasExpression('(3 + 4i) * (2 - 5i)', 'evaluate');
  assert.equal(complexRes.ok, true);
  assert.equal(complexRes.resultText, '26 - 7i');

  // 2. js-yaml + fast-xml-parser structured grid round-trip with Cyrillic headers
  const sampleRecords = [
    { Статья: 'Серверы', План: '150000', Факт: '142000' },
    { Статья: 'Дизайн UX', План: '80000', Факт: '75000' },
  ];
  const yamlStr = exportGridToYaml('Бюджет', sampleRecords);
  assert.ok(yamlStr.includes('Серверы') && yamlStr.includes('142000'));
  const parsedYaml = parseStructuredDataToGrid(yamlStr, 'yaml');
  assert.equal(parsedYaml.rowCount, 2);
  assert.equal(parsedYaml.grid.A1, 'Статья');
  assert.equal(parsedYaml.grid.A2, 'Серверы');
  assert.equal(parsedYaml.grid.C3, '75000');

  const xmlStr = exportGridToXml('Бюджет', sampleRecords);
  assert.ok(xmlStr.startsWith('<?xml version="1.0"'));
  assert.ok(xmlStr.includes('<Статья>Серверы</Статья>'));
  const parsedXml = parseStructuredDataToGrid(xmlStr, 'xml');
  assert.equal(parsedXml.rowCount, 2);
  assert.equal(parsedXml.grid.A2, 'Серверы');
  assert.equal(parsedXml.grid.B3, '80000');

  // 3. Enterprise XSS sanitization (DOMPurify / safe Node fallback)
  const dirty =
    '<h1>Отчёт</h1><script>alert(1)</script><p><strong>Чистый</strong> текст</p><img src="x" onerror="alert(2)" /><a href="javascript:alert(3)">link</a>';
  const safe = sanitizeOfficeHtml(dirty);
  assert.ok(safe.includes('<h1>Отчёт</h1>'));
  assert.ok(safe.includes('<strong>Чистый</strong>'));
  assert.equal(safe.includes('<script>'), false);
  assert.equal(safe.includes('onerror='), false);
  assert.equal(safe.includes('javascript:'), false);
});

test('Wave 6 open-source donors & auto-updater: semver/asset validation, AlaSQL Power Query, Highlight.js, LZ-String, and Chroma.js WCAG', async () => {
  const {
    normalizeGitHubRepo,
    compareSemver,
    isNewerVersion,
    pickPlatformAsset,
  } = await import('../services/autoUpdateService');
  const {
    executeExcelSqlQuery,
    sqlResultToCellGrid,
    buildDefaultSqlPresets,
  } = await import('./sqlQueryDonor');
  const {
    renderHighlightedCodeBlockHtml,
    compressDocumentSnapshot,
    decompressDocumentSnapshot,
    analyzeSlideContrastAndPalette,
  } = await import('./wave6Donors');

  // 1. Auto-updater repo normalization, semver & safe GitHub asset picking
  assert.equal(normalizeGitHubRepo('owner/omnioffice'), 'owner/omnioffice');
  assert.equal(
    normalizeGitHubRepo('https://github.com/my-org/omni-office.git'),
    'my-org/omni-office'
  );
  assert.equal(normalizeGitHubRepo('invalid-repo'), null);
  assert.equal(normalizeGitHubRepo('https://evil.example/owner/repo'), null);

  assert.equal(compareSemver('1.2.0', '1.1.0'), 1);
  assert.equal(compareSemver('v1.1.0', '1.1.0'), 0);
  assert.equal(isNewerVersion('v1.1.1', '1.1.0'), true);
  assert.equal(isNewerVersion('1.0.9', '1.1.0'), false);

  const assets = [
    {
      name: 'OmniOffice-evil.exe',
      size: 1000,
      downloadUrl: 'https://evil.example/OmniOffice.exe',
      contentType: 'application/octet-stream',
    },
    {
      name: 'OmniOffice_1.2.0_x64-setup.exe',
      size: 2048000,
      downloadUrl: 'https://github.com/my-org/omni-office/releases/download/v1.2.0/OmniOffice.exe',
      contentType: 'application/octet-stream',
    },
    {
      name: 'OmniOffice-1.2.0.apk',
      size: 1024000,
      downloadUrl: 'https://github.com/my-org/omni-office/releases/download/v1.2.0/OmniOffice.apk',
      contentType: 'application/vnd.android.package-archive',
    },
  ];
  assert.equal(pickPlatformAsset(assets, 'windows')?.name, 'OmniOffice_1.2.0_x64-setup.exe');
  assert.equal(pickPlatformAsset(assets, 'android')?.name, 'OmniOffice-1.2.0.apk');

  // 2. AlaSQL read-only Power Query over Excel rows with Russian headers
  const sheetRows = [
    { Модуль: 'Word', Категория: 'Ядро', Сумма: '120' },
    { Модуль: 'Excel', Категория: 'Ядро', Сумма: '280' },
    { Модуль: 'Slides', Категория: 'UI', Сумма: '150' },
  ];
  const aggRes = executeExcelSqlQuery(
    'SELECT [Категория], SUM([Сумма]) AS [Итого] FROM sheet GROUP BY [Категория] ORDER BY [Итого] DESC',
    sheetRows
  );
  assert.equal(aggRes.ok, true, aggRes.error);
  assert.equal(aggRes.rowCount, 2);
  assert.equal(aggRes.rows[0]['Категория'], 'Ядро');
  assert.equal(aggRes.rows[0]['Итого'], 400);

  const gridOut = sqlResultToCellGrid(aggRes);
  assert.equal(gridOut.A1, 'Категория');
  assert.equal(gridOut.B2, '400');

  const blocked = executeExcelSqlQuery('DROP TABLE users', sheetRows);
  assert.equal(blocked.ok, false);

  const presets = buildDefaultSqlPresets(['Модуль', 'Категория', 'Сумма', 'Факт']);
  assert.ok(presets.length >= 4);

  // 3. Highlight.js syntax-highlighted code block + XSS safety
  const codeHtml = renderHighlightedCodeBlockHtml(
    'fn main() { let x = 42; }\n<script>alert(1)</script>',
    'rust'
  );
  assert.ok(codeHtml.includes('hljs'), `Expected hljs class, got: ${codeHtml}`);
  assert.equal(codeHtml.includes('<script>'), false);

  // 4. LZ-String lossless snapshot compression round-trip
  const largeDoc = JSON.stringify({ title: 'OmniOffice Wave 6', body: 'Строка данных. '.repeat(120) });
  const packed = compressDocumentSnapshot(largeDoc);
  assert.ok(packed.compressedBytes < packed.originalBytes, 'Expected compressed output to be smaller');
  assert.ok(packed.ratioPercent > 20, `Expected meaningful compression ratio, got ${packed.ratioPercent}%`);
  assert.equal(decompressDocumentSnapshot(packed.payload), largeDoc);

  // 5. Chroma.js WCAG AA/AAA contrast audit & LCH harmonious palette
  const contrast = analyzeSlideContrastAndPalette('#185ABD', '#FFFFFF');
  assert.ok(contrast.ratio > 4.5, `Expected WCAG ratio > 4.5, got ${contrast.ratio}`);
  assert.ok(contrast.level === 'AA' || contrast.level === 'AAA');
  assert.equal(contrast.palette.length, 4);
  assert.ok(contrast.palette.every((hex) => /^#[0-9a-fA-F]{6}$/.test(hex)));
});

