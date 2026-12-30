import { colIndexToLetter, parseCellRef, type CellGrid, type NamedRangesMap } from './formulaEngine';
import type { SlideDocumentItem } from './openXmlCodecs';

// ============================================================================
// WORD PRO FEATURES (1..7)
// ============================================================================

export interface TocBuildResult {
  html: string;
  headingsCount: number;
  tocItems: Array<{ level: 1 | 2 | 3; numberLabel: string; text: string }>;
}

/**
 * Feature 1: Auto-numbers headings (1., 1.1., 1.1.1.) and prepends/updates a clean TOC block.
 */
export function numberHeadingsAndBuildToc(rawHtml: string): TocBuildResult {
  const withoutOldToc = rawHtml.replace(
    /<div[^>]*data-omni-toc="1"[^>]*>[\s\S]*?<\/div>/gi,
    ''
  );
  let h1 = 0;
  let h2 = 0;
  let h3 = 0;
  const tocItems: Array<{ level: 1 | 2 | 3; numberLabel: string; text: string }> = [];

  const numberedHtml = withoutOldToc.replace(
    /<(h[1-3])([^>]*)>([\s\S]*?)<\/\1>/gi,
    (_full, tag: string, attrs: string, innerHtml: string) => {
      const level = Number(tag.slice(1)) as 1 | 2 | 3;
      const plain = innerHtml
        .replace(/<[^>]+>/g, '')
        .replace(/^\d+(?:\.\d+)*\.?\s+/, '')
        .trim();
      if (!plain) return `<${tag}${attrs}>${innerHtml}</${tag}>`;

      if (level === 1) {
        h1 += 1;
        h2 = 0;
        h3 = 0;
      } else if (level === 2) {
        if (h1 === 0) h1 = 1;
        h2 += 1;
        h3 = 0;
      } else {
        if (h1 === 0) h1 = 1;
        if (h2 === 0) h2 = 1;
        h3 += 1;
      }

      const numberLabel =
        level === 1 ? `${h1}.` : level === 2 ? `${h1}.${h2}.` : `${h1}.${h2}.${h3}.`;
      tocItems.push({ level, numberLabel, text: plain });
      return `<${tag}${attrs}>${numberLabel} ${plain}</${tag}>`;
    }
  );

  if (tocItems.length === 0) {
    return { html: withoutOldToc, headingsCount: 0, tocItems: [] };
  }

  const tocList = tocItems
    .map((item) => {
      const indent = item.level === 1 ? '0px' : item.level === 2 ? '16px' : '32px';
      return `<li style="margin-left:${indent}"><strong>${item.numberLabel}</strong> ${item.text}</li>`;
    })
    .join('');

  const tocBlock = `<div data-omni-toc="1"><h2>Содержание</h2><ul>${tocList}</ul><hr/></div>`;
  return {
    html: `${tocBlock}${numberedHtml}`,
    headingsCount: tocItems.length,
    tocItems,
  };
}

// Feature 2: Russian Number-to-Words + Invoice Builder with VAT
const UNITS_M = ['', 'один', 'два', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять'];
const UNITS_F = ['', 'одна', 'две', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять'];
const TEENS = [
  'десять',
  'одиннадцать',
  'двенадцать',
  'тринадцать',
  'четырнадцать',
  'пятнадцать',
  'шестнадцать',
  'семнадцать',
  'восемнадцать',
  'девятнадцать',
];
const TENS = [
  '',
  '',
  'двадцать',
  'тридцать',
  'сорок',
  'пятьдесят',
  'шестьдесят',
  'семьдесят',
  'восемьдесят',
  'девяносто',
];
const HUNDREDS = [
  '',
  'сто',
  'двести',
  'триста',
  'четыреста',
  'пятьсот',
  'шестьсот',
  'семьсот',
  'восемьсот',
  'девятьсот',
];

function morphRussian(n: number, one: string, few: string, many: string): string {
  const mod100 = Math.abs(n) % 100;
  const mod10 = mod100 % 10;
  if (mod100 >= 11 && mod100 <= 19) return many;
  if (mod10 === 1) return one;
  if (mod10 >= 2 && mod10 <= 4) return few;
  return many;
}

function triadToWords(num: number, feminine: boolean): string {
  const h = Math.floor(num / 100);
  const t = Math.floor((num % 100) / 10);
  const u = num % 10;
  const out: string[] = [];
  if (h > 0) out.push(HUNDREDS[h]);
  if (t === 1) {
    out.push(TEENS[u]);
  } else {
    if (t >= 2) out.push(TENS[t]);
    if (u > 0) out.push((feminine ? UNITS_F : UNITS_M)[u]);
  }
  return out.join(' ');
}

export function numberToRussianWords(amount: number): string {
  const safe = Number.isFinite(amount) && amount >= 0 ? Math.min(amount, 999_999_999_999.99) : 0;
  const totalKopecks = Math.round(safe * 100);
  const rubles = Math.floor(totalKopecks / 100);
  const kopecks = totalKopecks % 100;

  let rubWords = 'ноль';
  if (rubles > 0) {
    const scales: Array<{ div: number; fem: boolean; forms: [string, string, string] }> = [
      { div: 1_000_000_000, fem: false, forms: ['миллиард', 'миллиарда', 'миллиардов'] },
      { div: 1_000_000, fem: false, forms: ['миллион', 'миллиона', 'миллионов'] },
      { div: 1_000, fem: true, forms: ['тысяча', 'тысячи', 'тысяч'] },
      { div: 1, fem: false, forms: ['', '', ''] },
    ];
    const parts: string[] = [];
    let rem = rubles;
    for (const sc of scales) {
      const triad = Math.floor(rem / sc.div);
      rem %= sc.div;
      if (triad > 0) {
        parts.push(triadToWords(triad, sc.fem));
        if (sc.forms[0]) {
          parts.push(morphRussian(triad, sc.forms[0], sc.forms[1], sc.forms[2]));
        }
      }
    }
    rubWords = parts.join(' ').trim();
  }

  const rubCurrency = morphRussian(rubles, 'рубль', 'рубля', 'рублей');
  const kopCurrency = morphRussian(kopecks, 'копейка', 'копейки', 'копеек');
  const capitalized = rubWords.charAt(0).toUpperCase() + rubWords.slice(1);
  return `${capitalized} ${rubCurrency} ${String(kopecks).padStart(2, '0')} ${kopCurrency}`;
}

export interface InvoiceItemInput {
  name: string;
  qty: number;
  unit: string;
  price: number;
}

export interface RussianInvoiceInput {
  invoiceNumber: string;
  dateStr: string;
  supplier: string;
  customer: string;
  vatRate: 0 | 10 | 20;
  vatMode: 'included' | 'on_top';
  items: InvoiceItemInput[];
}

export function buildRussianInvoiceHtml(input: RussianInvoiceInput): {
  html: string;
  subtotal: number;
  vatAmount: number;
  total: number;
  amountInWords: string;
} {
  const esc = (s: string) =>
    String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  let baseSum = 0;
  const rowsHtml = input.items
    .map((item, idx) => {
      const qty = Math.max(0, Number(item.qty) || 0);
      const price = Math.max(0, Number(item.price) || 0);
      const rowTotal = Math.round(qty * price * 100) / 100;
      baseSum += rowTotal;
      return `<tr><td>${idx + 1}</td><td>${esc(item.name)}</td><td>${qty}</td><td>${esc(item.unit || 'шт.')}</td><td>${price.toLocaleString('ru-RU', { minimumFractionDigits: 2 })} ₽</td><td><strong>${rowTotal.toLocaleString('ru-RU', { minimumFractionDigits: 2 })} ₽</strong></td></tr>`;
    })
    .join('');

  let vatAmount = 0;
  let total = baseSum;
  if (input.vatRate > 0) {
    if (input.vatMode === 'included') {
      vatAmount = Math.round(((baseSum * input.vatRate) / (100 + input.vatRate)) * 100) / 100;
      total = baseSum;
    } else {
      vatAmount = Math.round(baseSum * (input.vatRate / 100) * 100) / 100;
      total = Math.round((baseSum + vatAmount) * 100) / 100;
    }
  }
  const amountInWords = numberToRussianWords(total);
  const vatLine =
    input.vatRate === 0
      ? 'Без НДС'
      : input.vatMode === 'included'
        ? `В том числе НДС ${input.vatRate}%: ${vatAmount.toLocaleString('ru-RU', { minimumFractionDigits: 2 })} ₽`
        : `НДС ${input.vatRate}% (сверх): ${vatAmount.toLocaleString('ru-RU', { minimumFractionDigits: 2 })} ₽`;

  const html = `<h2>Счёт на оплату № ${esc(input.invoiceNumber)} от ${esc(input.dateStr)}</h2><p><strong>Поставщик:</strong> ${esc(input.supplier)}</p><p><strong>Покупатель:</strong> ${esc(input.customer)}</p><table><tbody><tr><th>№</th><th>Наименование работ / услуг</th><th>Кол-во</th><th>Ед.</th><th>Цена</th><th>Сумма</th></tr>${rowsHtml}</tbody></table><p><strong>${vatLine}</strong></p><p><strong>Всего к оплате: ${total.toLocaleString('ru-RU', { minimumFractionDigits: 2 })} ₽</strong></p><p><em>Всего наименований ${input.items.length}, на сумму: ${amountInWords}.</em></p><p>Руководитель ___________________ &nbsp;&nbsp;&nbsp; Бухгалтер ___________________</p>`;

  return { html, subtotal: baseSum, vatAmount, total, amountInWords };
}

// Feature 3: Document Template Variables Substitution
export function extractTemplateVariables(html: string): string[] {
  const found = new Set<string>();
  const re = /\{\{([^{}]+)\}\}/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(html)) !== null) {
    const key = m[1].trim();
    if (key) found.add(key);
  }
  return Array.from(found);
}

export function replaceDocumentVariables(
  html: string,
  vars: Record<string, string>
): { html: string; replacedCount: number } {
  let replacedCount = 0;
  const parts = html.split(/(<[^>]+>)/g);
  const next = parts
    .map((part) => {
      if (part.startsWith('<') && part.endsWith('>')) return part;
      return part.replace(/\{\{([^{}]+)\}\}/g, (full, rawKey: string) => {
        const key = rawKey.trim();
        if (Object.prototype.hasOwnProperty.call(vars, key) && vars[key].trim() !== '') {
          replacedCount += 1;
          return vars[key];
        }
        return full;
      });
    })
    .join('');

  return { html: next, replacedCount };
}

// Feature 4: Smart Russian Typography (tag-safe)
export function applySmartRussianTypography(html: string): { html: string; changes: number } {
  let changes = 0;
  const parts = html.split(/(<[^>]+>)/g);
  const next = parts
    .map((part) => {
      if (part.startsWith('<') && part.endsWith('>')) return part;
      let s = part;
      const before = s;
      // Straight quotes to Russian guillemets
      s = s.replace(/(^|[\s(>])"([^"\n]+)"/g, '$1«$2»');
      // Hyphen flanked by spaces to em-dash
      s = s.replace(/(\s)-(\s)/g, '$1—$2');
      // Ensure space before ₽/% after digit if missing or double space
      s = s.replace(/(\d)\s+([₽%])/g, '$1\u00A0$2');
      // Replace 3+ dots with ellipsis
      s = s.replace(/\.{3}/g, '…');
      // Collapse multiple ASCII spaces
      s = s.replace(/ {2,}/g, ' ');
      if (s !== before) changes += 1;
      return s;
    })
    .join('');
  return { html: next, changes };
}

// Feature 5: Offline PII / NDA Redactor
export interface PiiRedactionStats {
  phones: number;
  emails: number;
  cards: number;
  innOrSnils: number;
  total: number;
}

export function redactPiiLocal(htmlOrText: string): { output: string; stats: PiiRedactionStats } {
  const stats: PiiRedactionStats = { phones: 0, emails: 0, cards: 0, innOrSnils: 0, total: 0 };
  const parts = htmlOrText.split(/(<[^>]+>)/g);
  const output = parts
    .map((part) => {
      if (part.startsWith('<') && part.endsWith('>')) return part;
      let s = part;
      s = s.replace(/\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi, () => {
        stats.emails += 1;
        return '[EMAIL_СКРЫТ]';
      });
      s = s.replace(/(?:\+7|8)[\s(-]*\d{3}[\s)-]*\d{3}[\s-]*\d{2}[\s-]*\d{2}\b/g, () => {
        stats.phones += 1;
        return '[ТЕЛЕФОН_СКРЫТ]';
      });
      s = s.replace(/\b(?:\d{4}[-\s]?){3}\d{4}\b/g, () => {
        stats.cards += 1;
        return '[КАРТА_СКРЫТА]';
      });
      s = s.replace(/\b\d{3}-\d{3}-\d{3}[\s-]?\d{2}\b/g, () => {
        stats.innOrSnils += 1;
        return '[СНИЛС_СКРЫТ]';
      });
      s = s.replace(/(?<![A-Za-zА-Яа-яЁё0-9])ИНН[:\s№]*\d{10,12}\b/gi, () => {
        stats.innOrSnils += 1;
        return 'ИНН [СКРЫТ]';
      });
      return s;
    })
    .join('');

  stats.total = stats.phones + stats.emails + stats.cards + stats.innOrSnils;
  return { output, stats };
}

// Feature 6: Snapshot Diff Comparison
export interface DiffLineItem {
  kind: 'same' | 'added' | 'removed';
  text: string;
}

export function compareSnapshotsDiff(
  oldText: string,
  newText: string
): { lines: DiffLineItem[]; added: number; removed: number; unchanged: number } {
  const oldLines = oldText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const newLines = newText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const oldSet = new Set(oldLines);
  const newSet = new Set(newLines);
  const result: DiffLineItem[] = [];
  let added = 0;
  let removed = 0;
  let unchanged = 0;

  for (const l of oldLines) {
    if (!newSet.has(l)) {
      result.push({ kind: 'removed', text: l });
      removed += 1;
    }
  }
  for (const l of newLines) {
    if (oldSet.has(l)) {
      result.push({ kind: 'same', text: l });
      unchanged += 1;
    } else {
      result.push({ kind: 'added', text: l });
      added += 1;
    }
  }

  return { lines: result, added, removed, unchanged };
}

// Feature 7: Pomodoro & Typing Speed Helpers
export function formatPomodoroClock(secondsRemaining: number): string {
  const s = Math.max(0, Math.floor(secondsRemaining));
  const m = Math.floor(s / 60);
  const rem = s % 60;
  return `${String(m).padStart(2, '0')}:${String(rem).padStart(2, '0')}`;
}

export function computeTypingSpeedCpm(charsDelta: number, elapsedSeconds: number): number {
  if (charsDelta <= 0 || elapsedSeconds <= 1) return 0;
  return Math.round((charsDelta / elapsedSeconds) * 60);
}

// ============================================================================
// EXCEL PRO FEATURES (8..14)
// ============================================================================

// Feature 8: Loan Annuity & Break-Even Sheet Generators with live HyperFormula formulas
export function buildLoanAnnuitySchedule(
  principal: number,
  annualRatePct: number,
  months: number
): string[][] {
  const safePrincipal = Math.max(1000, Math.round(principal));
  const safeMonths = Math.max(1, Math.min(120, Math.round(months)));
  const monthlyRate = Math.max(0, annualRatePct) / 100 / 12;

  const rows: string[][] = [
    ['Месяц', 'Остаток на начало', 'Платёж (PMT)', 'Проценты', 'Тело долга', 'Остаток на конец'],
  ];

  const monthlyPayment =
    monthlyRate === 0
      ? safePrincipal / safeMonths
      : (safePrincipal * monthlyRate) / (1 - Math.pow(1 + monthlyRate, -safeMonths));

  let balance = safePrincipal;
  for (let m = 1; m <= safeMonths; m += 1) {
    const r = m + 1;
    const interest = balance * monthlyRate;
    const body = monthlyPayment - interest;
    const endBal = Math.max(0, balance - body);

    rows.push([
      String(m),
      m === 1 ? String(safePrincipal) : `=F${r - 1}`,
      `=ROUND(${monthlyPayment.toFixed(2)}, 2)`,
      `=ROUND(B${r}*${monthlyRate.toFixed(6)}, 2)`,
      `=ROUND(C${r}-D${r}, 2)`,
      `=MAX(0, ROUND(B${r}-E${r}, 2))`,
    ]);
    balance = endBal;
  }

  const lastRow = safeMonths + 1;
  rows.push([
    'ИТОГО',
    '',
    `=SUM(C2:C${lastRow})`,
    `=SUM(D2:D${lastRow})`,
    `=SUM(E2:E${lastRow})`,
    `=F${lastRow}`,
  ]);

  return rows;
}

export function buildMarginBreakEvenSheet(
  unitPrice: number,
  variableCost: number,
  fixedCosts: number
): string[][] {
  const price = Math.max(1, unitPrice);
  const vc = Math.max(0, variableCost);
  const fc = Math.max(0, fixedCosts);
  const marginPerUnit = price - vc;
  const breakEvenUnits = marginPerUnit > 0 ? Math.ceil(fc / marginPerUnit) : 0;
  const step = Math.max(10, Math.ceil((breakEvenUnits || 100) / 4));

  const rows: string[][] = [
    ['Объём (шт.)', 'Цена ед.', 'Выручка', 'Переменные затраты', 'Постоянные затраты', 'Прибыль / Убыток'],
  ];
  for (let i = 0; i < 8; i += 1) {
    const qty = i * step;
    const r = i + 2;
    rows.push([
      String(qty),
      String(price),
      `=A${r}*B${r}`,
      `=A${r}*${vc}`,
      String(fc),
      `=C${r}-D${r}-E${r}`,
    ]);
  }
  return rows;
}

// Feature 9: Synthetic Russian B2B Dataset Generator
export function generateSyntheticBusinessDataset(rowsCount = 30): string[][] {
  const count = Math.max(5, Math.min(200, Math.round(rowsCount)));
  const regions = ['Москва', 'Санкт-Петербург', 'Екатеринбург', 'Казань', 'Новосибирск'];
  const managers = ['Иванов А.', 'Петрова Е.', 'Смирнов Д.', 'Кузнецова О.', 'Волков И.'];
  const segments = ['Enterprise', 'SMB', 'Госсектор', 'Ритейл'];

  const rows: string[][] = [
    ['Дата', 'Регион', 'Менеджер', 'Сегмент', 'План (₽)', 'Факт (₽)', 'Маржа (%)', 'Статус'],
  ];

  for (let i = 0; i < count; i += 1) {
    const day = String((i % 28) + 1).padStart(2, '0');
    const month = String((i % 6) + 1).padStart(2, '0');
    const region = regions[i % regions.length];
    const manager = managers[(i * 2 + 1) % managers.length];
    const segment = segments[(i * 3) % segments.length];
    const plan = 150000 + ((i * 37000) % 450000);
    const varianceFactor = 0.84 + ((i * 13) % 34) / 100;
    const actual = Math.round((plan * varianceFactor) / 100) * 100;
    const margin = 18 + ((i * 7) % 24);
    const r = i + 2;

    rows.push([
      `2026-${month}-${day}`,
      region,
      manager,
      segment,
      String(plan),
      String(actual),
      String(margin),
      `=IF(F${r}>=E${r}, "План выполнен", "Ниже плана")`,
    ]);
  }
  return rows;
}

// Feature 10: Formula Health Auditor + IFERROR wrapper
export interface ExcelHealthIssue {
  cell: string;
  severity: 'error' | 'warning';
  kind: 'formula-error' | 'space-number' | 'missing-iferror';
  message: string;
  rawValue: string;
}

export function wrapFormulaWithIferror(formula: string, fallbackValue = '0'): string {
  const trimmed = formula.trim();
  if (!trimmed.startsWith('=')) return trimmed;
  if (/^=IFERROR\s*\(/i.test(trimmed)) return trimmed;
  return `=IFERROR(${trimmed.slice(1)}, ${fallbackValue})`;
}

export function auditExcelSheetHealth(
  grid: CellGrid,
  evaluateFn: (cellRef: string, g: CellGrid, visited: Set<string>, nr?: NamedRangesMap) => string,
  namedRanges?: NamedRangesMap
): { issues: ExcelHealthIssue[]; formulaCount: number; errorCount: number } {
  const issues: ExcelHealthIssue[] = [];
  let formulaCount = 0;
  let errorCount = 0;

  for (const [cell, raw] of Object.entries(grid)) {
    const valStr = String(raw || '');
    if (valStr.startsWith('=')) {
      formulaCount += 1;
      const evaluated = evaluateFn(cell, grid, new Set(), namedRanges);
      if (/^#(DIV\/0|REF|NAME|VALUE|NUM|N\/A|CYCLE|ERR)!?/i.test(evaluated)) {
        errorCount += 1;
        issues.push({
          cell,
          severity: 'error',
          kind: 'formula-error',
          message: `Ошибка вычисления ${evaluated} в формуле ${valStr}`,
          rawValue: valStr,
        });
      } else if (/\/\s*[A-Z]{1,3}\d+/i.test(valStr) && !/^=IFERROR/i.test(valStr)) {
        issues.push({
          cell,
          severity: 'warning',
          kind: 'missing-iferror',
          message: 'Деление на ячейку без защиты IFERROR(..., 0)',
          rawValue: valStr,
        });
      }
    } else if (/^\d[\d\s\u00A0]{2,}\d$/.test(valStr.trim())) {
      issues.push({
        cell,
        severity: 'warning',
        kind: 'space-number',
        message: 'Число с пробелами хранится как текст — формулы его не просуммируют',
        rawValue: valStr,
      });
    }
  }

  return { issues, formulaCount, errorCount };
}

// Feature 11: Batch Case / Trim Cleanup
export type GridTransformMode = 'trim' | 'upper' | 'lower' | 'title' | 'clean-numbers';

export function transformGridCaseOrTrim(
  grid: CellGrid,
  mode: GridTransformMode
): { nextGrid: CellGrid; changedCount: number } {
  const nextGrid: CellGrid = {};
  let changedCount = 0;

  for (const [cell, raw] of Object.entries(grid)) {
    const str = String(raw ?? '');
    if (str.startsWith('=')) {
      nextGrid[cell] = str;
      continue;
    }
    let next = str;
    if (mode === 'trim') {
      next = str.trim().replace(/\s+/g, ' ');
    } else if (mode === 'upper') {
      next = str.toUpperCase();
    } else if (mode === 'lower') {
      next = str.toLowerCase();
    } else if (mode === 'title') {
      next = str
        .toLowerCase()
        .replace(/(^|\s)([a-zа-яё])/gi, (m) => m.toUpperCase());
    } else if (mode === 'clean-numbers') {
      if (/^[\s\u00A0\d.,₽$€%-]+$/.test(str) && /\d/.test(str)) {
        const cleaned = str.replace(/[\s\u00A0₽$€%]/g, '').replace(',', '.');
        if (!Number.isNaN(Number(cleaned))) {
          next = String(Number(cleaned));
        }
      }
    }
    if (next !== str) changedCount += 1;
    nextGrid[cell] = next;
  }

  return { nextGrid, changedCount };
}

// Feature 12: RegEx Find & Replace in Excel Grid
export function regexFindReplaceGrid(
  grid: CellGrid,
  pattern: string,
  replacement: string,
  options?: { caseSensitive?: boolean; includeFormulas?: boolean }
): { nextGrid: CellGrid; replacedCount: number } {
  if (!pattern) return { nextGrid: { ...grid }, replacedCount: 0 };
  const flags = options?.caseSensitive ? 'g' : 'gi';
  const re = new RegExp(pattern, flags);
  const nextGrid: CellGrid = {};
  let replacedCount = 0;

  for (const [cell, raw] of Object.entries(grid)) {
    const str = String(raw ?? '');
    if (str.startsWith('=') && !options?.includeFormulas) {
      nextGrid[cell] = str;
      continue;
    }
    const next = str.replace(re, () => {
      replacedCount += 1;
      return replacement;
    });
    nextGrid[cell] = next;
  }

  return { nextGrid, replacedCount };
}

// Feature 13: ABC Analysis Sheet Generator (A <= 80%, B <= 95%, C > 95%)
export function computeAbcAnalysisSheet(
  records: Array<Record<string, string>>,
  labelCol: string,
  valueCol: string
): string[][] {
  const agg = new Map<string, number>();
  for (const rec of records) {
    const label = String(rec[labelCol] || '').trim();
    if (!label || /^итого$/i.test(label)) continue;
    const rawNum = String(rec[valueCol] || '').replace(/[\s\u00A0₽$€%]/g, '').replace(',', '.');
    const num = Number(rawNum);
    if (!Number.isFinite(num) || num <= 0) continue;
    agg.set(label, (agg.get(label) || 0) + num);
  }

  const sorted = Array.from(agg.entries()).sort((a, b) => b[1] - a[1]);
  const total = sorted.reduce((acc, [, v]) => acc + v, 0);
  if (sorted.length === 0 || total <= 0) {
    return [['Позиция', 'Сумма', 'Доля (%)', 'Накопл. (%)', 'Группа ABC']];
  }

  const rows: string[][] = [['Позиция', 'Сумма', 'Доля (%)', 'Накопл. (%)', 'Группа ABC']];
  let cumulative = 0;
  for (const [label, val] of sorted) {
    const share = (val / total) * 100;
    cumulative += share;
    const group = cumulative <= 80.01 ? 'A' : cumulative <= 95.01 ? 'B' : 'C';
    rows.push([
      label,
      String(Math.round(val * 100) / 100),
      share.toFixed(1),
      cumulative.toFixed(1),
      group,
    ]);
  }
  return rows;
}

// Feature 14: Parse HTML <table> or Markdown table into clean 2D grid
export function parseHtmlOrMarkdownTableToGrid(raw: string): string[][] {
  const trimmed = raw.trim();
  if (!trimmed) return [];

  if (/<tr\b/i.test(trimmed)) {
    const rowMatches = Array.from(trimmed.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi));
    const rows: string[][] = [];
    for (const rm of rowMatches) {
      const cells = Array.from(rm[1].matchAll(/<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi)).map((cm) =>
        cm[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim()
      );
      if (cells.length > 0) rows.push(cells);
    }
    return rows;
  }

  const lines = trimmed.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const rows: string[][] = [];
  for (const line of lines) {
    if (!line.includes('|')) continue;
    const stripped = line.replace(/^\|/, '').replace(/\|$/, '');
    const cells = stripped.split('|').map((c) => c.trim());
    if (cells.every((c) => /^:?-{2,}:?$/.test(c) || c === '')) continue;
    if (cells.length > 0) rows.push(cells);
  }
  return rows;
}

// Helper for extracting active grid bounds
export function getActiveGridBounds(grid: CellGrid): { maxRow: number; maxCol: number } {
  let maxRow = 1;
  let maxCol = 1;
  for (const ref of Object.keys(grid)) {
    const parsed = parseCellRef(ref);
    if (parsed) {
      maxRow = Math.max(maxRow, parsed.row);
      maxCol = Math.max(maxCol, parsed.col + 1);
    }
  }
  return { maxRow, maxCol };
}

export function rowsToCellGrid(rows: string[][]): CellGrid {
  const next: CellGrid = {};
  rows.forEach((row, rIdx) => {
    row.forEach((val, cIdx) => {
      if (val !== '') {
        next[`${colIndexToLetter(cIdx)}${rIdx + 1}`] = val;
      }
    });
  });
  return next;
}

// ============================================================================
// SLIDES & WORKSPACE PRO FEATURES (15..20)
// ============================================================================

// Feature 15: Slide Deck Linter
export interface SlideLintReportItem {
  index: number;
  title: string;
  wordCount: number;
  issues: string[];
  status: 'ok' | 'warn';
}

export function lintSlideDeck(slides: SlideDocumentItem[]): {
  score: number;
  items: SlideLintReportItem[];
} {
  if (slides.length === 0) return { score: 0, items: [] };
  let penalty = 0;
  const items: SlideLintReportItem[] = slides.map((s, idx) => {
    const issues: string[] = [];
    const words = `${s.title || ''} ${s.subtitle || ''} ${s.body || ''}`
      .trim()
      .split(/\s+/)
      .filter(Boolean).length;

    if (!s.title?.trim()) {
      issues.push('Отсутствует заголовок слайда');
      penalty += 15;
    } else if (s.title.trim().length > 68) {
      issues.push(`Слишком длинный заголовок (${s.title.trim().length} симв., лучше ≤ 65)`);
      penalty += 8;
    }
    if (words > 65) {
      issues.push(`Перегружен текстом (${words} слов — рекомендуем ≤ 60 слов на слайд)`);
      penalty += 12;
    }
    if (!s.notes?.trim()) {
      issues.push('Нет заметок докладчика (Speaker Notes)');
      penalty += 5;
    }
    const bullets = (s.body || '').split(/\r?\n/).filter((l) => l.trim().length > 0);
    if (bullets.length > 7 && s.layout !== 'table') {
      issues.push(`Слишком много строк (${bullets.length} — разбейте на 2 слайда)`);
      penalty += 8;
    }
    return {
      index: idx,
      title: s.title || `Слайд ${idx + 1}`,
      wordCount: words,
      issues,
      status: issues.length === 0 ? 'ok' : 'warn',
    };
  });

  const score = Math.max(15, Math.min(100, 100 - Math.round(penalty / Math.max(1, slides.length * 0.5))));
  return { score, items };
}

// Feature 16: Presenter Handout HTML Builder (Slides -> Printable Word Doc)
export function buildPresenterHandoutHtml(
  deckTitle: string,
  slides: SlideDocumentItem[]
): string {
  const esc = (s: string) =>
    String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const cards = slides
    .map((s, idx) => {
      const bodyLines = (s.body || '')
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean)
        .map((l) => `<li>${esc(l.replace(/^[•*-]\s*/, ''))}</li>`)
        .join('');
      return `<h2>Слайд ${idx + 1}. ${esc(s.title)}</h2>${s.subtitle ? `<p><em>${esc(s.subtitle)}</em></p>` : ''}<ul>${bodyLines || '<li>Без тезисов</li>'}</ul>${s.notes ? `<p><strong>Заметки докладчика:</strong> ${esc(s.notes)}</p>` : ''}<hr/>`;
    })
    .join('');

  return `<h1>Раздаточный материал: ${esc(deckTitle)}</h1><p>Слайдов: ${slides.length} · Сформировано в OmniOffice</p><hr/>${cards}`;
}

// Feature 17: 2x2 Strategic Matrix Slide Builder (BCG / Eisenhower / Risk)
export function buildMatrix2x2Slide(params: {
  title: string;
  subtitle?: string;
  q1: string;
  q2: string;
  q3: string;
  q4: string;
}): SlideDocumentItem {
  return {
    id: `matrix-${Date.now()}`,
    title: params.title.trim() || 'Матрица 2×2',
    subtitle: params.subtitle?.trim() || 'Стратегическая приоритизация (4 квадранта)',
    body: [
      `1. Высокий эффект / Быстро: ${params.q1.trim()}`,
      `2. Высокий эффект / Долго: ${params.q2.trim()}`,
      `3. Низкий эффект / Быстро: ${params.q3.trim()}`,
      `4. Низкий эффект / Долго: ${params.q4.trim()}`,
    ].join('\n'),
    notes: 'Матрица 2×2 для обсуждения приоритетов и распределения ресурсов.',
    layout: 'two-col',
    transition: 'fade',
  };
}

// Feature 18: vCard 3.0 & UTM Link Builders
export function buildVCardPayload(contact: {
  fullName: string;
  org?: string;
  title?: string;
  phone?: string;
  email?: string;
  url?: string;
}): string {
  const lines = [
    'BEGIN:VCARD',
    'VERSION:3.0',
    `FN:${contact.fullName.trim()}`,
    contact.org?.trim() ? `ORG:${contact.org.trim()}` : '',
    contact.title?.trim() ? `TITLE:${contact.title.trim()}` : '',
    contact.phone?.trim() ? `TEL;TYPE=WORK,VOICE:${contact.phone.trim()}` : '',
    contact.email?.trim() ? `EMAIL:${contact.email.trim()}` : '',
    contact.url?.trim() ? `URL:${contact.url.trim()}` : '',
    'END:VCARD',
  ].filter(Boolean);
  return lines.join('\n');
}

export function buildUtmUrl(params: {
  baseUrl: string;
  source: string;
  medium: string;
  campaign: string;
  content?: string;
}): string {
  const cleanBase = params.baseUrl.trim();
  const normalizedBase = /^https?:\/\//i.test(cleanBase) ? cleanBase : `https://${cleanBase}`;
  const url = new URL(normalizedBase);
  if (params.source.trim()) url.searchParams.set('utm_source', params.source.trim());
  if (params.medium.trim()) url.searchParams.set('utm_medium', params.medium.trim());
  if (params.campaign.trim()) url.searchParams.set('utm_campaign', params.campaign.trim());
  if (params.content?.trim()) url.searchParams.set('utm_content', params.content.trim());
  return url.toString();
}

// Feature 19: Workspace Snapshots Timeline (Word + Excel + Slides)
export interface WorkspaceSnapshotRecord {
  id: string;
  label: string;
  createdAt: string;
  wordTitle: string;
  wordHtml: string;
  excelTitle: string;
  excelSheetsJson: string;
  slidesTitle: string;
  slidesJson: string;
}

const WORKSPACE_SNAPSHOTS_KEY = 'omnioffice_workspace_snapshots_v1';

export function loadWorkspaceSnapshots(storage?: Storage): WorkspaceSnapshotRecord[] {
  const store = storage ?? (typeof window !== 'undefined' ? window.localStorage : undefined);
  if (!store) return [];
  try {
    const raw = store.getItem(WORKSPACE_SNAPSHOTS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed) ? (parsed as WorkspaceSnapshotRecord[]) : [];
  } catch {
    return [];
  }
}

export function saveWorkspaceSnapshot(
  snapshot: WorkspaceSnapshotRecord,
  storage?: Storage
): WorkspaceSnapshotRecord[] {
  const existing = loadWorkspaceSnapshots(storage);
  const next = [snapshot, ...existing].slice(0, 15);
  const store = storage ?? (typeof window !== 'undefined' ? window.localStorage : undefined);
  if (store) {
    try {
      store.setItem(WORKSPACE_SNAPSHOTS_KEY, JSON.stringify(next));
    } catch {
      // ignore quota
    }
  }
  return next;
}

export function deleteWorkspaceSnapshot(id: string, storage?: Storage): WorkspaceSnapshotRecord[] {
  const next = loadWorkspaceSnapshots(storage).filter((s) => s.id !== id);
  const store = storage ?? (typeof window !== 'undefined' ? window.localStorage : undefined);
  if (store) {
    try {
      store.setItem(WORKSPACE_SNAPSHOTS_KEY, JSON.stringify(next));
    } catch {
      // ignore quota
    }
  }
  return next;
}

// Feature 20: Smart Unit / Currency & Percent Calculator for Command Palette (Ctrl+K)
export interface SmartQuickCalcResult {
  expr: string;
  formatted: string;
  rawValue: string;
  kind: 'percent' | 'currency' | 'unit';
}

const FX_TO_RUB: Record<string, number> = {
  RUB: 1,
  РУБ: 1,
  USD: 91.5,
  EUR: 99.2,
  CNY: 12.6,
  GBP: 115.8,
  KZT: 0.19,
  BYN: 28.1,
};

export function evaluateSmartQuickCalc(rawQuery: string): SmartQuickCalcResult | null {
  const q = rawQuery.trim().replace(/^=/, '').trim();
  if (!q) return null;

  // 1) "15% от 240000" or "20% of 1000"
  const pctOf = /^(-?\d+(?:[.,]\d+)?)\s*%\s*(?:от|of)\s*(-?\d+(?:[.,]\d+)?)$/i.exec(q);
  if (pctOf) {
    const pct = Number(pctOf[1].replace(',', '.'));
    const base = Number(pctOf[2].replace(',', '.'));
    const val = Math.round(((pct / 100) * base) * 10000) / 10000;
    return {
      expr: `${pct}% от ${base.toLocaleString('ru-RU')}`,
      formatted: val.toLocaleString('ru-RU', { maximumFractionDigits: 4 }),
      rawValue: String(val),
      kind: 'percent',
    };
  }

  // 2) "240000 + 20%" or "240000 - 15%"
  const basePlusPct = /^(-?\d+(?:[.,]\d+)?)\s*([+-])\s*(\d+(?:[.,]\d+)?)\s*%$/i.exec(q);
  if (basePlusPct) {
    const base = Number(basePlusPct[1].replace(',', '.'));
    const sign = basePlusPct[2] === '+' ? 1 : -1;
    const pct = Number(basePlusPct[3].replace(',', '.'));
    const val = Math.round(base * (1 + (sign * pct) / 100) * 10000) / 10000;
    return {
      expr: `${base.toLocaleString('ru-RU')} ${basePlusPct[2]} ${pct}%`,
      formatted: val.toLocaleString('ru-RU', { maximumFractionDigits: 4 }),
      rawValue: String(val),
      kind: 'percent',
    };
  }

  // 3) Currency conversion: "100 USD в RUB" / "500 EUR to USD"
  const fxMatch = /^(-?\d+(?:[.,]\d+)?)\s*(USD|EUR|CNY|GBP|RUB|РУБ|KZT|BYN)\s*(?:в|to|in)\s*(USD|EUR|CNY|GBP|RUB|РУБ|KZT|BYN)$/i.exec(q);
  if (fxMatch) {
    const amount = Number(fxMatch[1].replace(',', '.'));
    const from = fxMatch[2].toUpperCase();
    const to = fxMatch[3].toUpperCase();
    const rub = amount * FX_TO_RUB[from];
    const result = Math.round((rub / FX_TO_RUB[to]) * 100) / 100;
    const toLabel = to === 'РУБ' ? 'RUB' : to;
    return {
      expr: `${amount} ${from} → ${toLabel}`,
      formatted: `${result.toLocaleString('ru-RU', { maximumFractionDigits: 2 })} ${toLabel}`,
      rawValue: String(result),
      kind: 'currency',
    };
  }

  // 4) Unit conversion: km <-> mi, kg <-> lb, c <-> f, мб <-> гб
  const unitMatch = /^(-?\d+(?:[.,]\d+)?)\s*(км|km|миль|mi|кг|kg|фунт|lb|c|f|мб|mb|гб|gb)\s*(?:в|to|in)\s*(км|km|миль|mi|кг|kg|фунт|lb|c|f|мб|mb|гб|gb)$/i.exec(q);
  if (unitMatch) {
    const num = Number(unitMatch[1].replace(',', '.'));
    const from = unitMatch[2].toLowerCase();
    const to = unitMatch[3].toLowerCase();

    const norm = (u: string) => {
      if (u === 'км' || u === 'km') return 'km';
      if (u === 'миль' || u === 'mi') return 'mi';
      if (u === 'кг' || u === 'kg') return 'kg';
      if (u === 'фунт' || u === 'lb') return 'lb';
      if (u === 'мб' || u === 'mb') return 'mb';
      if (u === 'гб' || u === 'gb') return 'gb';
      return u;
    };

    const f = norm(from);
    const t = norm(to);
    let converted: number | null = null;
    if (f === 'km' && t === 'mi') converted = num * 0.621371;
    else if (f === 'mi' && t === 'km') converted = num / 0.621371;
    else if (f === 'kg' && t === 'lb') converted = num * 2.20462;
    else if (f === 'lb' && t === 'kg') converted = num / 2.20462;
    else if (f === 'mb' && t === 'gb') converted = num / 1024;
    else if (f === 'gb' && t === 'mb') converted = num * 1024;
    else if (f === 'c' && t === 'f') converted = (num * 9) / 5 + 32;
    else if (f === 'f' && t === 'c') converted = ((num - 32) * 5) / 9;

    if (converted !== null) {
      const rounded = Math.round(converted * 1000) / 1000;
      return {
        expr: `${num} ${from} → ${to}`,
        formatted: `${rounded.toLocaleString('ru-RU', { maximumFractionDigits: 3 })} ${to}`,
        rawValue: String(rounded),
        kind: 'unit',
      };
    }
  }

  return null;
}
