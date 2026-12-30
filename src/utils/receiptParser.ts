import type { CellGrid } from './formulaEngine';

export interface ParsedReceiptEntry {
  date: string;
  merchant: string;
  category:
    | 'Транспорт'
    | 'Питание'
    | 'IT и Связь'
    | 'Офис и Техника'
    | 'Логистика'
    | 'Финансы / Налоги'
    | 'Прочее';
  kind: 'Расход' | 'Поступление';
  amount: number;
  currency: 'RUB' | 'USD' | 'EUR';
  rawLine: string;
}

export interface ReceiptStatementGridResult {
  entries: ParsedReceiptEntry[];
  grid: CellGrid;
  totalAmount: number;
}

const CATEGORY_RULES: Array<{
  category: ParsedReceiptEntry['category'];
  pattern: RegExp;
}> = [
  {
    category: 'Транспорт',
    pattern: /такси|taxi|uber|яндекс\.?го|азс|бензин|аэрофлот|ржд|метро|парков|топлив|gas|fuel|flight/i,
  },
  {
    category: 'Питание',
    pattern: /кафе|кофе|coffee|ресторан|столов|продукты|вкусвилл|пятёрочка|пятерочка|перекрёст|озон фреш|доставк.*ед/i,
  },
  {
    category: 'IT и Связь',
    pattern: /aws|google|github|openai|yandex\.?cloud|selectel|связь|мтс|билайн|мегафон|ростелеком|домен|сервер|хостинг|лиценз|saas/i,
  },
  {
    category: 'Офис и Техника',
    pattern: /dns|ситилинк|м\.?видео|канц|бумаг|картридж|аренд|офис|мебел|apple|lenovo|ноутбук|монитор/i,
  },
  {
    category: 'Логистика',
    pattern: /сдэк|cdek|почт|пэк|делов.*линии|курьер|доставк|логист|груз/i,
  },
  {
    category: 'Финансы / Налоги',
    pattern: /налог|фнс|комисси|банк|сбер|тинькофф|т-?банк|альфа|взносы|пошлина/i,
  },
];

export function classifyMerchantCategory(text: string): ParsedReceiptEntry['category'] {
  for (const rule of CATEGORY_RULES) {
    if (rule.pattern.test(text)) {
      return rule.category;
    }
  }
  return 'Прочее';
}

function normalizeParsedNumber(rawNum: string): number | null {
  const cleaned = rawNum
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, '')
    .replace(',', '.');
  const n = Number(cleaned);
  return Number.isFinite(n) ? Math.round(n * 100) / 100 : null;
}

function detectCurrency(line: string): 'RUB' | 'USD' | 'EUR' {
  if (/\$|USD/i.test(line)) return 'USD';
  if (/€|EUR/i.test(line)) return 'EUR';
  return 'RUB';
}

/**
 * Parses recognized OCR receipt or bank statement text lines into categorized accounting rows
 * and generates a formula-ready OmniExcel CellGrid.
 */
export function parseReceiptOrStatementToRows(rawText: string): ReceiptStatementGridResult {
  const lines = (rawText || '')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l.length >= 4);

  const entries: ParsedReceiptEntry[] = [];
  const dateRe = /(\b\d{2}[./-]\d{2}[./-]\d{2,4}\b|\b\d{4}-\d{2}-\d{2}\b)/;
  const amountRe = /([+-]?\s*\d{1,3}(?:[\s\u00a0]\d{3})*(?:[.,]\d{2})?|[+-]?\s*\d+(?:[.,]\d{1,2})?)\s*(?:₽|руб\.?|RUB|\$|USD|€|EUR)?$/i;
  const inlineTotalRe = /(?:итого|всего|к оплате|total|amount|sum)\s*[:=]?\s*([+-]?\s*\d{1,3}(?:[\s\u00a0]\d{3})*(?:[.,]\d{2})?|[+-]?\s*\d+(?:[.,]\d{1,2})?)/i;

  let lastDetectedDate = new Date().toLocaleDateString('ru-RU');

  for (const line of lines) {
    const dm = dateRe.exec(line);
    if (dm) {
      lastDetectedDate = dm[1];
    }

    let rawAmt: string | null = null;
    const totalMatch = inlineTotalRe.exec(line);
    if (totalMatch) {
      rawAmt = totalMatch[1];
    } else {
      const endMatch = amountRe.exec(line);
      if (endMatch) {
        rawAmt = endMatch[1];
      }
    }

    if (!rawAmt) continue;
    const num = normalizeParsedNumber(rawAmt);
    if (num === null || num === 0) continue;
    // Ignore isolated years/dates mistaken for amounts
    if (/^(19|20)\d{2}$/.test(rawAmt.trim()) && !/[₽$€.,]|руб|usd|eur|итого/i.test(line)) {
      continue;
    }

    const isPositiveExplicit =
      /^\+/.test(rawAmt.trim()) || /поступлен|зачислен|доход|возврат/i.test(line);
    const absAmount = Math.abs(num);
    const kind: ParsedReceiptEntry['kind'] = isPositiveExplicit ? 'Поступление' : 'Расход';

    let merchant = line
      .replace(dateRe, '')
      .replace(rawAmt, '')
      .replace(/₽|руб\.?|RUB|\$|USD|€|EUR/gi, '')
      .replace(/(?:итого|всего|к оплате|total|sum)\s*[:=]?/gi, '')
      .replace(/\s+/g, ' ')
      .trim();

    if (!merchant || merchant.length < 2) {
      merchant = totalMatch ? 'Чек (Итоговая сумма)' : 'Операция по выписке';
    }

    entries.push({
      date: lastDetectedDate,
      merchant: merchant.slice(0, 80),
      category: classifyMerchantCategory(`${merchant} ${line}`),
      kind,
      amount: absAmount,
      currency: detectCurrency(line),
      rawLine: line,
    });
  }

  const grid: CellGrid = {
    A1: 'Дата',
    B1: 'Контрагент / Позиция',
    C1: 'Категория',
    D1: 'Тип',
    E1: 'Сумма',
    F1: 'Валюта',
  };

  let totalAmount = 0;
  entries.forEach((entry, idx) => {
    const r = idx + 2;
    grid[`A${r}`] = entry.date;
    grid[`B${r}`] = entry.merchant;
    grid[`C${r}`] = entry.category;
    grid[`D${r}`] = entry.kind;
    grid[`E${r}`] = String(entry.amount);
    grid[`F${r}`] = entry.currency;
    totalAmount += entry.kind === 'Расход' ? entry.amount : 0;
  });

  if (entries.length > 0) {
    const totalRow = entries.length + 2;
    grid[`A${totalRow}`] = 'ИТОГО ПО ЧЕКУ / ВЫПИСКЕ';
    grid[`D${totalRow}`] = 'Всего операций:';
    grid[`E${totalRow}`] = `=SUM(E2:E${totalRow - 1})`;
    grid[`F${totalRow}`] = entries[0]?.currency || 'RUB';
  }

  return {
    entries,
    grid,
    totalAmount: Math.round(totalAmount * 100) / 100,
  };
}
