import { colIndexToLetter, type CellGrid } from './formulaEngine';

export type PivotAggregation = 'sum' | 'avg' | 'count' | 'min' | 'max' | 'median';

export interface PivotConfig {
  rowField: string;
  colField?: string;
  valueField: string;
  agg: PivotAggregation;
  slicerField?: string;
  slicerValues?: string[];
}

export interface PivotResult {
  rowLabel: string;
  colHeaders: string[];
  rows: Array<{
    key: string;
    cells: Record<string, number>;
    rowTotal: number;
  }>;
  colTotals: Record<string, number>;
  grandTotal: number;
  sourceRowCount: number;
  filteredRowCount: number;
  slicerOptions: string[];
}

function parseNumeric(raw: unknown): number | null {
  const s = String(raw ?? '')
    .trim()
    .replace(/\s+/g, '')
    .replace(/,/g, '.')
    .replace(/[₽$€%]/g, '');
  if (!s) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function aggregate(values: number[], agg: PivotAggregation): number {
  if (agg === 'count') return values.length;
  if (values.length === 0) return 0;
  let result = 0;
  switch (agg) {
    case 'sum':
      result = values.reduce((a, b) => a + b, 0);
      break;
    case 'avg':
      result = values.reduce((a, b) => a + b, 0) / values.length;
      break;
    case 'min':
      result = Math.min(...values);
      break;
    case 'max':
      result = Math.max(...values);
      break;
    case 'median': {
      const sorted = [...values].sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      result = sorted.length % 2 === 0 ? (sorted[mid - 1] + sorted[mid]) / 2 : sorted[mid];
      break;
    }
  }
  return Math.round(result * 100) / 100;
}

export function buildPivotTable(
  records: Record<string, string>[],
  config: PivotConfig
): PivotResult {
  const slicerOptionsSet = new Set<string>();
  if (config.slicerField) {
    for (const r of records) {
      const v = String(r[config.slicerField] ?? '').trim();
      if (v) slicerOptionsSet.add(v);
    }
  }
  const slicerOptions = Array.from(slicerOptionsSet).sort((a, b) => a.localeCompare(b, 'ru'));

  const allowedSlicer =
    config.slicerField && config.slicerValues && config.slicerValues.length > 0
      ? new Set(config.slicerValues)
      : null;

  const filtered = records.filter((r) => {
    const rowVal = String(r[config.rowField] ?? '').trim();
    if (!rowVal) return false;
    if (allowedSlicer && config.slicerField) {
      const sv = String(r[config.slicerField] ?? '').trim();
      if (!allowedSlicer.has(sv)) return false;
    }
    return true;
  });

  const colSet = new Set<string>();
  const rowSet = new Set<string>();
  const bucket = new Map<string, Map<string, number[]>>();
  const rowAllBucket = new Map<string, number[]>();
  const colAllBucket = new Map<string, number[]>();
  const grandValues: number[] = [];

  for (const r of filtered) {
    const rk = String(r[config.rowField] ?? '').trim() || '(пусто)';
    const ck = config.colField
      ? String(r[config.colField] ?? '').trim() || '(пусто)'
      : 'Значение';
    const num = parseNumeric(r[config.valueField]);
    const usable = config.agg === 'count' ? (String(r[config.valueField] ?? '').trim() ? 1 : null) : num;
    if (usable === null) continue;

    rowSet.add(rk);
    colSet.add(ck);

    if (!bucket.has(rk)) bucket.set(rk, new Map());
    const inner = bucket.get(rk)!;
    if (!inner.has(ck)) inner.set(ck, []);
    inner.get(ck)!.push(usable);

    if (!rowAllBucket.has(rk)) rowAllBucket.set(rk, []);
    rowAllBucket.get(rk)!.push(usable);

    if (!colAllBucket.has(ck)) colAllBucket.set(ck, []);
    colAllBucket.get(ck)!.push(usable);

    grandValues.push(usable);
  }

  const colHeaders = Array.from(colSet).sort((a, b) => a.localeCompare(b, 'ru'));
  const rowKeys = Array.from(rowSet).sort((a, b) => a.localeCompare(b, 'ru'));

  const rows = rowKeys.map((rk) => {
    const inner = bucket.get(rk);
    const cells: Record<string, number> = {};
    for (const ck of colHeaders) {
      const vals = inner?.get(ck) ?? [];
      cells[ck] = vals.length > 0 ? aggregate(vals, config.agg) : 0;
    }
    const rowTotal = aggregate(rowAllBucket.get(rk) ?? [], config.agg);
    return { key: rk, cells, rowTotal };
  });

  rows.sort((a, b) => b.rowTotal - a.rowTotal);

  const colTotals: Record<string, number> = {};
  for (const ck of colHeaders) {
    colTotals[ck] = aggregate(colAllBucket.get(ck) ?? [], config.agg);
  }

  return {
    rowLabel: config.rowField,
    colHeaders,
    rows,
    colTotals,
    grandTotal: aggregate(grandValues, config.agg),
    sourceRowCount: records.length,
    filteredRowCount: filtered.length,
    slicerOptions,
  };
}

export function pivotResultToCellGrid(result: PivotResult): CellGrid {
  const grid: CellGrid = {};
  grid.A1 = result.rowLabel;
  result.colHeaders.forEach((ck, idx) => {
    grid[`${colIndexToLetter(idx + 1)}1`] = ck;
  });
  const totalColIdx = result.colHeaders.length + 1;
  grid[`${colIndexToLetter(totalColIdx)}1`] = 'Итого';

  result.rows.forEach((row, rIdx) => {
    const excelRow = rIdx + 2;
    grid[`A${excelRow}`] = row.key;
    result.colHeaders.forEach((ck, cIdx) => {
      grid[`${colIndexToLetter(cIdx + 1)}${excelRow}`] = String(row.cells[ck] ?? 0);
    });
    grid[`${colIndexToLetter(totalColIdx)}${excelRow}`] = String(row.rowTotal);
  });

  const footerRow = result.rows.length + 2;
  grid[`A${footerRow}`] = 'ОБЩИЙ ИТОГ';
  result.colHeaders.forEach((ck, cIdx) => {
    grid[`${colIndexToLetter(cIdx + 1)}${footerRow}`] = String(result.colTotals[ck] ?? 0);
  });
  grid[`${colIndexToLetter(totalColIdx)}${footerRow}`] = String(result.grandTotal);
  return grid;
}

export interface LargeGridRow {
  id: number;
  date: string;
  region: string;
  department: string;
  category: string;
  plan: number;
  fact: number;
  delta: number;
  status: 'В графике' | 'Риск' | 'Экономия';
}

const REGIONS = ['Москва', 'Санкт-Петербург', 'Екатеринбург', 'Казань', 'Новосибирск', 'Краснодар'];
const DEPTS = ['Инженерия', 'Продажи', 'QA', 'Дизайн UX', 'Маркетинг', 'Операции'];
const CATS = ['Инфраструктура', 'Лицензии', 'Разработка', 'Тестирование', 'Обучение', 'Резерв'];

export function generateVirtualLedgerRows(count: number): LargeGridRow[] {
  const safeCount = Math.max(1, Math.min(200_000, Math.floor(count)));
  const rows: LargeGridRow[] = new Array(safeCount);
  let seed = 42_1337;
  const nextRand = () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 0x1_0000_0000;
  };
  for (let i = 0; i < safeCount; i++) {
    const month = (i % 12) + 1;
    const day = ((i * 7) % 28) + 1;
    const plan = Math.round(15_000 + nextRand() * 185_000);
    const factor = 0.78 + nextRand() * 0.42;
    const fact = Math.round(plan * factor);
    const delta = fact - plan;
    const status: LargeGridRow['status'] =
      delta > plan * 0.08 ? 'Риск' : delta < -plan * 0.05 ? 'Экономия' : 'В графике';
    rows[i] = {
      id: i + 1,
      date: `2026-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
      region: REGIONS[i % REGIONS.length],
      department: DEPTS[(i >> 1) % DEPTS.length],
      category: CATS[(i * 3) % CATS.length],
      plan,
      fact,
      delta,
      status,
    };
  }
  return rows;
}

export function filterVirtualLedgerRows(
  rows: LargeGridRow[],
  filterText: string,
  statusFilter: 'all' | 'В графике' | 'Риск' | 'Экономия'
): { filteredRows: LargeGridRow[]; totalPlan: number; totalFact: number } {
  const q = filterText.trim().toLowerCase();
  let planSum = 0;
  let factSum = 0;
  const out: LargeGridRow[] = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (statusFilter !== 'all' && r.status !== statusFilter) continue;
    if (
      q &&
      !(
        r.region.toLowerCase().includes(q) ||
        r.department.toLowerCase().includes(q) ||
        r.category.toLowerCase().includes(q) ||
        r.date.includes(q)
      )
    ) {
      continue;
    }
    out.push(r);
    planSum += r.plan;
    factSum += r.fact;
  }
  return { filteredRows: out, totalPlan: planSum, totalFact: factSum };
}
