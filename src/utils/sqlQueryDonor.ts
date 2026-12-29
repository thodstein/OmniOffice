import alasql from 'alasql';
import { colIndexToLetter, type CellGrid } from './formulaEngine';

export interface SqlQueryResult {
  ok: boolean;
  columns: string[];
  rows: Record<string, unknown>[];
  rowCount: number;
  elapsedMs: number;
  error?: string;
}

function parseMaybeNumber(val: string): string | number {
  const trimmed = (val ?? '').trim();
  if (!trimmed) return '';
  const normalized = trimmed.replace(/\s+/g, '').replace(',', '.');
  if (/^-?\d+(\.\d+)?$/.test(normalized)) {
    const n = Number(normalized);
    if (Number.isFinite(n)) return n;
  }
  return val;
}

/**
 * Converts a spreadsheet table (header row 1 + data rows) into typed JSON records for AlaSQL.
 */
export function buildSqlRowsFromRecords(
  records: Record<string, string>[]
): Record<string, string | number>[] {
  return records.map((rec) => {
    const out: Record<string, string | number> = {};
    for (const [k, v] of Object.entries(rec)) {
      const cleanKey = k.trim();
      if (!cleanKey) continue;
      out[cleanKey] = parseMaybeNumber(String(v ?? ''));
    }
    return out;
  });
}

/**
 * Executes real SQL (SELECT, WHERE, GROUP BY, ORDER BY, aggregations) directly over Excel sheet rows
 * using the open-source `alasql` engine (Power Query equivalent).
 * Use `FROM ?` to reference the active sheet table.
 */
export function executeExcelSqlQuery(
  sql: string,
  records: Record<string, string>[]
): SqlQueryResult {
  const started = Date.now();
  const query = (sql || '').trim();
  if (!query) {
    return {
      ok: false,
      columns: [],
      rows: [],
      rowCount: 0,
      elapsedMs: 0,
      error: 'Введите SQL-запрос (например: SELECT * FROM ? LIMIT 10).',
    };
  }

  // Only permit read-only analytical SELECT / WITH queries against sheet memory
  if (!/^(SELECT|WITH)\b/i.test(query)) {
    return {
      ok: false,
      columns: [],
      rows: [],
      rowCount: 0,
      elapsedMs: 0,
      error: 'В целях безопасности данных разрешены только запросы SELECT / WITH.',
    };
  }

  try {
    const tableData = buildSqlRowsFromRecords(records);
    const normalizedSql = query.replace(/\bFROM\s+sheet\b/gi, 'FROM ?');
    const rawResult = alasql(normalizedSql, [tableData]);
    const rows: Record<string, unknown>[] = Array.isArray(rawResult)
      ? rawResult.map((r) =>
          r && typeof r === 'object' ? (r as Record<string, unknown>) : { Результат: r }
        )
      : [{ Результат: rawResult }];

    const colSet = new Set<string>();
    for (const r of rows) {
      for (const k of Object.keys(r)) colSet.add(k);
    }
    const columns = Array.from(colSet);

    return {
      ok: true,
      columns,
      rows,
      rowCount: rows.length,
      elapsedMs: Math.max(1, Date.now() - started),
    };
  } catch (err) {
    return {
      ok: false,
      columns: [],
      rows: [],
      rowCount: 0,
      elapsedMs: Math.max(1, Date.now() - started),
      error: err instanceof Error ? err.message : 'Ошибка синтаксиса SQL-запроса.',
    };
  }
}

export function sqlResultToCellGrid(result: SqlQueryResult): CellGrid {
  const grid: CellGrid = {};
  result.columns.forEach((col, cIdx) => {
    grid[`${colIndexToLetter(cIdx)}1`] = col;
  });
  result.rows.forEach((row, rIdx) => {
    result.columns.forEach((col, cIdx) => {
      const val = row[col];
      grid[`${colIndexToLetter(cIdx)}${rIdx + 2}`] =
        val === null || val === undefined ? '' : String(val);
    });
  });
  return grid;
}

export function buildDefaultSqlPresets(headers: string[]): Array<{ label: string; sql: string }> {
  const h0 = headers[0] ? `[${headers[0]}]` : '*';
  const h1 = headers[1] ? `[${headers[1]}]` : null;
  const h2 = headers[2] ? `[${headers[2]}]` : null;
  const h3 = headers[3] ? `[${headers[3]}]` : null;

  const presets: Array<{ label: string; sql: string }> = [
    { label: 'Все строки', sql: 'SELECT * FROM ?' },
  ];
  if (h1 && h2) {
    presets.push({
      label: `Сумма по ${headers[1]}`,
      sql: `SELECT ${h1}, SUM(${h2}) AS [Сумма] FROM ? GROUP BY ${h1} ORDER BY [Сумма] DESC`,
    });
  }
  if (h2 && h3) {
    presets.push({
      label: 'Отклонение (Факт - План)',
      sql: `SELECT ${h0}, ${h2} AS [План], ${h3} AS [Факт], (${h3} - ${h2}) AS [Отклонение] FROM ? ORDER BY [Отклонение] ASC`,
    });
  }
  if (h2) {
    presets.push({
      label: 'Топ-3 по значению',
      sql: `SELECT TOP 3 * FROM ? ORDER BY ${h2} DESC`,
    });
    presets.push({
      label: 'Статистика (COUNT/AVG/SUM)',
      sql: `SELECT COUNT(*) AS [Строк], SUM(${h2}) AS [Сумма], AVG(${h2}) AS [Среднее], MAX(${h2}) AS [Макс] FROM ?`,
    });
  }
  return presets;
}
