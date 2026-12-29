import { HyperFormula, DetailedCellError } from 'hyperformula';
import type {
  CellGrid,
  ExcelFunctionCategory,
  ExcelFunctionDoc,
  NamedRangesMap,
} from './formulaEngine';

const hfCache = new WeakMap<CellGrid, { key: string; hf: HyperFormula; maxRow: number; maxCol: number }>();

function parseSimpleCellRef(ref: string): { col: number; row: number } | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  let col = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i += 1) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  const row = Number(m[2]);
  if (!Number.isFinite(row) || row < 1 || col < 1) return null;
  return { col: col - 1, row: row - 1 };
}

function normalizeFormulaForHyperFormula(
  raw: string,
  ruAliases: Record<string, string>,
  namedRanges?: NamedRangesMap
): string {
  if (!raw.startsWith('=')) return raw;
  let body = raw.slice(1).trim();

  // Translate Russian Excel function names to standard English HyperFormula names
  body = body.replace(/([А-ЯЁA-Z][А-ЯЁA-Z0-9._]*)\s*\(/gi, (match, fnRaw: string) => {
    const upper = fnRaw.toUpperCase();
    const mapped = ruAliases[upper];
    return mapped ? `${mapped}(` : match;
  });

  // Replace semicolons outside quoted strings with commas (HyperFormula enGB uses comma)
  let inQuotes = false;
  let normalized = '';
  for (let i = 0; i < body.length; i += 1) {
    const ch = body[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      normalized += ch;
    } else if (ch === ';' && !inQuotes) {
      normalized += ',';
    } else {
      normalized += ch;
    }
  }

  // Inline custom Named Ranges so HyperFormula resolves them seamlessly
  if (namedRanges) {
    const keys = Object.keys(namedRanges).sort((a, b) => b.length - a.length);
    for (const name of keys) {
      const target = namedRanges[name];
      if (!name || !target) continue;
      const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      normalized = normalized.replace(
        new RegExp(`(?<![A-Z0-9А-ЯЁ_])${escaped}(?![A-Z0-9А-ЯЁ_(])`, 'gi'),
        target
      );
    }
  }

  // Convert bare Excel boolean literals TRUE/FALSE outside quotes to HyperFormula TRUE()/FALSE()
  let out = '';
  let inQ = false;
  let token = '';
  const flushToken = () => {
    if (!token) return;
    const up = token.toUpperCase();
    if (up === 'TRUE' || up === 'FALSE') {
      out += `${up}()`;
    } else {
      out += token;
    }
    token = '';
  };
  for (let i = 0; i < normalized.length; i += 1) {
    const ch = normalized[i];
    if (ch === '"') {
      flushToken();
      inQ = !inQ;
      out += ch;
    } else if (inQ) {
      out += ch;
    } else if (/[A-Za-z0-9_.]/.test(ch)) {
      token += ch;
    } else {
      if (ch === '(') {
        out += token + ch;
        token = '';
      } else {
        flushToken();
        out += ch;
      }
    }
  }
  flushToken();

  return `=${out}`;
}

function toGridMatrixValue(
  raw: string,
  ruAliases: Record<string, string>,
  namedRanges?: NamedRangesMap
): string | number | boolean | null {
  const trimmed = raw.trim();
  if (trimmed === '') return null;
  if (trimmed.startsWith('=')) {
    return normalizeFormulaForHyperFormula(trimmed, ruAliases, namedRanges);
  }
  const upper = trimmed.toUpperCase();
  if (upper === 'TRUE' || upper === 'ИСТИНА') return true;
  if (upper === 'FALSE' || upper === 'ЛОЖЬ') return false;
  const numCandidate = trimmed.replace(/\s+/g, '').replace(',', '.');
  if (/^[+-]?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(numCandidate)) {
    const parsed = Number(numCandidate);
    if (Number.isFinite(parsed)) return parsed;
  }
  return raw;
}

function getOrBuildHyperFormulaInstance(
  grid: CellGrid,
  ruAliases: Record<string, string>,
  namedRanges?: NamedRangesMap
): { hf: HyperFormula; maxRow: number; maxCol: number } | null {
  const namedKey = namedRanges ? JSON.stringify(namedRanges) : '';
  const cached = hfCache.get(grid);
  if (cached && cached.key === namedKey) {
    return { hf: cached.hf, maxRow: cached.maxRow, maxCol: cached.maxCol };
  }

  let maxRow = 0;
  let maxCol = 0;
  const entries: Array<{ row: number; col: number; raw: string }> = [];

  for (const [ref, raw] of Object.entries(grid)) {
    if (!raw || raw.trim() === '') continue;
    const pos = parseSimpleCellRef(ref);
    if (!pos) continue;
    // Cap matrix bounds safely to avoid accidental giant sparse allocations
    if (pos.row > 2000 || pos.col > 100) continue;
    if (pos.row + 1 > maxRow) maxRow = pos.row + 1;
    if (pos.col + 1 > maxCol) maxCol = pos.col + 1;
    entries.push({ row: pos.row, col: pos.col, raw });
  }

  if (maxRow === 0 || maxCol === 0) return null;

  const matrix: Array<Array<string | number | boolean | null>> = Array.from(
    { length: maxRow },
    () => Array.from({ length: maxCol }, () => null)
  );

  for (const item of entries) {
    matrix[item.row][item.col] = toGridMatrixValue(item.raw, ruAliases, namedRanges);
  }

  try {
    const hf = HyperFormula.buildFromArray(matrix, {
      licenseKey: 'gpl-v3',
      useArrayArithmetic: true,
      precisionRounding: 10,
      dateFormats: ['YYYY-MM-DD', 'DD.MM.YYYY', 'DD/MM/YYYY', 'MM/DD/YYYY'],
    });
    hfCache.set(grid, { key: namedKey, hf, maxRow, maxCol });
    return { hf, maxRow, maxCol };
  } catch {
    return null;
  }
}

/**
 * Evaluates a single cell using the open-source HyperFormula engine (Handsontable GPLv3 — 396+ Excel functions).
 * Returns null if HyperFormula cannot resolve the formula (allowing OmniOffice custom Excel 365 extensions to handle it).
 */
export function evaluateCellWithHyperFormula(
  cellRef: string,
  grid: CellGrid,
  ruAliases: Record<string, string>,
  namedRanges?: NamedRangesMap
): string | null {
  const pos = parseSimpleCellRef(cellRef);
  const inst = getOrBuildHyperFormulaInstance(grid, ruAliases, namedRanges);
  if (!inst) return null;

  try {
    let val: unknown;
    if (pos && pos.row < inst.maxRow && pos.col < inst.maxCol) {
      val = inst.hf.getCellValue({ sheet: 0, row: pos.row, col: pos.col });
    } else {
      const rawFormula = grid[cellRef];
      if (!rawFormula || !rawFormula.startsWith('=')) return null;
      const normalized = normalizeFormulaForHyperFormula(rawFormula, ruAliases, namedRanges);
      val = inst.hf.calculateFormula(normalized, 0);
    }

    if (val === null || val === undefined) return '';
    if (val instanceof DetailedCellError) {
      // Let custom engine handle #NAME? (e.g. LET, XLOOKUP, UNIQUE, FILTER, SORT, SEQUENCE)
      if (val.value === '#NAME?' || val.value === '#ERROR!') return null;
      return val.value;
    }
    if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
    if (typeof val === 'number') {
      if (!Number.isFinite(val)) return '#NUM!';
      return Number.isInteger(val) ? String(val) : String(Number(val.toFixed(6)));
    }
    return String(val);
  } catch {
    return null;
  }
}

/**
 * All official Excel function names registered in HyperFormula open-source donor engine.
 */
export const HYPERFORMULA_REGISTERED_FUNCTIONS: string[] = (() => {
  try {
    return HyperFormula.getRegisteredFunctionNames('enGB').slice().sort();
  } catch {
    return [];
  }
})();

function inferCategoryForHyperFormulaFn(name: string): ExcelFunctionCategory {
  if (
    /^(ACCR|AMOR|COUP|CUM|DB|DDB|DISC|DOLLAR|DURATION|EFFECT|FV|FVSCHEDULE|INTRATE|IPMT|IRR|ISPMT|MDURATION|MIRR|NOMINAL|NPER|NPV|ODDF|ODDL|PDURATION|PMT|PPMT|PRICE|PV|RATE|RECEIVED|RRI|SLN|SYD|TBILL|VDB|XIRR|XNPV|YIELD)/.test(
      name
    )
  ) {
    return 'Финансы';
  }
  if (
    /^(DATE|DAY|DAYS|EDATE|EOMONTH|HOUR|ISOWEEKNUM|MINUTE|MONTH|NETWORKDAYS|NOW|SECOND|TIME|TIMEVALUE|TODAY|WEEKDAY|WEEKNUM|WORKDAY|YEAR|YEARFRAC)/.test(
      name
    )
  ) {
    return 'Дата и время';
  }
  if (
    /^(BESSEL|BIN2|BIT|COMPLEX|CONVERT|DEC2|DELTA|ERF|GESTEP|HEX2|IM|OCT2)/.test(name)
  ) {
    return 'Инженерные';
  }
  if (
    /^(AVEDEV|AVERAGE|BETA|BINOM|CHIDIST|CHIINV|CHISQ|CHITEST|CONFIDENCE|CORREL|COUNT|COVAR|CRITBINOM|DEVSQ|EXPON|F\.|FDIST|FINV|FISHER|FORECAST|FREQUENCY|FTEST|GAMMA|GAUSS|GEOMEAN|GROWTH|HARMEAN|HYPGEOM|INTERCEPT|KURT|LARGE|LINEST|LOGEST|LOGINV|LOGNORM|MAX|MEDIAN|MIN|MODE|NEGBINOM|NORM|PEARSON|PERCENT|PERMUT|PHI|POISSON|PROB|QUARTILE|RANK|RSQ|SKEW|SLOPE|SMALL|STANDARDIZE|STDEV|STEYX|T\.|TDIST|TINV|TREND|TRIMMEAN|TTEST|VAR|WEIBULL|Z\.|ZTEST)/.test(
      name
    )
  ) {
    return 'Статистика';
  }
  if (
    /^(ADDRESS|AREAS|CHOOSE|COLUMN|COLUMNS|FILTER|FORMULATEXT|HLOOKUP|HYPERLINK|INDEX|INDIRECT|LOOKUP|MATCH|OFFSET|ROW|ROWS|SHEET|SHEETS|SORT|TRANSPOSE|UNIQUE|VLOOKUP|XLOOKUP|XMATCH)/.test(
      name
    )
  ) {
    return 'Поиск и ссылки';
  }
  if (/^(AND|FALSE|IF|IFERROR|IFNA|IFS|NOT|OR|SWITCH|TRUE|XOR)$/.test(name)) {
    return 'Логика';
  }
  if (
    /^(IS|N$|NA$|TYPE$|ERROR\.TYPE|CELL|INFO|SHEET)/.test(name)
  ) {
    return 'Информация';
  }
  if (
    /^(ARABIC|ASC|BAHTTEXT|CHAR|CLEAN|CODE|CONCAT|DOLLAR|EXACT|FIND|FIXED|LEFT|LEN|LOWER|MID|NUMBERVALUE|PROPER|REPLACE|REPT|RIGHT|ROMAN|SEARCH|SPLIT|SUBSTITUTE|T$|TEXT|TRIM|UNICHAR|UNICODE|UPPER|VALUE)/.test(
      name
    )
  ) {
    return 'Текст';
  }
  return 'Математика';
}

/**
 * Merges OmniOffice's curated 305-formula Russian catalog with all 396+ official HyperFormula donor functions
 * into a single deduplicated 450+ catalog for autocomplete, Fx wizard, and AI Copilot.
 */
export function buildMergedExcelFunctionCatalog(
  baseCatalog: ExcelFunctionDoc[],
  ruAliases: Record<string, string>
): ExcelFunctionDoc[] {
  const reverseRu = new Map<string, string>();
  for (const [ru, en] of Object.entries(ruAliases)) {
    if (!reverseRu.has(en.toUpperCase())) {
      reverseRu.set(en.toUpperCase(), ru);
    }
  }

  const byName = new Map<string, ExcelFunctionDoc>();
  for (const doc of baseCatalog) {
    const upper = doc.name.toUpperCase();
    byName.set(upper, {
      ...doc,
      ruAlias: doc.ruAlias || reverseRu.get(upper),
    });
  }

  for (const fnName of HYPERFORMULA_REGISTERED_FUNCTIONS) {
    const upper = fnName.toUpperCase();
    if (byName.has(upper)) continue;
    const category = inferCategoryForHyperFormulaFn(upper);
    byName.set(upper, {
      name: upper,
      ruAlias: reverseRu.get(upper),
      category,
      signature: `${upper}(...)`,
      description: `Официальная функция Excel (движок HyperFormula Open-Source) — категория «${category}»`,
      example: `=${upper}(A1:A5)`,
    });
  }

  return Array.from(byName.values());
}
