import { dump as yamlDump, load as yamlLoad } from 'js-yaml';
import { XMLBuilder, XMLParser } from 'fast-xml-parser';
import DOMPurify from 'dompurify';
import { colIndexToLetter, type CellGrid } from './formulaEngine';

export interface StructuredGridResult {
  headers: string[];
  grid: CellGrid;
  rowCount: number;
  sourceFormat: 'json' | 'yaml' | 'xml';
}

function normalizeRecordsArray(parsed: unknown): Record<string, unknown>[] {
  if (Array.isArray(parsed)) {
    return parsed.map((item, idx) =>
      item && typeof item === 'object' && !Array.isArray(item)
        ? (item as Record<string, unknown>)
        : { Index: idx + 1, Value: item }
    );
  }
  if (parsed && typeof parsed === 'object') {
    const obj = parsed as Record<string, unknown>;
    // Unwrap common container shapes like { rows: [...] }, { root: { row: [...] } }, { items: [...] }
    for (const val of Object.values(obj)) {
      if (Array.isArray(val) && val.length > 0) {
        return normalizeRecordsArray(val);
      }
      if (val && typeof val === 'object' && !Array.isArray(val)) {
        for (const innerVal of Object.values(val as Record<string, unknown>)) {
          if (Array.isArray(innerVal) && innerVal.length > 0) {
            return normalizeRecordsArray(innerVal);
          }
        }
      }
    }
    return Object.entries(obj).map(([key, value]) => ({
      Ключ: key,
      Значение: typeof value === 'object' && value !== null ? JSON.stringify(value) : value,
    }));
  }
  return [{ Значение: parsed ?? '' }];
}

/**
 * Parses JSON, YAML (`js-yaml`), or XML (`fast-xml-parser`) into an OmniExcel CellGrid.
 */
export function parseStructuredDataToGrid(
  rawText: string,
  ext: 'json' | 'yaml' | 'yml' | 'xml'
): StructuredGridResult {
  const cleaned = (rawText || '').replace(/^\uFEFF/, '').trim();
  const sourceFormat: 'json' | 'yaml' | 'xml' = ext === 'yml' ? 'yaml' : ext;
  if (!cleaned) {
    return { headers: [], grid: {}, rowCount: 0, sourceFormat };
  }

  let parsed: unknown;
  if (sourceFormat === 'json') {
    parsed = JSON.parse(cleaned);
  } else if (sourceFormat === 'yaml') {
    parsed = yamlLoad(cleaned);
  } else {
    const parser = new XMLParser({
      ignoreAttributes: false,
      attributeNamePrefix: '@_',
      trimValues: true,
    });
    parsed = parser.parse(cleaned);
  }

  const records = normalizeRecordsArray(parsed);
  const headerSet = new Set<string>();
  for (const rec of records) {
    for (const key of Object.keys(rec)) {
      headerSet.add(key);
    }
  }
  const headers = Array.from(headerSet);
  const grid: CellGrid = {};

  headers.forEach((h, cIdx) => {
    grid[`${colIndexToLetter(cIdx)}1`] = h;
  });

  records.forEach((rec, rIdx) => {
    headers.forEach((h, cIdx) => {
      const rawVal = rec[h];
      if (rawVal === undefined || rawVal === null) return;
      const cellStr =
        typeof rawVal === 'object' ? JSON.stringify(rawVal) : String(rawVal);
      grid[`${colIndexToLetter(cIdx)}${rIdx + 2}`] = cellStr;
    });
  });

  return {
    headers,
    grid,
    rowCount: records.length,
    sourceFormat,
  };
}

/**
 * Exports Excel sheet records to clean YAML via open-source `js-yaml`.
 */
export function exportGridToYaml(
  sheetName: string,
  records: Record<string, string>[]
): string {
  return yamlDump(
    {
      sheet: sheetName,
      exportedBy: 'OmniOffice',
      rows: records,
    },
    { lineWidth: 120, noRefs: true }
  );
}

/**
 * Exports Excel sheet records to standards-compliant XML via open-source `fast-xml-parser`.
 */
export function exportGridToXml(
  sheetName: string,
  records: Record<string, string>[]
): string {
  const sanitizedRows = records.map((rec) => {
    const cleanRec: Record<string, string> = {};
    Object.entries(rec).forEach(([k, v], idx) => {
      const safeTag =
        k
          .trim()
          .replace(/[^a-zA-Z0-9_\u0400-\u04FF-]/g, '_')
          .replace(/^[^a-zA-Z_\u0400-\u04FF]/, 'col_') || `col_${idx + 1}`;
      cleanRec[safeTag] = v;
    });
    return cleanRec;
  });

  const builder = new XMLBuilder({
    format: true,
    indentBy: '  ',
    ignoreAttributes: false,
  });
  const xmlBody = builder.build({
    workbook: {
      '@_sheet': sheetName,
      '@_generator': 'OmniOffice',
      row: sanitizedRows,
    },
  });
  return `<?xml version="1.0" encoding="UTF-8"?>\n${xmlBody}`;
}

/**
 * Enterprise XSS sanitizer powered by `dompurify` (browser) with strict safe fallback in headless Node.
 * Strips <script>, <iframe>, on* event handlers, and javascript: URIs from external HTML/DOCX/MD imports.
 */
export function sanitizeOfficeHtml(dirtyHtml: string): string {
  const raw = dirtyHtml || '';
  if (typeof window !== 'undefined' && typeof DOMPurify?.sanitize === 'function') {
    return DOMPurify.sanitize(raw, {
      USE_PROFILES: { html: true },
      ADD_TAGS: ['input'],
      ADD_ATTR: ['type', 'checked', 'data-type', 'data-checked', 'colspan', 'rowspan', 'style'],
      FORBID_TAGS: ['script', 'iframe', 'object', 'embed', 'form'],
      FORBID_ATTR: ['onerror', 'onload', 'onclick', 'onmouseover', 'onfocus'],
    });
  }

  // Headless Node fallback when window/DOM is unavailable
  return raw
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
    .replace(/<(iframe|object|embed)\b[^>]*>[\s\S]*?<\/\1>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/javascript\s*:/gi, 'blocked:');
}
