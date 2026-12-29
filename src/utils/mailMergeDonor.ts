import Handlebars from 'handlebars';
import Papa from 'papaparse';
import JsBarcode from 'jsbarcode';
import JSZip from 'jszip';
import { buildRichDocxBlob } from './richDocxCodec';

export interface ParsedCsvTable {
  headers: string[];
  records: Record<string, string>[];
  gridRows: string[][];
  delimiter: string;
}

/**
 * Industrial RFC-4180 CSV/TSV parser powered by `papaparse`.
 * Automatically detects comma, semicolon (Russian Excel), tab, or pipe delimiters.
 */
export function parseCsvAuto(rawCsv: string): ParsedCsvTable {
  const cleaned = (rawCsv || '').replace(/^\uFEFF/, '').trim();
  if (!cleaned) {
    return { headers: [], records: [], gridRows: [], delimiter: ';' };
  }

  const parsed = Papa.parse<string[]>(cleaned, {
    skipEmptyLines: 'greedy',
    delimitersToGuess: [';', ',', '\t', '|'],
  });

  const rows = (parsed.data || [])
    .map((r) => r.map((cell) => String(cell ?? '').trim()))
    .filter((r) => r.some((cell) => cell.length > 0));

  if (rows.length === 0) {
    return { headers: [], records: [], gridRows: [], delimiter: parsed.meta.delimiter || ';' };
  }

  const headers = rows[0].map((h, i) => h || `Колонка_${i + 1}`);
  const records: Record<string, string>[] = rows.slice(1).map((row) => {
    const rec: Record<string, string> = {};
    headers.forEach((header, idx) => {
      rec[header] = row[idx] ?? '';
    });
    return rec;
  });

  return {
    headers,
    records,
    gridRows: rows,
    delimiter: parsed.meta.delimiter || ';',
  };
}

/**
 * Renders an MS Word Mail Merge template using open-source `handlebars`.
 * Supports {{Поле}}, {{#if Условие}}...{{/if}}, and graceful fallback on malformed syntax.
 */
export function renderMailMergeDocument(
  templateHtml: string,
  record: Record<string, string>
): string {
  try {
    const compiled = Handlebars.compile(templateHtml || '', { noEscape: false });
    return compiled(record);
  } catch {
    // Graceful token replacement fallback if template contains incomplete braces
    return (templateHtml || '').replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_, key: string) => {
      const k = key.trim();
      return k in record ? record[k] : `{{${k}}}`;
    });
  }
}

/**
 * Batch-generates personalized Word `.docx` files for every Mail Merge recipient
 * and bundles them into a single downloadable `.zip` archive.
 */
export async function buildMailMergeZipBlob(
  baseTitle: string,
  templateHtml: string,
  records: Record<string, string>[]
): Promise<{ blob: Blob; count: number }> {
  const zip = new JSZip();
  const safeBase = (baseTitle || 'Рассылка').replace(/[\\/:*?"<>|]/g, '_');

  for (let i = 0; i < records.length; i += 1) {
    const rec = records[i];
    const mergedHtml = renderMailMergeDocument(templateHtml, rec);
    const firstVal = Object.values(rec).find((v) => v.trim().length > 0) || `Получатель_${i + 1}`;
    const safeName = firstVal
      .trim()
      .replace(/[\\/:*?"<>|]/g, '_')
      .slice(0, 32);
    const docTitle = `${safeBase}_${i + 1}_${safeName}`;
    const docxBlob = await buildRichDocxBlob(docTitle, mergedHtml);
    zip.file(`${docTitle}.docx`, docxBlob);
  }

  const zipBlob = await zip.generateAsync({ type: 'blob' });
  return { blob: zipBlob, count: records.length };
}

export type BarcodeFormatType = 'CODE128' | 'EAN13' | 'CODE39' | 'ITF14';

/**
 * Generates a crisp PNG (browser) or SVG (Node) Data URL barcode using open-source `jsbarcode`.
 */
export function generateBarcodeDataUrl(
  value: string,
  format: BarcodeFormatType = 'CODE128'
): string {
  const cleanValue = value.trim() || 'OMNIOFFICE-2026';

  if (typeof document !== 'undefined' && typeof document.createElement === 'function') {
    const canvas = document.createElement('canvas');
    JsBarcode(canvas, cleanValue, {
      format,
      lineColor: '#1E2430',
      background: '#FFFFFF',
      width: 2,
      height: 68,
      displayValue: true,
      fontSize: 14,
      margin: 10,
    });
    return canvas.toDataURL('image/png');
  }

  // Headless Node fallback: validate encoding via JsBarcode into a lightweight virtual SVG collector
  const rects: string[] = [];
  let svgWidth = 220;
  let svgHeight = 84;
  const mockSvg = {
    setAttribute: (k: string, v: string) => {
      if (k === 'width') svgWidth = parseInt(v, 10) || svgWidth;
      if (k === 'height') svgHeight = parseInt(v, 10) || svgHeight;
    },
    appendChild: (node: { attrs?: Record<string, string> }) => {
      if (node.attrs?.x && node.attrs?.width) {
        rects.push(
          `<rect x="${node.attrs.x}" y="${node.attrs.y || '0'}" width="${node.attrs.width}" height="${node.attrs.height || '60'}" fill="#1E2430"/>`
        );
      }
    },
    childNodes: [],
    ownerDocument: {
      createElementNS: () => {
        const attrs: Record<string, string> = {};
        return {
          attrs,
          setAttribute: (k: string, v: string) => {
            attrs[k] = v;
          },
          appendChild: () => undefined,
        };
      },
      createTextNode: () => ({}),
    },
  };
  try {
    JsBarcode(mockSvg as unknown as SVGElement, cleanValue, {
      format,
      displayValue: false,
      height: 64,
    });
  } catch {
    // Fallback to simple CODE128 bar representation if format constraints fail
    JsBarcode(mockSvg as unknown as SVGElement, cleanValue, {
      format: 'CODE128',
      displayValue: false,
      height: 64,
    });
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${svgWidth}" height="${svgHeight}"><rect width="100%" height="100%" fill="#FFFFFF"/>${rects.join('')}</svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}
