import JSZip from 'jszip';
import { marked } from 'marked';
import TurndownService from 'turndown';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { colIndexToLetter, letterToColIndex, type CellGrid } from './formulaEngine';
import {
  exportGridToXml,
  exportGridToYaml,
  parseStructuredDataToGrid,
} from './structuredDataDonor';
import { buildRichDocxBlob, parseDocxToRichHtml } from './richDocxCodec';
import { buildXlsxBlob, parseCsvToGrid, parseXlsxBuffer } from './openXmlCodecs';
import { extractPdfTextToWordHtml } from './pdfReaderDonor';

export type BatchTargetFormat =
  | 'docx'
  | 'xlsx'
  | 'pdf'
  | 'md'
  | 'html'
  | 'csv'
  | 'json'
  | 'yaml'
  | 'xml';

export interface BatchInputItem {
  name: string;
  buffer: ArrayBuffer;
}

export interface BatchConvertedItem {
  sourceName: string;
  outputName: string;
  sizeBytes: number;
  bytes: Uint8Array;
}

const turndown = new TurndownService({ headingStyle: 'atx' });

function stripTagsToPlain(html: string): string {
  return (html || '')
    .replace(/<\/(p|div|h1|h2|h3|li|tr)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function getExt(name: string): string {
  const idx = name.lastIndexOf('.');
  return idx >= 0 ? name.slice(idx + 1).toLowerCase() : '';
}

function replaceExt(name: string, ext: string): string {
  const base = name.replace(/\.[^.]+$/, '') || 'converted';
  return ext ? `${base}.${ext}` : base;
}

function transliterateForPdf(input: string): string {
  const map: Record<string, string> = {
    А: 'A', Б: 'B', В: 'V', Г: 'G', Д: 'D', Е: 'E', Ё: 'E', Ж: 'Zh', З: 'Z', И: 'I', Й: 'Y',
    К: 'K', Л: 'L', М: 'M', Н: 'N', О: 'O', П: 'P', Р: 'R', С: 'S', Т: 'T', У: 'U', Ф: 'F',
    Х: 'Kh', Ц: 'Ts', Ч: 'Ch', Ш: 'Sh', Щ: 'Shch', Ъ: '', Ы: 'Y', Ь: '', Э: 'E', Ю: 'Yu', Я: 'Ya',
    а: 'a', б: 'b', в: 'v', г: 'g', д: 'd', е: 'e', ё: 'e', ж: 'zh', з: 'z', и: 'i', й: 'y',
    к: 'k', л: 'l', м: 'm', н: 'n', о: 'o', п: 'p', р: 'r', с: 's', т: 't', у: 'u', ф: 'f',
    х: 'kh', ц: 'ts', ч: 'ch', ш: 'sh', щ: 'shch', ъ: '', ы: 'y', ь: '', э: 'e', ю: 'yu', я: 'ya',
    '—': '-', '–': '-', '«': '"', '»': '"', '№': '#', '₽': 'RUB',
  };
  return Array.from(input)
    .map((ch) => map[ch] ?? (ch.charCodeAt(0) >= 32 && ch.charCodeAt(0) <= 126 ? ch : ' '))
    .join('');
}

function gridToRecords(grid: CellGrid): Record<string, string>[] {
  const rowsMap = new Map<number, Map<number, string>>();
  let maxCol = 0;
  for (const [ref, rawVal] of Object.entries(grid)) {
    const m = /^([A-Z]+)(\d+)$/i.exec(ref);
    if (!m) continue;
    const cIdx = letterToColIndex(m[1]);
    const rNum = Number(m[2]);
    if (cIdx < 0 || !Number.isFinite(rNum)) continue;
    if (cIdx > maxCol) maxCol = cIdx;
    if (!rowsMap.has(rNum)) rowsMap.set(rNum, new Map());
    rowsMap.get(rNum)!.set(cIdx, String(rawVal ?? ''));
  }

  const rowNums = Array.from(rowsMap.keys()).sort((a, b) => a - b);
  if (rowNums.length === 0) return [];

  const headerRow = rowsMap.get(rowNums[0]) ?? new Map<number, string>();
  const headers: string[] = [];
  for (let c = 0; c <= maxCol; c++) {
    headers.push((headerRow.get(c) || '').trim() || `Col_${c + 1}`);
  }

  const records: Record<string, string>[] = [];
  for (let idx = 1; idx < rowNums.length; idx++) {
    const row = rowsMap.get(rowNums[idx])!;
    const rec: Record<string, string> = {};
    headers.forEach((h, c) => {
      rec[h] = row.get(c) ?? '';
    });
    records.push(rec);
  }
  return records;
}

function recordsToGrid(records: Record<string, string>[]): CellGrid {
  const grid: CellGrid = {};
  if (records.length === 0) return grid;
  const headerSet = new Set<string>();
  for (const rec of records) {
    for (const k of Object.keys(rec)) headerSet.add(k);
  }
  const headers = Array.from(headerSet);
  headers.forEach((h, cIdx) => {
    grid[`${colIndexToLetter(cIdx)}1`] = h;
  });
  records.forEach((rec, rIdx) => {
    headers.forEach((h, cIdx) => {
      grid[`${colIndexToLetter(cIdx)}${rIdx + 2}`] = String(rec[h] ?? '');
    });
  });
  return grid;
}

function recordsToCsv(records: Record<string, string>[]): string {
  if (records.length === 0) return '';
  const headers = Object.keys(records[0]);
  const esc = (v: string) => {
    const s = String(v ?? '');
    return /[;"\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const lines = [
    headers.map(esc).join(';'),
    ...records.map((rec) => headers.map((h) => esc(rec[h] ?? '')).join(';')),
  ];
  return lines.join('\n');
}

export async function convertSingleDocument(
  item: BatchInputItem,
  target: BatchTargetFormat
): Promise<BatchConvertedItem> {
  const srcExt = getExt(item.name);
  const dec = new TextDecoder('utf-8');
  const enc = new TextEncoder();

  const tryLoadRows = async (): Promise<Record<string, string>[] | null> => {
    if (srcExt === 'xlsx' || srcExt === 'xls' || srcExt === 'ods') {
      const sheets = await parseXlsxBuffer(item.buffer);
      if (sheets.length > 0) {
        return gridToRecords(sheets[0].grid);
      }
      return [];
    }
    const text = dec.decode(item.buffer);
    if (srcExt === 'csv' || srcExt === 'tsv') {
      const normalizedCsv = srcExt === 'tsv' ? text.replace(/\t/g, ';') : text;
      return gridToRecords(parseCsvToGrid(normalizedCsv));
    }
    if (srcExt === 'yaml' || srcExt === 'yml' || srcExt === 'xml' || srcExt === 'json') {
      const structured = parseStructuredDataToGrid(text, srcExt);
      return gridToRecords(structured.grid);
    }
    return null;
  };

  if (target === 'xlsx' || target === 'csv' || target === 'yaml' || target === 'xml' || target === 'json') {
    let rows = await tryLoadRows();
    if (!rows) {
      const rawText =
        srcExt === 'docx'
          ? stripTagsToPlain(await parseDocxToRichHtml(item.buffer))
          : srcExt === 'pdf'
            ? (await extractPdfTextToWordHtml(item.buffer, item.name)).plainText
            : dec.decode(item.buffer);
      rows = rawText
        .split(/\r?\n/)
        .map((line: string) => line.trim())
        .filter(Boolean)
        .map((line: string, i: number) => ({ Строка: String(i + 1), Содержание: line }));
    }

    if (target === 'xlsx') {
      const grid = recordsToGrid(rows);
      const blob = await buildXlsxBlob([{ id: 'sheet-1', name: 'Converted', grid }]);
      const bytes = new Uint8Array(await blob.arrayBuffer());
      return {
        sourceName: item.name,
        outputName: replaceExt(item.name, 'xlsx'),
        sizeBytes: bytes.byteLength,
        bytes,
      };
    }

    const baseTitle = replaceExt(item.name, '');
    let outStr = '';
    if (target === 'csv') outStr = recordsToCsv(rows);
    else if (target === 'yaml') outStr = exportGridToYaml(baseTitle, rows);
    else if (target === 'xml') outStr = exportGridToXml(baseTitle, rows);
    else outStr = JSON.stringify(rows, null, 2);

    const bytes = enc.encode(outStr);
    return {
      sourceName: item.name,
      outputName: replaceExt(item.name, target),
      sizeBytes: bytes.byteLength,
      bytes,
    };
  }

  // Document targets (docx, pdf, md, html)
  let html = '';
  let plainText = '';
  if (srcExt === 'docx') {
    html = await parseDocxToRichHtml(item.buffer);
    plainText = stripTagsToPlain(html);
  } else if (srcExt === 'pdf') {
    const parsed = await extractPdfTextToWordHtml(item.buffer, item.name);
    html = parsed.richHtml;
    plainText = parsed.plainText;
  } else if (srcExt === 'md') {
    const md = dec.decode(item.buffer);
    html = String(await marked.parse(md));
    plainText = md;
  } else if (srcExt === 'html' || srcExt === 'htm') {
    html = dec.decode(item.buffer);
    plainText = stripTagsToPlain(html);
  } else {
    const maybeRows = await tryLoadRows();
    if (maybeRows && maybeRows.length > 0) {
      const headers = Object.keys(maybeRows[0]);
      html = `<table><thead><tr>${headers.map((h) => `<th>${h}</th>`).join('')}</tr></thead><tbody>${maybeRows
        .map((r) => `<tr>${headers.map((h) => `<td>${r[h] ?? ''}</td>`).join('')}</tr>`)
        .join('')}</tbody></table>`;
      plainText = recordsToCsv(maybeRows);
    } else {
      plainText = dec.decode(item.buffer);
      html = plainText
        .split(/\r?\n/)
        .map((l: string) => `<p>${l || '&nbsp;'}</p>`)
        .join('\n');
    }
  }

  if (target === 'docx') {
    const blob = await buildRichDocxBlob(replaceExt(item.name, ''), html || `<p>${plainText}</p>`);
    const bytes = new Uint8Array(await blob.arrayBuffer());
    return {
      sourceName: item.name,
      outputName: replaceExt(item.name, 'docx'),
      sizeBytes: bytes.byteLength,
      bytes,
    };
  }

  if (target === 'pdf') {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const page = doc.addPage([595, 842]);
    const safeLines = transliterateForPdf(plainText || item.name)
      .split(/\r?\n/)
      .slice(0, 42);
    let y = 790;
    for (const line of safeLines) {
      page.drawText(line.slice(0, 92), {
        x: 42,
        y,
        size: 10,
        font,
        color: rgb(0.12, 0.14, 0.19),
      });
      y -= 16;
      if (y < 42) break;
    }
    const pdfBytes = await doc.save({ useObjectStreams: true });
    const bytes = new Uint8Array(pdfBytes);
    return {
      sourceName: item.name,
      outputName: replaceExt(item.name, 'pdf'),
      sizeBytes: bytes.byteLength,
      bytes,
    };
  }

  if (target === 'md') {
    const md = turndown.turndown(html || `<p>${plainText}</p>`);
    const bytes = enc.encode(md);
    return {
      sourceName: item.name,
      outputName: replaceExt(item.name, 'md'),
      sizeBytes: bytes.byteLength,
      bytes,
    };
  }

  const wrappedHtml = `<!doctype html><html lang="ru"><head><meta charset="utf-8"><title>${item.name}</title></head><body>${html}</body></html>`;
  const bytes = enc.encode(wrappedHtml);
  return {
    sourceName: item.name,
    outputName: replaceExt(item.name, 'html'),
    sizeBytes: bytes.byteLength,
    bytes,
  };
}

export async function runBatchConversionZip(
  items: BatchInputItem[],
  target: BatchTargetFormat
): Promise<{ converted: BatchConvertedItem[]; zipBlob: Blob }> {
  const converted: BatchConvertedItem[] = [];
  const zip = new JSZip();
  for (const item of items) {
    const out = await convertSingleDocument(item, target);
    converted.push(out);
    zip.file(out.outputName, out.bytes);
  }
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  return { converted, zipBlob };
}
