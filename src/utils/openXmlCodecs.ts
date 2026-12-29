import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import {
  colIndexToLetter,
  evaluateCellValue,
  letterToColIndex,
  type CellGrid,
} from './formulaEngine';

export interface SlideDocumentItem {
  id: string;
  title: string;
  subtitle: string;
  body: string;
  notes?: string;
  layout?: 'title' | 'bullets' | 'two-col' | 'metrics' | 'timeline' | 'chart' | 'table';
  imageDataUrl?: string;
  transition?: 'none' | 'fade' | 'slide' | 'zoom';
  hidden?: boolean;
  equationLatex?: string;
  bgGradient?: 'none' | 'ocean' | 'sunset' | 'graphite' | 'emerald';
}

export interface ExcelSheetData {
  id: string;
  name: string;
  grid: CellGrid;
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(text: string): string {
  return text
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

/**
 * Generates a valid OpenXML .xlsx workbook archive using JSZip
 * (compatible with Microsoft Excel, LibreOffice Calc, and Google Sheets).
 */
export async function buildXlsxBlob(sheets: ExcelSheetData[]): Promise<Blob> {
  const safeSheets = sheets.length > 0 ? sheets : [{ id: 'sheet-1', name: 'Лист 1', grid: {} }];
  const zip = new JSZip();

  const sheetOverrides = safeSheets
    .map(
      (_, idx) =>
        `  <Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('\n');

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
${sheetOverrides}
</Types>`
  );

  zip.folder('_rels')?.file(
    '.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );

  const wbSheetsXml = safeSheets
    .map(
      (sh, idx) =>
        `    <sheet name="${escapeXml(sh.name.slice(0, 31) || `Лист ${idx + 1}`)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`
    )
    .join('\n');

  const wbRelsXml = safeSheets
    .map(
      (_, idx) =>
        `  <Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`
    )
    .join('\n');

  const xlFolder = zip.folder('xl');
  xlFolder?.file(
    'workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
${wbSheetsXml}
  </sheets>
</workbook>`
  );

  xlFolder?.folder('_rels')?.file(
    'workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${wbRelsXml}
</Relationships>`
  );

  const wsFolder = xlFolder?.folder('worksheets');
  safeSheets.forEach((sheet, idx) => {
    const rowMap = new Map<number, Array<{ colIdx: number; ref: string; raw: string }>>();
    for (const [ref, raw] of Object.entries(sheet.grid)) {
      if (!raw) continue;
      const match = /^([A-Z]+)(\d+)$/i.exec(ref);
      if (!match) continue;
      const colIdx = letterToColIndex(match[1]);
      const rowNum = Number(match[2]);
      if (colIdx < 0 || !Number.isFinite(rowNum)) continue;
      if (!rowMap.has(rowNum)) rowMap.set(rowNum, []);
      rowMap.get(rowNum)!.push({ colIdx, ref: ref.toUpperCase(), raw });
    }

    const sortedRowNums = Array.from(rowMap.keys()).sort((a, b) => a - b);
    const rowsXml = sortedRowNums
      .map((rNum) => {
        const cells = rowMap
          .get(rNum)!
          .sort((a, b) => a.colIdx - b.colIdx)
          .map(({ ref, raw }) => {
            if (raw.startsWith('=')) {
              const computed = evaluateCellValue(ref, sheet.grid);
              const isNum = computed !== '' && !Number.isNaN(Number(computed));
              return isNum
                ? `<c r="${ref}"><f>${escapeXml(raw.slice(1))}</f><v>${escapeXml(computed)}</v></c>`
                : `<c r="${ref}" t="str"><f>${escapeXml(raw.slice(1))}</f><v>${escapeXml(computed)}</v></c>`;
            }
            const asNum = Number(raw);
            if (raw.trim() !== '' && Number.isFinite(asNum)) {
              return `<c r="${ref}"><v>${asNum}</v></c>`;
            }
            return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(raw)}</t></is></c>`;
          })
          .join('');
        return `    <row r="${rNum}">${cells}</row>`;
      })
      .join('\n');

    wsFolder?.file(
      `sheet${idx + 1}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
${rowsXml}
  </sheetData>
</worksheet>`
    );
  });

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/**
 * Builds a real .xlsx or LibreOffice .ods workbook using the SheetJS (xlsx) open-source donor engine.
 * Preserves live formulas AND pre-computed cached values for instant opening in Excel / LibreOffice Calc.
 */
export async function buildSpreadsheetBlob(
  sheets: ExcelSheetData[],
  format: 'xlsx' | 'ods' = 'xlsx'
): Promise<Blob> {
  const safeSheets = sheets.length > 0 ? sheets : [{ id: 'sheet-1', name: 'Лист 1', grid: {} }];
  const wb = XLSX.utils.book_new();

  safeSheets.forEach((sheet, idx) => {
    const ws: XLSX.WorkSheet = {};
    let maxRow = 0;
    let maxCol = 0;

    for (const [refRaw, raw] of Object.entries(sheet.grid)) {
      if (!raw) continue;
      const m = /^([A-Z]+)(\d+)$/i.exec(refRaw.trim());
      if (!m) continue;
      const ref = refRaw.toUpperCase();
      const cIdx = letterToColIndex(m[1]);
      const rIdx = Number(m[2]) - 1;
      if (cIdx < 0 || rIdx < 0) continue;
      if (rIdx > maxRow) maxRow = rIdx;
      if (cIdx > maxCol) maxCol = cIdx;

      if (raw.startsWith('=')) {
        const computed = evaluateCellValue(ref, sheet.grid);
        const asNum = Number(computed);
        if (computed !== '' && Number.isFinite(asNum)) {
          ws[ref] = { t: 'n', v: asNum, f: raw.slice(1) };
        } else {
          ws[ref] = { t: 's', v: computed, f: raw.slice(1) };
        }
      } else {
        const asNum = Number(raw);
        if (raw.trim() !== '' && Number.isFinite(asNum)) {
          ws[ref] = { t: 'n', v: asNum };
        } else {
          ws[ref] = { t: 's', v: raw };
        }
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(0, maxRow), c: Math.max(0, maxCol) },
    });

    const safeName = (sheet.name || `Лист ${idx + 1}`).replace(/[\\/?*[\]:]/g, '').slice(0, 31) || `Лист ${idx + 1}`;
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  });

  const out = XLSX.write(wb, {
    bookType: format,
    type: 'array',
  }) as ArrayBuffer;

  const mime =
    format === 'ods'
      ? 'application/vnd.oasis.opendocument.spreadsheet'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  return new Blob([out], { type: mime });
}

/**
 * Parses .xlsx, legacy .xls, LibreOffice .ods, and .csv files using SheetJS (xlsx) donor engine,
 * with fallback to the native JSZip OpenXML parser.
 */
export async function parseXlsxBuffer(buffer: ArrayBuffer): Promise<ExcelSheetData[]> {
  try {
    const wb = XLSX.read(buffer, {
      type: 'array',
      cellFormula: true,
      cellDates: false,
      cellNF: false,
    });
    if (wb.SheetNames && wb.SheetNames.length > 0) {
      const parsedSheets: ExcelSheetData[] = wb.SheetNames.map((sheetName, idx) => {
        const ws = wb.Sheets[sheetName];
        const grid: CellGrid = {};
        if (ws) {
          for (const key of Object.keys(ws)) {
            if (key.startsWith('!')) continue;
            const cell = ws[key] as XLSX.CellObject | undefined;
            if (!cell) continue;
            if (cell.f) {
              grid[key.toUpperCase()] = `=${cell.f}`;
            } else if (cell.v !== undefined && cell.v !== null) {
              grid[key.toUpperCase()] = String(cell.v);
            }
          }
        }
        return {
          id: `sheet-imp-${idx + 1}-${Date.now()}`,
          name: sheetName || `Лист ${idx + 1}`,
          grid,
        };
      });
      if (parsedSheets.length > 0) return parsedSheets;
    }
  } catch {
    // Fallback cleanly to JSZip OpenXML parser below
  }

  const zip = await JSZip.loadAsync(buffer);
  const sharedStrings: string[] = [];

  const ssFile = zip.file('xl/sharedStrings.xml');
  if (ssFile) {
    const ssXml = await ssFile.async('string');
    const siMatches = ssXml.match(/<si[\s\S]*?<\/si>/g) ?? [];
    for (const si of siMatches) {
      const texts = Array.from(si.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)).map((m) =>
        unescapeXml(m[1])
      );
      sharedStrings.push(texts.join(''));
    }
  }

  const sheetNames: string[] = [];
  const wbFile = zip.file('xl/workbook.xml');
  if (wbFile) {
    const wbXml = await wbFile.async('string');
    for (const m of wbXml.matchAll(/<sheet[^>]*name="([^"]+)"/g)) {
      sheetNames.push(unescapeXml(m[1]));
    }
  }

  const sheetFiles = Object.keys(zip.files)
    .filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
    .sort((a, b) => {
      const na = Number(a.match(/(\d+)/)?.[1] || 0);
      const nb = Number(b.match(/(\d+)/)?.[1] || 0);
      return na - nb;
    });

  const sheets: ExcelSheetData[] = [];
  for (let i = 0; i < sheetFiles.length; i += 1) {
    const xml = await zip.file(sheetFiles[i])!.async('string');
    const grid: CellGrid = {};
    const cellRegex = /<c\s+([^>]*)>([\s\S]*?)<\/c>/g;
    for (const match of xml.matchAll(cellRegex)) {
      const attrs = match[1];
      const inner = match[2];
      const refMatch = /r="([A-Z]+\d+)"/i.exec(attrs);
      if (!refMatch) continue;
      const ref = refMatch[1].toUpperCase();
      const typeMatch = /t="([^"]+)"/.exec(attrs);
      const cellType = typeMatch ? typeMatch[1] : '';

      const fMatch = /<f[^>]*>([\s\S]*?)<\/f>/.exec(inner);
      if (fMatch) {
        grid[ref] = `=${unescapeXml(fMatch[1])}`;
        continue;
      }

      if (cellType === 'inlineStr') {
        const tMatch = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner);
        if (tMatch) grid[ref] = unescapeXml(tMatch[1]);
      } else if (cellType === 's') {
        const vMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
        const idx = vMatch ? Number(vMatch[1]) : -1;
        if (idx >= 0 && sharedStrings[idx] !== undefined) {
          grid[ref] = sharedStrings[idx];
        }
      } else {
        const vMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) grid[ref] = unescapeXml(vMatch[1]);
      }
    }

    sheets.push({
      id: `sheet-imp-${i + 1}-${Date.now()}`,
      name: sheetNames[i] || `Лист ${i + 1}`,
      grid,
    });
  }

  return sheets.length > 0 ? sheets : [{ id: 'sheet-1', name: 'Лист 1', grid: {} }];
}

/**
 * Parses CSV text into a CellGrid (handles quoted fields and commas/semicolons).
 */
export function parseCsvToGrid(csvText: string): CellGrid {
  const grid: CellGrid = {};
  const lines = csvText.split(/\r?\n/).filter((l) => l.trim().length > 0);
  if (lines.length === 0) return grid;

  const firstLine = lines[0];
  const delimiter =
    (firstLine.match(/;/g)?.length || 0) > (firstLine.match(/,/g)?.length || 0) ? ';' : ',';

  lines.forEach((line, rIdx) => {
    const cells: string[] = [];
    let current = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i += 1) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          current += '"';
          i += 1;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === delimiter && !inQuotes) {
        cells.push(current);
        current = '';
      } else {
        current += ch;
      }
    }
    cells.push(current);

    cells.forEach((val, cIdx) => {
      if (cIdx < 26) {
        const ref = `${colIndexToLetter(cIdx)}${rIdx + 1}`;
        grid[ref] = val.trim();
      }
    });
  });

  return grid;
}

/**
 * Generates a valid OpenXML .pptx presentation archive using JSZip
 * (compatible with Microsoft PowerPoint, LibreOffice Impress, and Google Slides).
 */
export async function buildPptxBlob(slides: SlideDocumentItem[]): Promise<Blob> {
  const safeSlides =
    slides.length > 0
      ? slides
      : [{ id: 's1', title: 'Презентация OmniOffice', subtitle: '', body: '' }];

  const zip = new JSZip();

  const slideOverrides = safeSlides
    .map(
      (_, idx) =>
        `  <Override PartName="/ppt/slides/slide${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    )
    .join('\n');

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
${slideOverrides}
</Types>`
  );

  zip.folder('_rels')?.file(
    '.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
  );

  const sldIdList = safeSlides
    .map((_, idx) => `    <p:sldId id="${256 + idx}" r:id="rId${idx + 1}"/>`)
    .join('\n');

  const presRels = safeSlides
    .map(
      (_, idx) =>
        `  <Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${idx + 1}.xml"/>`
    )
    .join('\n');

  const pptFolder = zip.folder('ppt');
  pptFolder?.file(
    'presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
${sldIdList}
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`
  );

  pptFolder?.folder('_rels')?.file(
    'presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${presRels}
</Relationships>`
  );

  const slidesFolder = pptFolder?.folder('slides');
  safeSlides.forEach((sl, idx) => {
    const bodyParagraphs = (sl.body || '')
      .split(/\r?\n/)
      .map(
        (line) =>
          `<a:p><a:r><a:rPr lang="ru-RU" sz="1800"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
      )
      .join('');

    slidesFolder?.file(
      `slide${idx + 1}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="571500"/><a:ext cx="10820400" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ru-RU" sz="3200" b="1"/><a:t>${escapeXml(sl.title)}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Subtitle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="1750000"/><a:ext cx="10820400" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ru-RU" sz="1600"/><a:t>${escapeXml(sl.subtitle)}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="2500000"/><a:ext cx="10820400" cy="3700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>${bodyParagraphs}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`
    );
  });

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
}

/**
 * Parses an OpenXML .pptx archive into editable SlideDocumentItem[] objects.
 */
export async function parsePptxBuffer(buffer: ArrayBuffer): Promise<SlideDocumentItem[]> {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
    .sort((a, b) => {
      const na = Number(a.match(/(\d+)/)?.[1] || 0);
      const nb = Number(b.match(/(\d+)/)?.[1] || 0);
      return na - nb;
    });

  const slides: SlideDocumentItem[] = [];
  for (let i = 0; i < slideFiles.length; i += 1) {
    const xml = await zip.file(slideFiles[i])!.async('string');
    const shapeTexts: string[] = [];
    for (const sp of xml.matchAll(/<p:txBody>([\s\S]*?)<\/p:txBody>/g)) {
      const paras = Array.from(sp[1].matchAll(/<a:p>([\s\S]*?)<\/a:p>/g))
        .map((p) =>
          Array.from(p[1].matchAll(/<a:t>([\s\S]*?)<\/a:t>/g))
            .map((t) => unescapeXml(t[1]))
            .join('')
        )
        .filter((line) => line.length > 0);
      if (paras.length > 0) shapeTexts.push(paras.join('\n'));
    }

    slides.push({
      id: `slide-imp-${i + 1}-${Date.now()}`,
      title: shapeTexts[0] || `Слайд ${i + 1}`,
      subtitle: shapeTexts.length >= 3 ? shapeTexts[1] : '',
      body: shapeTexts.length >= 3 ? shapeTexts.slice(2).join('\n') : shapeTexts.slice(1).join('\n'),
    });
  }

  return slides;
}
