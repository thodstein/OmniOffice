import JSZip from 'jszip';
import mammoth from 'mammoth';

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

interface RunStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  colorHex?: string;
}

function renderRunXml(text: string, style: RunStyle): string {
  if (!text) return '';
  const rPrParts: string[] = [];
  if (style.bold) rPrParts.push('<w:b/>');
  if (style.italic) rPrParts.push('<w:i/>');
  if (style.underline) rPrParts.push('<w:u w:val="single"/>');
  if (style.strike) rPrParts.push('<w:strike/>');
  if (style.superscript) rPrParts.push('<w:vertAlign w:val="superscript"/>');
  if (style.subscript) rPrParts.push('<w:vertAlign w:val="subscript"/>');
  if (style.colorHex) rPrParts.push(`<w:color w:val="${style.colorHex}"/>`);
  const rPr = rPrParts.length > 0 ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
  return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
}

function extractInlineRuns(node: Node, inherited: RunStyle = {}): string {
  if (node.nodeType === 3) {
    return renderRunXml(node.textContent || '', inherited);
  }
  if (node.nodeType !== 1) return '';
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();
  if (tag === 'br') return '<w:r><w:br/></w:r>';

  const nextStyle: RunStyle = { ...inherited };
  if (tag === 'strong' || tag === 'b') nextStyle.bold = true;
  if (tag === 'em' || tag === 'i') nextStyle.italic = true;
  if (tag === 'u') nextStyle.underline = true;
  if (tag === 's' || tag === 'del' || tag === 'strike') nextStyle.strike = true;
  if (tag === 'sup') nextStyle.superscript = true;
  if (tag === 'sub') nextStyle.subscript = true;

  const colorStyle = el.style?.color;
  if (colorStyle) {
    const rgbMatch = /rgb\((\d+),\s*(\d+),\s*(\d+)\)/.exec(colorStyle);
    if (rgbMatch) {
      nextStyle.colorHex = [rgbMatch[1], rgbMatch[2], rgbMatch[3]]
        .map((n) => Number(n).toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase();
    } else if (/^#[0-9a-f]{6}$/i.test(colorStyle)) {
      nextStyle.colorHex = colorStyle.slice(1).toUpperCase();
    }
  }

  let out = '';
  el.childNodes.forEach((child) => {
    out += extractInlineRuns(child, nextStyle);
  });
  return out;
}

function blockElementToWordXml(el: HTMLElement): string {
  const tag = el.tagName.toLowerCase();

  if (tag === 'h1' || tag === 'h2' || tag === 'h3') {
    const level = tag === 'h1' ? 'Heading1' : tag === 'h2' ? 'Heading2' : 'Heading3';
    const size = tag === 'h1' ? '34' : tag === 'h2' ? '26' : '22';
    const color = tag === 'h2' ? '185ABD' : '111827';
    const runs = extractInlineRuns(el, { bold: true, colorHex: color });
    return `<w:p><w:pPr><w:pStyle w:val="${level}"/><w:spacing w:before="200" w:after="100"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="${size}"/><w:color w:val="${color}"/></w:rPr><w:t xml:space="preserve">${escapeXml(el.textContent || '')}</w:t></w:r></w:p>`;
    void runs;
  }

  if (tag === 'table') {
    const rowsXml: string[] = [];
    el.querySelectorAll('tr').forEach((tr) => {
      const cellsXml: string[] = [];
      tr.querySelectorAll('th, td').forEach((cell) => {
        const isHeader = cell.tagName.toLowerCase() === 'th';
        const shd = isHeader ? '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>' : '';
        const runs = extractInlineRuns(cell, isHeader ? { bold: true } : {});
        cellsXml.push(
          `<w:tc><w:tcPr>${shd}<w:tcMar><w:top w:w="80" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar></w:tcPr><w:p>${runs || '<w:r><w:t></w:t></w:r>'}</w:p></w:tc>`
        );
      });
      if (cellsXml.length > 0) {
        rowsXml.push(`<w:tr>${cellsXml.join('')}</w:tr>`);
      }
    });
    return `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders></w:tblPr>${rowsXml.join('')}</w:tbl>`;
  }

  if (tag === 'ul' || tag === 'ol') {
    const items: string[] = [];
    let index = 1;
    el.querySelectorAll(':scope > li').forEach((li) => {
      const prefix = tag === 'ol' ? `${index}. ` : '• ';
      index += 1;
      const runs = extractInlineRuns(li);
      items.push(
        `<w:p><w:pPr><w:ind w:left="360"/><w:spacing w:after="80"/></w:pPr>${renderRunXml(prefix, { bold: true })}${runs}</w:p>`
      );
    });
    return items.join('');
  }

  if (tag === 'blockquote') {
    const runs = extractInlineRuns(el, { italic: true, colorHex: '475569' });
    return `<w:p><w:pPr><w:ind w:left="480"/><w:pBdr><w:left w:val="single" w:sz="12" w:space="8" w:color="185ABD"/></w:pBdr></w:pPr>${runs}</w:p>`;
  }

  if (tag === 'hr') {
    return '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr></w:pPr></w:p>';
  }

  const align = el.style?.textAlign;
  const jc =
    align === 'center'
      ? '<w:jc w:val="center"/>'
      : align === 'right'
        ? '<w:jc w:val="right"/>'
        : '';
  const runs = extractInlineRuns(el);
  return `<w:p><w:pPr>${jc}<w:spacing w:after="120"/></w:pPr>${runs}</w:p>`;
}

/**
 * Converts TipTap rich HTML directly into an authentic formatted OpenXML .docx Blob
 * preserving headings, bold/italic/underline/strike, colors, tables, lists, and blockquotes.
 */
export async function buildRichDocxBlob(title: string, html: string): Promise<Blob> {
  let bodyXml = '';
  if (typeof DOMParser !== 'undefined') {
    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    doc.body.childNodes.forEach((child) => {
      if (child.nodeType === 1) {
        bodyXml += blockElementToWordXml(child as HTMLElement);
      } else if (child.nodeType === 3 && (child.textContent || '').trim()) {
        bodyXml += `<w:p>${renderRunXml(child.textContent || '', {})}</w:p>`;
      }
    });
  } else {
    const plain = html.replace(/<[^>]+>/g, '\n').split(/\n+/).filter(Boolean);
    bodyXml = plain.map((p) => `<w:p>${renderRunXml(p, {})}</w:p>`).join('');
  }

  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );
  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>${escapeXml(title)}</dc:title>
  <dc:creator>OmniOffice</dc:creator>
</cp:coreProperties>`
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyXml}
    <w:sectPr/>
  </w:body>
</w:document>`
  );

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

/**
 * Converts plain or markdown-like text into clean structured HTML for TipTap WYSIWYG.
 */
export function plainTextToRichHtml(text: string): string {
  const trimmed = text.trim();
  if (!trimmed) return '<p></p>';
  if (/^<(h1|h2|h3|p|ul|ol|table|blockquote)/i.test(trimmed)) {
    return trimmed;
  }

  const lines = trimmed.split(/\r?\n/);
  const blocks: string[] = [];
  for (const line of lines) {
    const t = line.trim();
    if (!t) continue;
    if (t.startsWith('### ')) {
      blocks.push(`<h3>${escapeHtml(t.slice(4))}</h3>`);
    } else if (t.startsWith('## ')) {
      blocks.push(`<h2>${escapeHtml(t.slice(3))}</h2>`);
    } else if (t.startsWith('# ')) {
      blocks.push(`<h1>${escapeHtml(t.slice(2))}</h1>`);
    } else if (t.startsWith('- [ ] ') || t.startsWith('- [x] ')) {
      const checked = t.startsWith('- [x] ');
      blocks.push(
        `<ul data-type="taskList"><li data-type="taskItem" data-checked="${checked}"><p>${escapeHtml(t.slice(6))}</p></li></ul>`
      );
    } else if (t.startsWith('- ') || t.startsWith('• ')) {
      blocks.push(`<ul><li><p>${escapeHtml(t.slice(2))}</p></li></ul>`);
    } else {
      blocks.push(`<p>${escapeHtml(t)}</p>`);
    }
  }
  return blocks.join('');
}

/**
 * Parses a .docx ArrayBuffer directly into semantic HTML (headings, bold, italic, tables, lists, embedded images)
 * powered by the Mammoth.js open-source donor engine with fallback to native OpenXML XML parser.
 */
export async function parseDocxToRichHtml(buffer: ArrayBuffer): Promise<string> {
  try {
    const result = await mammoth.convertToHtml({ arrayBuffer: buffer });
    if (result?.value && result.value.trim().length > 0) {
      return result.value;
    }
  } catch {
    // Fallback cleanly to built-in JSZip OpenXML parser below
  }

  const zip = await JSZip.loadAsync(buffer);
  const docFile = zip.file('word/document.xml');
  if (!docFile) return '<p></p>';
  const xml = await docFile.async('text');

  if (typeof DOMParser === 'undefined') {
    const text = xml.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    return `<p>${escapeHtml(text)}</p>`;
  }

  const parsed = new DOMParser().parseFromString(xml, 'application/xml');
  const body = parsed.getElementsByTagNameNS('*', 'body')[0];
  if (!body) return '<p></p>';

  const renderPara = (pNode: Element): string => {
    const styleEl = pNode.getElementsByTagNameNS('*', 'pStyle')[0];
    const styleVal = styleEl?.getAttribute('w:val') || styleEl?.getAttribute('val') || '';
    const runs = Array.from(pNode.getElementsByTagNameNS('*', 'r'));
    let inner = '';
    for (const r of runs) {
      const textNodes = Array.from(r.getElementsByTagNameNS('*', 't'));
      const txt = textNodes.map((t) => t.textContent || '').join('');
      if (!txt) continue;
      let htmlChunk = escapeHtml(txt);
      const rPr = r.getElementsByTagNameNS('*', 'rPr')[0];
      if (rPr) {
        if (rPr.getElementsByTagNameNS('*', 'b').length > 0) htmlChunk = `<strong>${htmlChunk}</strong>`;
        if (rPr.getElementsByTagNameNS('*', 'i').length > 0) htmlChunk = `<em>${htmlChunk}</em>`;
        if (rPr.getElementsByTagNameNS('*', 'u').length > 0) htmlChunk = `<u>${htmlChunk}</u>`;
        if (rPr.getElementsByTagNameNS('*', 'strike').length > 0) htmlChunk = `<s>${htmlChunk}</s>`;
      }
      inner += htmlChunk;
    }
    if (!inner.trim()) return '';
    if (/Heading1|Title/i.test(styleVal)) return `<h1>${inner}</h1>`;
    if (/Heading2/i.test(styleVal)) return `<h2>${inner}</h2>`;
    if (/Heading3/i.test(styleVal)) return `<h3>${inner}</h3>`;
    return `<p>${inner}</p>`;
  };

  const parts: string[] = [];
  Array.from(body.childNodes).forEach((child) => {
    if (child.nodeType !== 1) return;
    const el = child as Element;
    const local = el.localName;
    if (local === 'p') {
      const html = renderPara(el);
      if (html) parts.push(html);
    } else if (local === 'tbl') {
      const rows = Array.from(el.getElementsByTagNameNS('*', 'tr')).map((tr, rIdx) => {
        const cells = Array.from(tr.getElementsByTagNameNS('*', 'tc')).map((tc) => {
          const cellHtml = Array.from(tc.getElementsByTagNameNS('*', 'p'))
            .map(renderPara)
            .join('');
          const tag = rIdx === 0 ? 'th' : 'td';
          return `<${tag}>${cellHtml || '<p></p>'}</${tag}>`;
        });
        return `<tr>${cells.join('')}</tr>`;
      });
      parts.push(`<table><tbody>${rows.join('')}</tbody></table>`);
    }
  });

  return parts.length > 0 ? parts.join('') : '<p></p>';
}
