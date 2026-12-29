import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import type { SlideDocumentItem } from './openXmlCodecs';

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function transliterateWinAnsi(input: string): string {
  const map: Record<string, string> = {
    А: 'A', Б: 'B', В: 'V', Г: 'G', Д: 'D', Е: 'E', Ё: 'E', Ж: 'Zh', З: 'Z', И: 'I', Й: 'Y',
    К: 'K', Л: 'L', М: 'M', Н: 'N', О: 'O', П: 'P', Р: 'R', С: 'S', Т: 'T', У: 'U', Ф: 'F',
    Х: 'Kh', Ц: 'Ts', Ч: 'Ch', Ш: 'Sh', Щ: 'Shch', Ъ: '', Ы: 'Y', Ь: '', Э: 'E', Ю: 'Yu', Я: 'Ya',
    а: 'a', б: 'b', в: 'v', г: 'g', д: 'd', е: 'e', ё: 'e', ж: 'zh', з: 'z', и: 'i', й: 'y',
    к: 'k', л: 'l', м: 'm', н: 'n', о: 'o', п: 'p', р: 'r', с: 's', т: 't', у: 'u', ф: 'f',
    х: 'kh', ц: 'ts', ч: 'ch', ш: 'sh', щ: 'shch', ъ: '', ы: 'y', ь: '', э: 'e', ю: 'yu', я: 'ya',
    '—': '-', '–': '-', '«': '"', '»': '"', '№': '#', '₽': 'RUB', '•': '*', '…': '...',
  };
  return Array.from(input)
    .map((ch) => map[ch] ?? (ch.charCodeAt(0) <= 255 ? ch : ' '))
    .join('');
}

export interface PdfExtractResult {
  pageCount: number;
  pages: string[];
  plainText: string;
  richHtml: string;
}

/**
 * Extracts multi-page text from any binary PDF file using Mozilla's open-source `pdfjs-dist` donor,
 * returning structured Word-ready HTML with page headings and paragraphs.
 */
export async function extractPdfTextToWordHtml(
  buffer: ArrayBuffer,
  title = 'Импортированный PDF'
): Promise<PdfExtractResult> {
  const pdfjsLib = await import('pdfjs-dist/legacy/build/pdf.mjs');
  if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
    try {
      pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
        'pdfjs-dist/legacy/build/pdf.worker.min.mjs',
        import.meta.url
      ).toString();
    } catch {
      // Fallback gracefully if worker URL cannot be constructed
    }
  }

  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(buffer.slice(0)),
    useWorkerFetch: false,
    useSystemFonts: true,
  });

  const pdfDoc = await loadingTask.promise;
  const pages: string[] = [];

  for (let pageNum = 1; pageNum <= pdfDoc.numPages; pageNum += 1) {
    const page = await pdfDoc.getPage(pageNum);
    const content = await page.getTextContent();
    const lines: string[] = [];
    let currentLine = '';
    let lastY: number | null = null;

    for (const rawItem of content.items) {
      const item = rawItem as { str?: string; transform?: number[]; hasEOL?: boolean };
      if (typeof item.str !== 'string') continue;
      const y = Array.isArray(item.transform) ? Math.round(item.transform[5] ?? 0) : null;
      if (lastY !== null && y !== null && Math.abs(y - lastY) > 6) {
        if (currentLine.trim()) lines.push(currentLine.trim());
        currentLine = item.str;
      } else {
        currentLine = currentLine
          ? `${currentLine}${currentLine.endsWith(' ') || item.str.startsWith(' ') ? '' : ' '}${item.str}`
          : item.str;
      }
      if (item.hasEOL) {
        if (currentLine.trim()) lines.push(currentLine.trim());
        currentLine = '';
      }
      lastY = y;
    }
    if (currentLine.trim()) lines.push(currentLine.trim());
    pages.push(lines.join('\n').trim());
  }

  const plainText = pages.filter(Boolean).join('\n\n');
  const htmlParts: string[] = [`<h1>${escapeHtml(title.replace(/\.pdf$/i, ''))}</h1>`];

  pages.forEach((pageText, idx) => {
    if (pages.length > 1) {
      htmlParts.push(`<h2>Страница ${idx + 1}</h2>`);
    }
    const paragraphs = pageText
      .split(/\n+/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (paragraphs.length === 0) {
      htmlParts.push('<p><em>(Страница без текстового слоя)</em></p>');
    } else {
      for (const p of paragraphs) {
        htmlParts.push(`<p>${escapeHtml(p)}</p>`);
      }
    }
  });

  return {
    pageCount: pdfDoc.numPages,
    pages,
    plainText,
    richHtml: htmlParts.join('\n'),
  };
}

function wrapCanvasText(text: string, maxChars: number): string[] {
  const out: string[] = [];
  for (const raw of text.split(/\r?\n/)) {
    const trimmed = raw.trim();
    if (!trimmed) continue;
    const words = trimmed.split(/\s+/);
    let cur = '';
    for (const w of words) {
      if ((cur + ' ' + w).trim().length > maxChars) {
        if (cur) out.push(cur);
        cur = w;
      } else {
        cur = cur ? `${cur} ${w}` : w;
      }
    }
    if (cur) out.push(cur);
  }
  return out;
}

/**
 * Exports an entire OmniSlides deck into a native 16:9 landscape binary PDF using `pdf-lib`.
 * Uses crisp Cyrillic canvas rendering in browser and WinAnsi vector text fallback in Node.
 */
export async function buildSlidesPdfBlob(
  deckTitle: string,
  slides: SlideDocumentItem[],
  options?: { accentHex?: string; footerText?: string; showSlideNumbers?: boolean }
): Promise<Blob> {
  const visibleSlides = slides.filter((s) => !s.hidden);
  const deck = visibleSlides.length > 0 ? visibleSlides : slides;
  const accentHex = options?.accentHex || '#C43E1C';
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(transliterateWinAnsi(deckTitle || 'OmniSlides Presentation'));
  pdfDoc.setCreator('OmniOffice Slides (pdf-lib)');

  // 16:9 landscape in PDF points: 960 x 540
  const pageW = 960;
  const pageH = 540;
  const canUseCanvas =
    typeof document !== 'undefined' && typeof document.createElement === 'function';

  if (canUseCanvas) {
    for (let idx = 0; idx < deck.length; idx += 1) {
      const slide = deck[idx];
      const canvas = document.createElement('canvas');
      canvas.width = 1600;
      canvas.height = 900;
      const ctx = canvas.getContext('2d');
      if (!ctx) break;

      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, 1600, 900);

      // Top accent stripe
      ctx.fillStyle = accentHex;
      ctx.fillRect(0, 0, 1600, 16);

      // Slide title
      ctx.fillStyle = '#0F172A';
      ctx.font = 'bold 54px Manrope, Arial, sans-serif';
      ctx.fillText((slide.title || `Слайд ${idx + 1}`).slice(0, 52), 88, 128);

      // Subtitle
      if (slide.subtitle?.trim()) {
        ctx.fillStyle = accentHex;
        ctx.font = '600 30px Manrope, Arial, sans-serif';
        ctx.fillText(slide.subtitle.trim().slice(0, 72), 88, 184);
      }

      // Divider
      ctx.strokeStyle = '#E2E8F0';
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(88, 214);
      ctx.lineTo(1512, 214);
      ctx.stroke();

      // Body lines
      ctx.fillStyle = '#334155';
      ctx.font = '28px Manrope, Arial, sans-serif';
      const bodyLines = wrapCanvasText(slide.body || '', 68).slice(0, 12);
      let y = 278;
      for (const line of bodyLines) {
        ctx.fillText(line, 88, y);
        y += 46;
      }

      // Footer & slide number
      ctx.fillStyle = '#64748B';
      ctx.font = '22px Manrope, Arial, sans-serif';
      ctx.fillText(options?.footerText || deckTitle || 'OmniOffice', 88, 854);
      if (options?.showSlideNumbers !== false) {
        ctx.textAlign = 'right';
        ctx.fillText(`${idx + 1} / ${deck.length}`, 1512, 854);
        ctx.textAlign = 'left';
      }

      const pngUrl = canvas.toDataURL('image/png');
      const pngBuf = await fetch(pngUrl).then((r) => r.arrayBuffer());
      const embedded = await pdfDoc.embedPng(pngBuf);
      const pdfPage = pdfDoc.addPage([pageW, pageH]);
      pdfPage.drawImage(embedded, { x: 0, y: 0, width: pageW, height: pageH });
    }
  } else {
    const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
    const bold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
    deck.forEach((slide, idx) => {
      const page = pdfDoc.addPage([pageW, pageH]);
      page.drawRectangle({ x: 0, y: pageH - 10, width: pageW, height: 10, color: rgb(0.77, 0.24, 0.11) });
      page.drawText(transliterateWinAnsi(slide.title || `Slide ${idx + 1}`).slice(0, 60), {
        x: 56,
        y: pageH - 72,
        size: 26,
        font: bold,
        color: rgb(0.06, 0.09, 0.16),
      });
      if (slide.subtitle?.trim()) {
        page.drawText(transliterateWinAnsi(slide.subtitle).slice(0, 82), {
          x: 56,
          y: pageH - 108,
          size: 15,
          font: bold,
          color: rgb(0.77, 0.24, 0.11),
        });
      }
      const lines = wrapCanvasText(transliterateWinAnsi(slide.body || ''), 82).slice(0, 14);
      let y = pageH - 156;
      for (const line of lines) {
        page.drawText(line, { x: 56, y, size: 13, font, color: rgb(0.2, 0.25, 0.33) });
        y -= 24;
      }
      page.drawText(`${idx + 1} / ${deck.length}`, {
        x: pageW - 84,
        y: 26,
        size: 11,
        font,
        color: rgb(0.4, 0.45, 0.54),
      });
    });
  }

  const bytes = await pdfDoc.save();
  return new Blob([bytes as unknown as BlobPart], { type: 'application/pdf' });
}
