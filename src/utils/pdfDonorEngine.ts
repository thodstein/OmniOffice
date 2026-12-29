import { PDFDocument, StandardFonts, rgb, degrees } from 'pdf-lib';

function transliterateForWinAnsi(input: string): string {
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

function wrapLines(text: string, maxChars: number): string[] {
  const out: string[] = [];
  for (const rawLine of text.split(/\r?\n/)) {
    const trimmed = rawLine.trim();
    if (!trimmed) {
      out.push('');
      continue;
    }
    const words = trimmed.split(/\s+/);
    let current = '';
    for (const w of words) {
      if ((current + ' ' + w).trim().length > maxChars) {
        if (current) out.push(current);
        current = w;
      } else {
        current = current ? `${current} ${w}` : w;
      }
    }
    if (current) out.push(current);
  }
  return out;
}

/**
 * Generates a real binary A4 PDF using the open-source `pdf-lib` donor engine.
 * In browser environments, renders crisp high-DPI Cyrillic pages via offscreen canvas and embeds them
 * into native PDF pages (preserving full Russian typography & watermark). In Node/headless tests,
 * writes WinAnsi text pages directly with `pdf-lib`.
 */
export async function buildNativePdfBlob(options: {
  title: string;
  plainText: string;
  watermark?: string;
  footerText?: string;
}): Promise<Blob> {
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(transliterateForWinAnsi(options.title || 'OmniOffice Document'));
  pdfDoc.setCreator('OmniOffice (Rust + pdf-lib)');

  const canUseCanvas =
    typeof document !== 'undefined' && typeof document.createElement === 'function';

  if (canUseCanvas) {
    const pageWidthPx = 1240;
    const pageHeightPx = 1754; // A4 @ 150dpi
    const marginX = 96;
    const topY = 120;
    const lineHeight = 34;
    const maxLinesPerPage = 42;

    const lines = wrapLines(options.plainText || options.title, 74);
    const totalPages = Math.max(1, Math.ceil(lines.length / maxLinesPerPage));

    for (let p = 0; p < totalPages; p += 1) {
      const canvas = document.createElement('canvas');
      canvas.width = pageWidthPx;
      canvas.height = pageHeightPx;
      const ctx = canvas.getContext('2d');
      if (!ctx) break;

      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, pageWidthPx, pageHeightPx);

      // Subtle top brand bar
      ctx.fillStyle = '#185ABD';
      ctx.fillRect(0, 0, pageWidthPx, 10);

      // Optional diagonal watermark
      if (options.watermark?.trim()) {
        ctx.save();
        ctx.translate(pageWidthPx / 2, pageHeightPx / 2);
        ctx.rotate(-Math.PI / 6);
        ctx.font = 'bold 88px Manrope, Arial, sans-serif';
        ctx.fillStyle = 'rgba(24, 90, 189, 0.08)';
        ctx.textAlign = 'center';
        ctx.fillText(options.watermark.trim().slice(0, 32), 0, 0);
        ctx.restore();
      }

      // Header on page 1
      let y = topY;
      if (p === 0) {
        ctx.fillStyle = '#1E2430';
        ctx.font = 'bold 40px Manrope, Arial, sans-serif';
        ctx.fillText((options.title || 'Документ OmniOffice').slice(0, 48), marginX, y);
        y += 22;
        ctx.strokeStyle = '#D8DDE6';
        ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.moveTo(marginX, y);
        ctx.lineTo(pageWidthPx - marginX, y);
        ctx.stroke();
        y += 50;
      }

      ctx.fillStyle = '#1E2430';
      ctx.font = '24px Manrope, Arial, sans-serif';
      const chunk = lines.slice(p * maxLinesPerPage, (p + 1) * maxLinesPerPage);
      for (const line of chunk) {
        if (y > pageHeightPx - 120) break;
        ctx.fillText(line, marginX, y);
        y += lineHeight;
      }

      // Footer & page numbering
      ctx.fillStyle = '#64748B';
      ctx.font = '20px Manrope, Arial, sans-serif';
      ctx.fillText(
        options.footerText || 'OmniOffice (Rust + pdf-lib)',
        marginX,
        pageHeightPx - 54
      );
      ctx.textAlign = 'right';
      ctx.fillText(`Стр. ${p + 1} / ${totalPages}`, pageWidthPx - marginX, pageHeightPx - 54);
      ctx.textAlign = 'left';

      const pngDataUrl = canvas.toDataURL('image/png');
      const pngBytes = await fetch(pngDataUrl).then((r) => r.arrayBuffer());
      const embeddedPng = await pdfDoc.embedPng(pngBytes);
      const pdfPage = pdfDoc.addPage([595.28, 841.89]); // A4 points
      pdfPage.drawImage(embeddedPng, {
        x: 0,
        y: 0,
        width: 595.28,
        height: 841.89,
      });
    }
  } else {
    const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
    const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
    const page = pdfDoc.addPage([595.28, 841.89]);
    page.drawText(transliterateForWinAnsi(options.title || 'OmniOffice Document'), {
      x: 50,
      y: 780,
      size: 16,
      font: boldFont,
      color: rgb(0.09, 0.35, 0.74),
    });

    const lines = wrapLines(transliterateForWinAnsi(options.plainText || ''), 82).slice(0, 42);
    let y = 745;
    for (const line of lines) {
      page.drawText(line, { x: 50, y, size: 11, font, color: rgb(0.12, 0.14, 0.19) });
      y -= 16;
    }

    if (options.watermark?.trim()) {
      page.drawText(transliterateForWinAnsi(options.watermark.trim()), {
        x: 140,
        y: 360,
        size: 44,
        font: boldFont,
        color: rgb(0.85, 0.88, 0.94),
        rotate: degrees(35),
      });
    }
  }

  const pdfBytes = await pdfDoc.save();
  return new Blob([pdfBytes as unknown as BlobPart], { type: 'application/pdf' });
}

/**
 * Merges multiple PDF ArrayBuffers into a single PDF using `pdf-lib`,
 * optionally stamping a diagonal watermark and sequential page numbers.
 */
export async function mergePdfBuffers(
  buffers: ArrayBuffer[],
  options?: { watermark?: string; addPageNumbers?: boolean }
): Promise<{ blob: Blob; pageCount: number }> {
  const merged = await PDFDocument.create();
  merged.setCreator('OmniOffice PDF Studio (pdf-lib)');

  for (const buf of buffers) {
    const src = await PDFDocument.load(buf, { ignoreEncryption: true });
    const indices = src.getPageIndices();
    const copied = await merged.copyPages(src, indices);
    for (const page of copied) {
      merged.addPage(page);
    }
  }

  const pages = merged.getPages();
  const font = await merged.embedFont(StandardFonts.HelveticaBold);
  const watermarkSafe = options?.watermark?.trim()
    ? transliterateForWinAnsi(options.watermark.trim()).slice(0, 36)
    : '';

  pages.forEach((page, idx) => {
    const { width, height } = page.getSize();
    if (watermarkSafe) {
      page.drawText(watermarkSafe, {
        x: width * 0.18,
        y: height * 0.44,
        size: 42,
        font,
        color: rgb(0.1, 0.35, 0.74),
        opacity: 0.15,
        rotate: degrees(35),
      });
    }
    if (options?.addPageNumbers) {
      page.drawText(`${idx + 1} / ${pages.length}`, {
        x: width - 68,
        y: 22,
        size: 10,
        font,
        color: rgb(0.35, 0.4, 0.48),
      });
    }
  });

  const saved = await merged.save();
  return {
    blob: new Blob([saved as unknown as BlobPart], { type: 'application/pdf' }),
    pageCount: pages.length,
  };
}
