import PptxGenJS from 'pptxgenjs';
import type { SlideDocumentItem } from './openXmlCodecs';

export interface ProPptxExportOptions {
  title: string;
  aspectRatio?: '16:9' | '4:3';
  bgHex?: string;
  titleHex?: string;
  bodyHex?: string;
  accentHex?: string;
  masterLogo?: string;
  footerText?: string;
  showSlideNumbers?: boolean;
}

function stripHash(hex: string | undefined, fallback: string): string {
  const raw = (hex || fallback).replace(/^#/, '').trim();
  return /^[0-9a-fA-F]{6}$/.test(raw) ? raw.toUpperCase() : fallback;
}

/**
 * Generates an authentic Microsoft PowerPoint .pptx archive powered by the open-source PptxGenJS donor engine.
 * Supports native PowerPoint charts, styled tables, KPI metric cards, timeline cards, embedded images,
 * global master brand/footer, slide numbers, and speaker notes.
 */
export async function buildProPptxBlob(
  slides: SlideDocumentItem[],
  options: ProPptxExportOptions
): Promise<Blob> {
  const safeSlides =
    slides.length > 0
      ? slides
      : [{ id: 's1', title: options.title || 'Презентация OmniOffice', subtitle: '', body: '' }];

  const PptxCtor =
    (PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS;
  const pptx = new PptxCtor();
  pptx.author = 'OmniOffice (Rust + PptxGenJS)';
  pptx.title = options.title || 'Презентация OmniOffice';
  pptx.layout = options.aspectRatio === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_WIDE';

  const bgColor = stripHash(options.bgHex, 'FFFFFF');
  const titleColor = stripHash(options.titleHex, '0F172A');
  const bodyColor = stripHash(options.bodyHex, '334155');
  const accentColor = stripHash(options.accentHex, '185ABD');
  const slideW = options.aspectRatio === '4:3' ? 10 : 13.33;
  const slideH = 7.5;

  safeSlides.forEach((sl, idx) => {
    const slide = pptx.addSlide();
    slide.background = { color: bgColor };

    // Top accent bar
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: slideW,
      h: 0.12,
      fill: { color: accentColor },
      line: { color: accentColor, width: 0 },
    });

    // Global Slide Master brand logo badge
    if (options.masterLogo && options.masterLogo.trim()) {
      slide.addText(options.masterLogo.trim(), {
        x: slideW - 3.0,
        y: 0.25,
        w: 2.5,
        h: 0.35,
        align: 'right',
        fontSize: 10,
        bold: true,
        color: accentColor,
      });
    }

    const layout = sl.layout || 'bullets';
    const lines = (sl.body || '')
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);

    // Title & Subtitle
    const titleY = layout === 'title' ? 1.8 : 0.45;
    slide.addText(sl.title || `Слайд ${idx + 1}`, {
      x: 0.6,
      y: titleY,
      w: slideW - 1.2,
      h: 0.8,
      fontSize: layout === 'title' ? 34 : 26,
      bold: true,
      color: titleColor,
      fontFace: 'Calibri',
    });

    if (sl.subtitle) {
      slide.addText(sl.subtitle, {
        x: 0.6,
        y: titleY + 0.85,
        w: slideW - 1.2,
        h: 0.45,
        fontSize: layout === 'title' ? 18 : 14,
        color: accentColor,
        bold: true,
        fontFace: 'Calibri',
      });
    }

    const contentY = titleY + (sl.subtitle ? 1.45 : 1.0);

    if (layout === 'chart' && lines.length > 0) {
      const labels: string[] = [];
      const values: number[] = [];
      lines.slice(0, 8).forEach((line, i) => {
        const [lbl, rawVal] = line.includes('|')
          ? line.split('|').map((s) => s.trim())
          : [`Пункт ${i + 1}`, line.replace(/[^\d.,-]/g, '')];
        const num = Number((rawVal || '0').replace(/\s+/g, '').replace(',', '.'));
        labels.push(lbl || `Пункт ${i + 1}`);
        values.push(Number.isFinite(num) ? num : 0);
      });
      slide.addChart(
        pptx.ChartType.bar,
        [{ name: sl.title || 'Данные', labels, values }],
        {
          x: 0.6,
          y: contentY,
          w: slideW - 1.2,
          h: 4.5,
          chartColors: [accentColor],
          showValue: true,
          showLegend: false,
          barDir: 'col',
        }
      );
    } else if (layout === 'table' && lines.length > 0) {
      const tableRows = lines.slice(0, 10).map((line, rIdx) => {
        const cells = line.split('|').map((c) => c.trim());
        return cells.map((text) => ({
          text: text || '—',
          options: {
            bold: rIdx === 0,
            fill: { color: rIdx === 0 ? accentColor : rIdx % 2 === 1 ? 'F8FAFC' : 'FFFFFF' },
            color: rIdx === 0 ? 'FFFFFF' : '1E2430',
            fontSize: 12,
            margin: 6,
          },
        }));
      });
      slide.addTable(tableRows, {
        x: 0.6,
        y: contentY,
        w: slideW - 1.2,
        border: { type: 'solid', pt: 1, color: 'CBD5E1' },
      });
    } else if (layout === 'metrics' && lines.length > 0) {
      const cards = lines.slice(0, 4).map((l) => {
        const [val, ...rest] = l.split('|');
        return { val: (val || '').trim(), label: rest.join('|').trim() || 'Показатель' };
      });
      const colW = (slideW - 1.5) / 2;
      cards.forEach((c, ci) => {
        const col = ci % 2;
        const row = Math.floor(ci / 2);
        const cx = 0.6 + col * (colW + 0.3);
        const cy = contentY + row * 2.1;
        slide.addShape(pptx.ShapeType.roundRect, {
          x: cx,
          y: cy,
          w: colW,
          h: 1.85,
          fill: { color: 'F8FAFC' },
          line: { color: 'CBD5E1', width: 1 },
        });
        slide.addText(c.val, {
          x: cx + 0.25,
          y: cy + 0.2,
          w: colW - 0.5,
          h: 0.75,
          fontSize: 28,
          bold: true,
          color: accentColor,
        });
        slide.addText(c.label, {
          x: cx + 0.25,
          y: cy + 1.0,
          w: colW - 0.5,
          h: 0.65,
          fontSize: 13,
          color: '334155',
        });
      });
    } else if (layout === 'timeline' && lines.length > 0) {
      const steps = lines.slice(0, 4);
      const stepW = (slideW - 1.2 - (steps.length - 1) * 0.25) / Math.max(1, steps.length);
      steps.forEach((line, si) => {
        const [stage, desc] = line.includes('|')
          ? line.split('|').map((s) => s.trim())
          : [`Этап ${si + 1}`, line];
        const sx = 0.6 + si * (stepW + 0.25);
        slide.addShape(pptx.ShapeType.roundRect, {
          x: sx,
          y: contentY + 0.4,
          w: stepW,
          h: 3.1,
          fill: { color: 'F8FAFC' },
          line: { color: accentColor, width: 1.5 },
        });
        slide.addText(`${si + 1}. ${stage}`, {
          x: sx + 0.15,
          y: contentY + 0.6,
          w: stepW - 0.3,
          h: 0.6,
          fontSize: 15,
          bold: true,
          color: accentColor,
        });
        slide.addText(desc || '', {
          x: sx + 0.15,
          y: contentY + 1.3,
          w: stepW - 0.3,
          h: 2.0,
          fontSize: 12,
          color: '334155',
          valign: 'top',
        });
      });
    } else {
      const hasImg = Boolean(sl.imageDataUrl);
      const textW = hasImg ? (slideW - 1.5) * 0.62 : slideW - 1.2;
      if (lines.length > 0) {
        slide.addText(
          lines.map((l) => ({ text: l, options: { breakLine: true } })),
          {
            x: 0.6,
            y: contentY,
            w: textW,
            h: 4.4,
            fontSize: 16,
            color: bodyColor,
            valign: 'top',
            lineSpacingMultiple: 1.3,
          }
        );
      }
      if (sl.imageDataUrl) {
        try {
          slide.addImage({
            data: sl.imageDataUrl,
            x: 0.8 + textW,
            y: contentY,
            w: (slideW - 1.5) * 0.36,
            h: 3.6,
            sizing: { type: 'contain', w: (slideW - 1.5) * 0.36, h: 3.6 },
          });
        } catch {
          // Ignore malformed data URLs
        }
      }
    }

    if (sl.equationLatex && sl.equationLatex.trim()) {
      slide.addText(`Формула: ${sl.equationLatex}`, {
        x: 0.6,
        y: slideH - 1.25,
        w: slideW - 1.2,
        h: 0.45,
        fontSize: 12,
        fontFace: 'Consolas',
        color: accentColor,
        align: 'center',
      });
    }

    // Footer + slide number
    const footerStr = (options.footerText || options.title || 'OmniOffice').trim();
    slide.addText(footerStr, {
      x: 0.6,
      y: slideH - 0.5,
      w: slideW - 2.4,
      h: 0.3,
      fontSize: 10,
      color: '64748B',
    });
    if (options.showSlideNumbers !== false) {
      slide.addText(`${idx + 1} / ${safeSlides.length}`, {
        x: slideW - 1.6,
        y: slideH - 0.5,
        w: 1.0,
        h: 0.3,
        fontSize: 10,
        bold: true,
        align: 'right',
        color: '64748B',
      });
    }

    if (sl.notes && sl.notes.trim()) {
      slide.addNotes(sl.notes.trim());
    }
  });

  const out = await pptx.write({ outputType: 'blob' });
  if (out instanceof Blob) return out;
  return new Blob([out as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
}
