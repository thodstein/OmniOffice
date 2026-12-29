import type { SlideDocumentItem } from './openXmlCodecs';

export interface WordHeadingItem {
  level: 1 | 2 | 3;
  text: string;
  lineIndex: number;
}

export interface WordReadabilityStats {
  words: number;
  chars: number;
  paragraphs: number;
  sentences: number;
  uniqueWords: number;
  readingMinutes: number;
}

export function extractWordHeadings(text: string): WordHeadingItem[] {
  const headings: WordHeadingItem[] = [];
  const lines = text.split(/\r?\n/);
  lines.forEach((line, idx) => {
    const match = /^(#{1,3})\s+(.+)$/.exec(line.trim());
    if (match) {
      headings.push({
        level: match[1].length as 1 | 2 | 3,
        text: match[2].trim(),
        lineIndex: idx,
      });
    }
  });
  return headings;
}

export function buildWordTocMarkdown(text: string): string {
  const headings = extractWordHeadings(text);
  if (headings.length === 0) {
    return '## Оглавление\n1. Добавьте заголовки (# или ##) в документ\n';
  }
  const rows = headings.map((h, i) => {
    const indent = h.level === 1 ? '' : h.level === 2 ? '  ' : '    ';
    return `${indent}${i + 1}. ${h.text}`;
  });
  return `## Оглавление\n${rows.join('\n')}\n`;
}

export function computeWordReadability(text: string): WordReadabilityStats {
  const trimmed = text.trim();
  const wordsArr = trimmed ? trimmed.split(/\s+/).filter(Boolean) : [];
  const unique = new Set(
    wordsArr.map((w) => w.toLowerCase().replace(/[^a-zа-яё0-9]/gi, '')).filter(Boolean)
  );
  const paragraphs = text.split(/\n+/).filter((p) => p.trim().length > 0).length;
  const sentences = trimmed
    ? trimmed.split(/[.!?]+/).filter((s) => s.trim().length > 0).length
    : 0;
  const readingMinutes = Math.max(1, Math.ceil(wordsArr.length / 180));
  return {
    words: wordsArr.length,
    chars: text.length,
    paragraphs,
    sentences,
    uniqueWords: unique.size,
    readingMinutes,
  };
}

function escapeHtml(input: string): string {
  return input
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function buildSlidesHtmlHandout(title: string, slides: SlideDocumentItem[]): string {
  const cards = slides
    .map(
      (sl, idx) => `
    <section class="slide">
      <div class="num">Слайд ${idx + 1} / ${slides.length}</div>
      <h2>${escapeHtml(sl.title)}</h2>
      <div class="sub">${escapeHtml(sl.subtitle)}</div>
      <div class="body">${escapeHtml(sl.body).replace(/\n/g, '<br/>')}</div>
      ${sl.notes ? `<div class="notes"><strong>Заметки докладчика:</strong> ${escapeHtml(sl.notes)}</div>` : ''}
    </section>`
    )
    .join('\n');

  return `<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(title)} — OmniSlides Handout</title>
<style>
  body { font-family: 'Segoe UI', Arial, sans-serif; background: #F3F4F6; color: #1E2430; max-width: 900px; margin: 24px auto; padding: 0 20px; }
  h1 { color: #C43E1C; font-size: 22px; }
  .slide { background: #FFF; border: 1px solid #CBD5E1; border-radius: 8px; padding: 28px 32px; margin-bottom: 20px; page-break-inside: avoid; }
  .num { font-family: monospace; font-size: 12px; color: #64748B; margin-bottom: 8px; }
  .slide h2 { margin: 0 0 8px; font-size: 22px; }
  .sub { color: #525C6E; font-size: 13px; margin-bottom: 14px; }
  .body { font-size: 15px; line-height: 1.65; }
  .notes { margin-top: 16px; padding-top: 12px; border-top: 1px dashed #CBD5E1; font-size: 12px; color: #475569; }
</style>
</head>
<body>
  <h1>${escapeHtml(title)}</h1>
  ${cards}
</body>
</html>`;
}
