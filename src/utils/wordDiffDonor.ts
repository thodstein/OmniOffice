import { diffWords } from 'diff';
import { marked } from 'marked';
import TurndownService from 'turndown';
import QRCode from 'qrcode';

export interface WordDiffPart {
  value: string;
  added?: boolean;
  removed?: boolean;
}

export interface WordDiffSummary {
  parts: WordDiffPart[];
  addedWords: number;
  removedWords: number;
  unchangedWords: number;
}

/**
 * Word-level MS Word Redline Document Comparison powered by open-source `diff`.
 */
export function computeWordRedlineDiff(baselineText: string, currentText: string): WordDiffSummary {
  const rawParts = diffWords(baselineText || '', currentText || '');
  let addedWords = 0;
  let removedWords = 0;
  let unchangedWords = 0;

  const parts: WordDiffPart[] = rawParts.map((p) => {
    const count = p.value.trim() ? p.value.trim().split(/\s+/).length : 0;
    if (p.added) addedWords += count;
    else if (p.removed) removedWords += count;
    else unchangedWords += count;
    return {
      value: p.value,
      added: p.added,
      removed: p.removed,
    };
  });

  return { parts, addedWords, removedWords, unchangedWords };
}

/**
 * Converts Markdown (.md) to clean HTML for TipTap Word using open-source `marked`.
 */
export function markdownToWordHtml(markdown: string): string {
  const rendered = marked.parse(markdown || '', { async: false, gfm: true, breaks: true });
  return typeof rendered === 'string' ? rendered : String(rendered);
}

/**
 * Converts TipTap Word HTML to clean GitHub-Flavored Markdown (.md) using open-source `turndown`.
 */
export function wordHtmlToMarkdown(html: string): string {
  const TurndownCtor =
    (TurndownService as unknown as { default?: typeof TurndownService }).default ?? TurndownService;
  const service = new TurndownCtor({
    headingStyle: 'atx',
    bulletListMarker: '-',
    codeBlockStyle: 'fenced',
  });
  return service.turndown(html || '');
}

/**
 * Generates a crisp PNG QR Code Data URL using open-source `qrcode` donor engine.
 */
export async function generateQrCodeDataUrl(payload: string): Promise<string> {
  const clean = payload.trim() || 'https://omnioffice.local';
  return QRCode.toDataURL(clean, {
    width: 240,
    margin: 2,
    color: {
      dark: '#1E2430',
      light: '#FFFFFF',
    },
  });
}
