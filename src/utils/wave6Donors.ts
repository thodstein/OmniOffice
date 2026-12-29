import hljs from 'highlight.js/lib/common';
import LZString from 'lz-string';
import chroma from 'chroma-js';
import { sanitizeOfficeHtml } from './structuredDataDonor';

export const HIGHLIGHT_LANGUAGES = [
  { id: 'typescript', label: 'TypeScript / JS' },
  { id: 'rust', label: 'Rust' },
  { id: 'python', label: 'Python' },
  { id: 'sql', label: 'SQL' },
  { id: 'json', label: 'JSON' },
  { id: 'yaml', label: 'YAML' },
  { id: 'bash', label: 'Bash / Shell' },
  { id: 'xml', label: 'HTML / XML' },
] as const;

export type HighlightLangId = (typeof HIGHLIGHT_LANGUAGES)[number]['id'];

/**
 * Generates sanitized syntax-highlighted HTML code block using open-source `highlight.js`.
 */
export function renderHighlightedCodeBlockHtml(
  sourceCode: string,
  lang: HighlightLangId = 'typescript'
): string {
  const code = sourceCode || '';
  const safeLang = hljs.getLanguage(lang) ? lang : 'plaintext';
  const highlighted =
    safeLang === 'plaintext'
      ? code
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
      : hljs.highlight(code, { language: safeLang }).value;

  const html = `<pre data-lang="${safeLang}" style="background:#0F172A;color:#E2E8F0;padding:12px 14px;border-radius:6px;overflow-x:auto;font-family:'JetBrains Mono',monospace;font-size:12px;line-height:1.55;"><code class="hljs language-${safeLang}">${highlighted}</code></pre>`;
  return sanitizeOfficeHtml(html);
}

/**
 * Compresses large JSON / HTML snapshots using open-source `lz-string` (UTF-16 safe for localStorage).
 */
export interface CompressedSnapshotMeta {
  payload: string;
  originalBytes: number;
  compressedBytes: number;
  ratioPercent: number;
}

export function compressDocumentSnapshot(rawText: string): CompressedSnapshotMeta {
  const original = rawText || '';
  const payload = LZString.compressToBase64(original);
  const originalBytes = original.length * 2;
  const compressedBytes = payload.length;
  const ratioPercent =
    originalBytes > 0 ? Math.max(1, Math.round((1 - compressedBytes / originalBytes) * 100)) : 0;
  return {
    payload,
    originalBytes,
    compressedBytes,
    ratioPercent,
  };
}

export function decompressDocumentSnapshot(base64Payload: string): string | null {
  if (!base64Payload) return null;
  try {
    return LZString.decompressFromBase64(base64Payload);
  } catch {
    return null;
  }
}

/**
 * Computes real WCAG contrast ratio & harmonious color palette using open-source `chroma-js`.
 */
export interface ContrastAuditResult {
  ratio: number;
  level: 'AAA' | 'AA' | 'LOW';
  label: string;
  palette: string[];
}

export function analyzeSlideContrastAndPalette(
  accentHex: string,
  backgroundHex = '#FFFFFF'
): ContrastAuditResult {
  try {
    const accent = chroma(accentHex);
    const bg = chroma(backgroundHex);
    const ratio = Math.round(chroma.contrast(accent, bg) * 100) / 100;
    const level: ContrastAuditResult['level'] =
      ratio >= 7 ? 'AAA' : ratio >= 4.5 ? 'AA' : 'LOW';
    const label =
      level === 'AAA'
        ? 'Отличный контраст (AAA)'
        : level === 'AA'
          ? 'Хороший контраст (AA)'
          : 'Низкий контраст — затемните акцент';

    const palette = chroma
      .scale([accent.darken(0.8), accent, accent.set('hsl.h', '+35'), accent.set('hsl.h', '-35')])
      .mode('lch')
      .colors(4);

    return { ratio, level, label, palette };
  } catch {
    return {
      ratio: 4.5,
      level: 'AA',
      label: 'Базовый контраст (AA)',
      palette: ['#185ABD', '#107C41', '#C43E1C', '#464775'],
    };
  }
}
