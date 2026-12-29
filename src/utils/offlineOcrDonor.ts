import { toPng } from 'html-to-image';
import { sanitizeOfficeHtml } from './structuredDataDonor';

export interface OfflineOcrResult {
  text: string;
  confidence: number;
  richHtml: string;
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * 100% Local Offline OCR (Russian + English) powered by open-source `tesseract.js` (WASM).
 * Extracts text from scanned documents, screenshots, receipts, or photos without cloud APIs.
 */
export async function recognizeImageOfflineOcr(
  imageSource: File | Blob | string,
  lang: 'rus+eng' | 'eng' | 'rus' = 'rus+eng',
  onProgress?: (percent: number) => void
): Promise<OfflineOcrResult> {
  const Tesseract = await import('tesseract.js');
  const result = await Tesseract.recognize(imageSource, lang, {
    logger: (m) => {
      if (m.status === 'recognizing text' && typeof m.progress === 'number') {
        onProgress?.(Math.round(m.progress * 100));
      }
    },
  });

  const text = (result.data.text || '').trim();
  const confidence = Math.round(result.data.confidence || 0);
  const paragraphs = text
    .split(/\n{2,}/)
    .map((p) => p.trim())
    .filter(Boolean);

  const htmlParts = [
    `<h2>Распознанный скан (Tesseract OCR · точность ${confidence}%)</h2>`,
    ...(paragraphs.length > 0
      ? paragraphs.map((p) => `<p>${escapeHtml(p).replace(/\n/g, '<br/>')}</p>`)
      : ['<p><em>Текст на изображении не обнаружен.</em></p>']),
  ];

  return {
    text,
    confidence,
    richHtml: sanitizeOfficeHtml(htmlParts.join('\n')),
  };
}

/**
 * Captures any live DOM stage (OmniSlides slide canvas or OmniWord A4 page) to a crisp 2x HD PNG Data URL
 * powered by open-source `html-to-image`.
 */
export async function captureElementToPngDataUrl(
  element: HTMLElement,
  pixelRatio = 2
): Promise<string> {
  return toPng(element, {
    pixelRatio,
    cacheBust: true,
    backgroundColor: '#FFFFFF',
  });
}
