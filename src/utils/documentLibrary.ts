import type { ExcelSheetData, SlideDocumentItem } from './openXmlCodecs';
import type { CellStyle } from '../components/OmniExcelEditor';

export type LibraryDocModule = 'word' | 'excel' | 'powerpoint';

export interface WordLibraryPayload {
  html: string;
  plainText: string;
}

export interface ExcelLibraryPayload {
  sheets: ExcelSheetData[];
  stylesBySheet?: Record<string, Record<string, CellStyle>>;
}

export interface SlidesLibraryPayload {
  slides: SlideDocumentItem[];
}

export interface DocumentLibraryEntry {
  id: string;
  module: LibraryDocModule;
  title: string;
  preview: string;
  pinned: boolean;
  updatedAt: string;
  wordPayload?: WordLibraryPayload;
  excelPayload?: ExcelLibraryPayload;
  slidesPayload?: SlidesLibraryPayload;
}

export const DOCUMENT_LIBRARY_STORAGE_KEY = 'omnioffice_doc_library_v1';

export function buildDocPreview(entry: {
  module: LibraryDocModule;
  wordPayload?: WordLibraryPayload;
  excelPayload?: ExcelLibraryPayload;
  slidesPayload?: SlidesLibraryPayload;
}): string {
  if (entry.module === 'word') {
    const raw = (entry.wordPayload?.plainText || '')
      .replace(/\s+/g, ' ')
      .trim();
    if (!raw) return 'Пустой документ Word';
    const words = raw.split(/\s+/).filter(Boolean).length;
    return `${words} слов · ${raw.slice(0, 76)}${raw.length > 76 ? '…' : ''}`;
  }
  if (entry.module === 'excel') {
    const sheets = entry.excelPayload?.sheets || [];
    const totalCells = sheets.reduce((acc, s) => acc + Object.keys(s.grid || {}).length, 0);
    const names = sheets.slice(0, 2).map((s) => s.name).join(', ');
    return `${sheets.length} лист. · ${totalCells} ячеек${names ? ` · ${names}` : ''}`;
  }
  const slides = entry.slidesPayload?.slides || [];
  const firstTitle = slides[0]?.title || 'Без названия';
  return `${slides.length} слайд. · ${firstTitle.slice(0, 68)}`;
}

export function createLibraryEntry(input: {
  id?: string;
  module: LibraryDocModule;
  title: string;
  pinned?: boolean;
  updatedAt?: string;
  wordPayload?: WordLibraryPayload;
  excelPayload?: ExcelLibraryPayload;
  slidesPayload?: SlidesLibraryPayload;
}): DocumentLibraryEntry {
  const cleanTitle = input.title.trim() || 'Новый документ';
  return {
    id: input.id || `doc-${input.module}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    module: input.module,
    title: cleanTitle,
    preview: buildDocPreview(input),
    pinned: Boolean(input.pinned),
    updatedAt: input.updatedAt || new Date().toISOString(),
    wordPayload: input.wordPayload,
    excelPayload: input.excelPayload,
    slidesPayload: input.slidesPayload,
  };
}

export function upsertLibraryEntry(
  entries: DocumentLibraryEntry[],
  next: DocumentLibraryEntry,
  maxItems = 30
): DocumentLibraryEntry[] {
  const idx = entries.findIndex(
    (e) =>
      e.id === next.id ||
      (e.module === next.module && e.title.trim().toLowerCase() === next.title.trim().toLowerCase())
  );
  let updated: DocumentLibraryEntry[];
  if (idx >= 0) {
    const merged: DocumentLibraryEntry = {
      ...next,
      id: entries[idx].id,
      pinned: entries[idx].pinned || next.pinned,
      updatedAt: next.updatedAt || new Date().toISOString(),
    };
    updated = [merged, ...entries.filter((_, i) => i !== idx)];
  } else {
    updated = [next, ...entries];
  }
  return sortLibraryEntries(updated).slice(0, maxItems);
}

export function sortLibraryEntries(entries: DocumentLibraryEntry[]): DocumentLibraryEntry[] {
  return [...entries].sort((a, b) => {
    if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
    return Date.parse(b.updatedAt || '0') - Date.parse(a.updatedAt || '0');
  });
}

export function togglePinEntry(entries: DocumentLibraryEntry[], id: string): DocumentLibraryEntry[] {
  const next = entries.map((e) => (e.id === id ? { ...e, pinned: !e.pinned } : e));
  return sortLibraryEntries(next);
}

export function renameLibraryEntry(
  entries: DocumentLibraryEntry[],
  id: string,
  newTitle: string
): DocumentLibraryEntry[] {
  const clean = newTitle.trim();
  if (!clean) return entries;
  return entries.map((e) =>
    e.id === id ? { ...e, title: clean, updatedAt: new Date().toISOString() } : e
  );
}

export function duplicateLibraryEntry(
  entries: DocumentLibraryEntry[],
  id: string
): DocumentLibraryEntry[] {
  const orig = entries.find((e) => e.id === id);
  if (!orig) return entries;
  const copy = createLibraryEntry({
    module: orig.module,
    title: `${orig.title} (копия)`,
    pinned: false,
    wordPayload: orig.wordPayload ? { ...orig.wordPayload } : undefined,
    excelPayload: orig.excelPayload
      ? {
          sheets: JSON.parse(JSON.stringify(orig.excelPayload.sheets)) as ExcelSheetData[],
          stylesBySheet: orig.excelPayload.stylesBySheet
            ? (JSON.parse(JSON.stringify(orig.excelPayload.stylesBySheet)) as Record<string, Record<string, CellStyle>>)
            : undefined,
        }
      : undefined,
    slidesPayload: orig.slidesPayload
      ? { slides: JSON.parse(JSON.stringify(orig.slidesPayload.slides)) as SlideDocumentItem[] }
      : undefined,
  });
  return sortLibraryEntries([copy, ...entries]);
}

export function deleteLibraryEntry(entries: DocumentLibraryEntry[], id: string): DocumentLibraryEntry[] {
  return entries.filter((e) => e.id !== id);
}

export function filterLibraryEntries(
  entries: DocumentLibraryEntry[],
  options: { module?: 'all' | LibraryDocModule; query?: string }
): DocumentLibraryEntry[] {
  const mod = options.module || 'all';
  const q = (options.query || '').trim().toLowerCase();
  return sortLibraryEntries(entries).filter((entry) => {
    if (mod !== 'all' && entry.module !== mod) return false;
    if (!q) return true;
    return (
      entry.title.toLowerCase().includes(q) ||
      entry.preview.toLowerCase().includes(q)
    );
  });
}

export function formatRelativeTimeRu(iso: string, nowMs = Date.now()): string {
  const ts = Date.parse(iso);
  if (!Number.isFinite(ts)) return 'Недавно';
  const diffSec = Math.max(0, Math.floor((nowMs - ts) / 1000));
  if (diffSec < 60) return 'Только что';
  const diffMin = Math.floor(diffSec / 60);
  if (diffMin < 60) return `${diffMin} мин назад`;
  const diffHr = Math.floor(diffMin / 60);
  if (diffHr < 24) return `${diffHr} ч назад`;
  const diffDays = Math.floor(diffHr / 24);
  if (diffDays < 7) return `${diffDays} дн назад`;
  return new Date(ts).toLocaleDateString('ru-RU');
}

export function loadLibraryFromStorage(): DocumentLibraryEntry[] {
  try {
    const raw = window.localStorage.getItem(DOCUMENT_LIBRARY_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return sortLibraryEntries(
      parsed.filter(
        (x): x is DocumentLibraryEntry =>
          Boolean(x && typeof x === 'object' && typeof (x as DocumentLibraryEntry).id === 'string' && typeof (x as DocumentLibraryEntry).title === 'string')
      )
    );
  } catch {
    return [];
  }
}

export function saveLibraryToStorage(entries: DocumentLibraryEntry[]): void {
  try {
    window.localStorage.setItem(DOCUMENT_LIBRARY_STORAGE_KEY, JSON.stringify(entries.slice(0, 30)));
  } catch {
    // Ignore storage quota errors
  }
}
