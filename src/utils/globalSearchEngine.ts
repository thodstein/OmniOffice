import MiniSearch from 'minisearch';

export type SearchableDocModule = 'word' | 'excel' | 'powerpoint' | 'vault';

export interface SearchableDocumentEntry {
  id: string;
  module: SearchableDocModule;
  title: string;
  content: string;
  updatedAt?: string;
}

export interface GlobalSearchHit {
  id: string;
  module: SearchableDocModule;
  title: string;
  snippet: string;
  score: number;
}

function stripHtmlTags(raw: string): string {
  return raw
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function buildSnippet(text: string, query: string): string {
  const clean = text.trim();
  if (!clean) return '';
  const lower = clean.toLowerCase();
  const token = query
    .toLowerCase()
    .split(/\s+/)
    .find((t) => t.length >= 2 && lower.includes(t));
  if (!token) {
    return clean.slice(0, 140);
  }
  const idx = lower.indexOf(token);
  const start = Math.max(0, idx - 40);
  const end = Math.min(clean.length, idx + 100);
  const prefix = start > 0 ? '…' : '';
  const suffix = end < clean.length ? '…' : '';
  return `${prefix}${clean.slice(start, end)}${suffix}`;
}

export function createGlobalSearchIndex(entries: SearchableDocumentEntry[]) {
  const engine = new MiniSearch<SearchableDocumentEntry>({
    fields: ['title', 'content'],
    storeFields: ['id', 'module', 'title', 'content'],
    tokenize: (text) => text.split(/[\s.,;:!?()[\]{}"'«»/\\|_—–-]+/).filter(Boolean),
    processTerm: (term) => term.toLowerCase(),
    searchOptions: {
      boost: { title: 2.5 },
      prefix: true,
      fuzzy: 0.2,
    },
  });

  const normalized = entries.map((e) => ({
    ...e,
    title: e.title || 'Без названия',
    content: stripHtmlTags(e.content || ''),
  }));

  engine.addAll(normalized);

  return {
    count: normalized.length,
    search(query: string, limit = 12): GlobalSearchHit[] {
      const q = query.trim();
      if (!q) return [];
      const rawResults = engine.search(q, {
        prefix: true,
        fuzzy: 0.2,
        combineWith: 'OR',
      });
      return rawResults.slice(0, limit).map((hit) => ({
        id: String(hit.id),
        module: (hit.module as SearchableDocModule) || 'word',
        title: String(hit.title || ''),
        snippet: buildSnippet(String(hit.content || ''), q),
        score: Number(hit.score || 0),
      }));
    },
  };
}
