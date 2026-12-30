export interface TrackRevisionItem {
  id: string;
  author: string;
  kind: 'insert' | 'delete' | 'replace';
  beforeText: string;
  afterText: string;
  createdAt: string;
  status: 'pending' | 'accepted' | 'rejected';
}

export interface WordFootnoteItem {
  id: string;
  number: number;
  text: string;
}

export interface SpellIssue {
  id: string;
  token: string;
  suggestion: string;
  reason: string;
}

export function createTrackRevision(
  author: string,
  beforeText: string,
  afterText: string
): TrackRevisionItem {
  const kind: TrackRevisionItem['kind'] =
    !beforeText && afterText ? 'insert' : beforeText && !afterText ? 'delete' : 'replace';
  return {
    id: `rev-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    author: author.trim() || 'Пользователь',
    kind,
    beforeText,
    afterText,
    createdAt: new Date().toISOString(),
    status: 'pending',
  };
}

export function resolveTrackRevision(
  revisions: TrackRevisionItem[],
  id: string,
  decision: 'accepted' | 'rejected'
): TrackRevisionItem[] {
  return revisions.map((r) => (r.id === id ? { ...r, status: decision } : r));
}

export function renumberFootnotes(items: Array<{ id: string; text: string }>): WordFootnoteItem[] {
  return items.map((item, idx) => ({
    id: item.id,
    number: idx + 1,
    text: item.text.trim(),
  }));
}

export function buildFootnotesHtmlBlock(footnotes: WordFootnoteItem[]): string {
  if (footnotes.length === 0) return '';
  const lis = footnotes
    .map(
      (f) =>
        `<li><sup>${f.number}</sup> ${f.text
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')}</li>`
    )
    .join('');
  return `<hr/><section data-footnotes="true"><p><strong>Сноски</strong></p><ol>${lis}</ol></section>`;
}

const COMMON_RU_EN_TYPOS: Array<[RegExp, string, string]> = [
  [/\bдоговора\b/gi, 'договоры', 'Нормативная форма мн. числа: «договоры»'],
  [/\bоплатить за\b/gi, 'оплатить', 'Плеоназм: «оплатить» без предлога «за»'],
  [/\bихний\b/gi, 'их', 'Разговорная форма вместо «их»'],
  [/\bздешний\b/gi, 'местный', 'Стилистическая замена для делового документа'],
  [/\bпрейскурант цен\b/gi, 'прейскурант', 'Тавтология: слово уже означает список цен'],
  [/\bглавная суть\b/gi, 'суть', 'Плеоназм'],
  [/\bteh\b/gi, 'the', 'Опечатка в английском слове'],
  [/\brecieve\b/gi, 'receive', 'Орфография: i before e except after c'],
  [/\bseperate\b/gi, 'separate', 'Орфография: separate'],
  [/\boccured\b/gi, 'occurred', 'Удвоенная согласная: occurred'],
  [/\bбудующее\b/gi, 'будущее', 'Орфография: без лишней «ю»'],
  [/\bагенство\b/gi, 'агентство', 'Пропущена буква «т»: агентство'],
  [/\bинциндент\b/gi, 'инцидент', 'Лишняя буква «н»: инцидент'],
  [/\bпрецедент\b/gi, 'прецедент', ''],
  [/\bприйдёт\b/gi, 'придёт', 'Орфография: без «й»'],
  [/\bв течении (?=времени|дня|года|месяца|недели|срока)/gi, 'в течение ', 'Временной предлог: «в течение»'],
];

export function checkRussianEnglishTypography(plainText: string): SpellIssue[] {
  const issues: SpellIssue[] = [];
  const text = plainText || '';

  for (const [regex, suggestion, reason] of COMMON_RU_EN_TYPOS) {
    if (!reason) continue;
    const match = text.match(regex);
    if (match && match[0]) {
      issues.push({
        id: `sp-${issues.length + 1}`,
        token: match[0],
        suggestion,
        reason,
      });
    }
  }

  if (/ {2,}/.test(text)) {
    issues.push({
      id: `sp-dbl-space`,
      token: 'двойной пробел',
      suggestion: 'одиночный пробел',
      reason: 'Типографика: лишние повторяющиеся пробелы',
    });
  }
  if (/"[^"\n]{2,60}"/.test(text)) {
    issues.push({
      id: `sp-quotes`,
      token: '"прямые кавычки"',
      suggestion: '«ёлочки»',
      reason: 'Русская типографика рекомендует кавычки «…»',
    });
  }
  if (/\s+[,.;:!?]/.test(text)) {
    issues.push({
      id: `sp-punct-space`,
      token: 'пробел перед знаком препинания',
      suggestion: 'убрать пробел',
      reason: 'Правило набора: знак препинания примыкает к слову',
    });
  }
  return issues;
}

export function applyTypographyFixes(text: string): string {
  let out = text || '';
  out = out.replace(/ {2,}/g, ' ');
  out = out.replace(/\s+([,.;:!?])/g, '$1');
  out = out.replace(/"([^"\n]+)"/g, '«$1»');
  out = out.replace(/\s-\s/g, ' — ');
  for (const [regex, suggestion, reason] of COMMON_RU_EN_TYPOS) {
    if (!reason) continue;
    out = out.replace(regex, suggestion);
  }
  return out;
}
