import type { SlideDocumentItem } from './openXmlCodecs';

export type SlideThemeId =
  | 'executive'
  | 'midnight'
  | 'emerald'
  | 'crimson'
  | 'paper'
  | 'blueprint';

export type DocumentCommandOp =
  | {
      type: 'word_replace_text';
      find: string;
      replace: string;
      replaceAll?: boolean;
      caseSensitive?: boolean;
    }
  | {
      type: 'word_replace_html';
      html: string;
      title?: string;
    }
  | {
      type: 'word_append_html';
      html: string;
    }
  | {
      type: 'word_set_header_footer';
      headerText?: string;
      footerText?: string;
      watermarkText?: string;
    }
  | {
      type: 'word_apply_redlines';
      edits: Array<{ before: string; after: string; reason?: string }>;
    }
  | {
      type: 'word_format';
      format: 'bold' | 'italic' | 'underline' | 'h1' | 'h2' | 'bulletList' | 'orderedList' | 'blockquote' | 'clear';
    }
  | {
      type: 'word_command';
      action: 'select_all' | 'undo' | 'redo';
    }
  | {
      type: 'excel_set_cells';
      updates: Record<string, string>;
      sheetName?: string;
    }
  | {
      type: 'excel_select_cell';
      cell: string;
    }
  | {
      type: 'excel_set_active_cell';
      value: string;
      cell?: string;
    }
  | {
      type: 'excel_select_sheet';
      sheetName: string;
    }
  | {
      type: 'excel_delete_sheet';
      sheetName?: string;
    }
  | {
      type: 'excel_open_chart';
      chartType: 'bar' | 'pie' | 'line';
    }
  | {
      type: 'excel_rename_sheet';
      name: string;
      targetSheetName?: string;
    }
  | {
      type: 'excel_add_sheet';
      name: string;
      rows: string[][];
    }
  | {
      type: 'excel_sort_active';
      colIndex: number;
      direction: 'asc' | 'desc';
    }
  | {
      type: 'slides_update_active';
      title?: string;
      subtitle?: string;
      body?: string;
      notes?: string;
      layout?: NonNullable<SlideDocumentItem['layout']>;
    }
  | {
      type: 'slides_add_slide';
      title: string;
      subtitle?: string;
      body: string;
      layout?: NonNullable<SlideDocumentItem['layout']>;
      notes?: string;
    }
  | {
      type: 'slides_replace_deck';
      title?: string;
      slides: Array<{
        title: string;
        subtitle?: string;
        body: string;
        layout?: NonNullable<SlideDocumentItem['layout']>;
        notes?: string;
      }>;
    }
  | {
      type: 'slides_set_theme';
      themeId: SlideThemeId;
    }
  | {
      type: 'slides_navigate';
      direction: 'next' | 'prev' | 'first' | 'last' | 'jump';
      slideIndex?: number;
    }
  | {
      type: 'slides_present';
      enter?: boolean;
    }
  | {
      type: 'switch_module';
      mode: 'word' | 'excel' | 'powerpoint';
    };

export interface AiCommandEnvelope {
  reply: string;
  operations: DocumentCommandOp[];
}

const VALID_LAYOUTS = new Set<NonNullable<SlideDocumentItem['layout']>>([
  'title',
  'bullets',
  'two-col',
  'metrics',
  'table',
  'timeline',
  'chart',
]);

const VALID_THEMES = new Set<SlideThemeId>([
  'executive',
  'midnight',
  'emerald',
  'crimson',
  'paper',
  'blueprint',
]);

const VALID_CELL_REF = /^[A-Z]{1,3}[1-9]\d{0,4}$/;

export function sanitizeCommandHtml(html: string): string {
  return String(html || '')
    .replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, '')
    .replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/javascript:/gi, '')
    .trim();
}

export function validateCommandOp(raw: unknown): DocumentCommandOp | null {
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  const type = typeof obj.type === 'string' ? obj.type.trim() : '';

  switch (type) {
    case 'word_replace_text': {
      const find = typeof obj.find === 'string' ? obj.find : '';
      const replace = typeof obj.replace === 'string' ? obj.replace : '';
      if (!find) return null;
      return {
        type: 'word_replace_text',
        find: find.slice(0, 500),
        replace: replace.slice(0, 2000),
        replaceAll: obj.replaceAll !== false,
        caseSensitive: Boolean(obj.caseSensitive),
      };
    }
    case 'word_replace_html': {
      const html = sanitizeCommandHtml(String(obj.html || ''));
      if (!html) return null;
      const title = typeof obj.title === 'string' && obj.title.trim() ? obj.title.trim().slice(0, 140) : undefined;
      return { type: 'word_replace_html', html, ...(title ? { title } : {}) };
    }
    case 'word_append_html': {
      const html = sanitizeCommandHtml(String(obj.html || ''));
      if (!html) return null;
      return { type: 'word_append_html', html };
    }
    case 'word_set_header_footer': {
      const headerText = typeof obj.headerText === 'string' ? obj.headerText.slice(0, 200) : undefined;
      const footerText = typeof obj.footerText === 'string' ? obj.footerText.slice(0, 200) : undefined;
      const watermarkText = typeof obj.watermarkText === 'string' ? obj.watermarkText.slice(0, 80) : undefined;
      if (headerText === undefined && footerText === undefined && watermarkText === undefined) {
        return null;
      }
      return {
        type: 'word_set_header_footer',
        ...(headerText !== undefined ? { headerText } : {}),
        ...(footerText !== undefined ? { footerText } : {}),
        ...(watermarkText !== undefined ? { watermarkText } : {}),
      };
    }
    case 'word_apply_redlines': {
      if (!Array.isArray(obj.edits)) return null;
      const edits = obj.edits
        .filter((e): e is Record<string, unknown> => Boolean(e && typeof e === 'object'))
        .map((e) => ({
          before: String(e.before || '').trim(),
          after: String(e.after || '').trim(),
          reason: typeof e.reason === 'string' ? e.reason.trim().slice(0, 180) : undefined,
        }))
        .filter((e) => e.before.length > 0 && e.before !== e.after)
        .slice(0, 25);
      if (edits.length === 0) return null;
      return { type: 'word_apply_redlines', edits };
    }
    case 'word_format': {
      const allowed = new Set([
        'bold',
        'italic',
        'underline',
        'h1',
        'h2',
        'bulletList',
        'orderedList',
        'blockquote',
        'clear',
      ]);
      const fmt = typeof obj.format === 'string' ? obj.format : '';
      if (!allowed.has(fmt)) return null;
      return {
        type: 'word_format',
        format: fmt as 'bold' | 'italic' | 'underline' | 'h1' | 'h2' | 'bulletList' | 'orderedList' | 'blockquote' | 'clear',
      };
    }
    case 'word_command': {
      const act = obj.action;
      if (act === 'select_all' || act === 'undo' || act === 'redo') {
        return { type: 'word_command', action: act };
      }
      return null;
    }
    case 'excel_set_cells': {
      if (!obj.updates || typeof obj.updates !== 'object' || Array.isArray(obj.updates)) return null;
      const cleaned: Record<string, string> = {};
      for (const [k, v] of Object.entries(obj.updates as Record<string, unknown>)) {
        const ref = k.trim().toUpperCase();
        if (VALID_CELL_REF.test(ref)) {
          cleaned[ref] = String(v ?? '').slice(0, 500);
        }
      }
      if (Object.keys(cleaned).length === 0) return null;
      const sheetName =
        typeof obj.sheetName === 'string' && obj.sheetName.trim() ? obj.sheetName.trim().slice(0, 60) : undefined;
      return { type: 'excel_set_cells', updates: cleaned, ...(sheetName ? { sheetName } : {}) };
    }
    case 'excel_select_cell': {
      const cell = typeof obj.cell === 'string' ? obj.cell.trim().toUpperCase() : '';
      if (VALID_CELL_REF.test(cell) || ['UP', 'DOWN', 'LEFT', 'RIGHT'].includes(cell)) {
        return { type: 'excel_select_cell', cell };
      }
      return null;
    }
    case 'excel_set_active_cell': {
      const value = typeof obj.value === 'string' ? obj.value.slice(0, 500) : String(obj.value ?? '').slice(0, 500);
      const cellRaw = typeof obj.cell === 'string' ? obj.cell.trim().toUpperCase() : undefined;
      const cell = cellRaw && VALID_CELL_REF.test(cellRaw) ? cellRaw : undefined;
      return { type: 'excel_set_active_cell', value, ...(cell ? { cell } : {}) };
    }
    case 'excel_select_sheet': {
      const sheetName = typeof obj.sheetName === 'string' ? obj.sheetName.trim().slice(0, 60) : '';
      if (!sheetName) return null;
      return { type: 'excel_select_sheet', sheetName };
    }
    case 'excel_delete_sheet': {
      const sheetName =
        typeof obj.sheetName === 'string' && obj.sheetName.trim() ? obj.sheetName.trim().slice(0, 60) : undefined;
      return { type: 'excel_delete_sheet', ...(sheetName ? { sheetName } : {}) };
    }
    case 'excel_open_chart': {
      const ct = obj.chartType === 'pie' || obj.chartType === 'line' ? obj.chartType : 'bar';
      return { type: 'excel_open_chart', chartType: ct };
    }
    case 'excel_rename_sheet': {
      const name = typeof obj.name === 'string' ? obj.name.trim().slice(0, 48) : '';
      if (!name) return null;
      const targetSheetName =
        typeof obj.targetSheetName === 'string' && obj.targetSheetName.trim()
          ? obj.targetSheetName.trim().slice(0, 48)
          : undefined;
      return { type: 'excel_rename_sheet', name, ...(targetSheetName ? { targetSheetName } : {}) };
    }
    case 'excel_add_sheet': {
      const name = typeof obj.name === 'string' ? obj.name.trim().slice(0, 48) : 'Новый_лист';
      if (!Array.isArray(obj.rows) || obj.rows.length === 0) return null;
      const rows = obj.rows
        .slice(0, 120)
        .map((r) => (Array.isArray(r) ? r.slice(0, 24).map((c) => String(c ?? '')) : []))
        .filter((r) => r.length > 0);
      if (rows.length === 0) return null;
      return { type: 'excel_add_sheet', name: name || 'Новый_лист', rows };
    }
    case 'excel_sort_active': {
      const colIndex = Number(obj.colIndex);
      if (!Number.isInteger(colIndex) || colIndex < 0 || colIndex > 25) return null;
      const direction = obj.direction === 'desc' ? 'desc' : 'asc';
      return { type: 'excel_sort_active', colIndex, direction };
    }
    case 'slides_update_active': {
      const rawLayout = typeof obj.layout === 'string' ? (obj.layout.trim().toLowerCase() as NonNullable<SlideDocumentItem['layout']>) : undefined;
      const layout = rawLayout && VALID_LAYOUTS.has(rawLayout) ? rawLayout : undefined;
      const title = typeof obj.title === 'string' ? obj.title.trim().slice(0, 180) : undefined;
      const subtitle = typeof obj.subtitle === 'string' ? obj.subtitle.trim().slice(0, 240) : undefined;
      const body = typeof obj.body === 'string' ? obj.body.trim().slice(0, 2500) : undefined;
      const notes = typeof obj.notes === 'string' ? obj.notes.trim().slice(0, 1200) : undefined;
      if (!title && !subtitle && !body && !notes && !layout) return null;
      return {
        type: 'slides_update_active',
        ...(title !== undefined ? { title } : {}),
        ...(subtitle !== undefined ? { subtitle } : {}),
        ...(body !== undefined ? { body } : {}),
        ...(notes !== undefined ? { notes } : {}),
        ...(layout ? { layout } : {}),
      };
    }
    case 'slides_add_slide': {
      const title = typeof obj.title === 'string' ? obj.title.trim().slice(0, 180) : '';
      if (!title) return null;
      const rawLayout = typeof obj.layout === 'string' ? (obj.layout.trim().toLowerCase() as NonNullable<SlideDocumentItem['layout']>) : 'bullets';
      const layout = VALID_LAYOUTS.has(rawLayout) ? rawLayout : 'bullets';
      return {
        type: 'slides_add_slide',
        title,
        subtitle: typeof obj.subtitle === 'string' ? obj.subtitle.trim().slice(0, 240) : '',
        body: typeof obj.body === 'string' ? obj.body.trim().slice(0, 2500) : '• Ключевой тезис',
        layout,
        notes: typeof obj.notes === 'string' ? obj.notes.trim().slice(0, 1200) : '',
      };
    }
    case 'slides_replace_deck': {
      if (!Array.isArray(obj.slides) || obj.slides.length === 0) return null;
      const slides = obj.slides
        .slice(0, 16)
        .filter((s): s is Record<string, unknown> => Boolean(s && typeof s === 'object'))
        .map((s) => {
          const rawLayout = typeof s.layout === 'string' ? (s.layout.trim().toLowerCase() as NonNullable<SlideDocumentItem['layout']>) : 'bullets';
          return {
            title: String(s.title || 'Слайд').trim().slice(0, 180),
            subtitle: typeof s.subtitle === 'string' ? s.subtitle.trim().slice(0, 240) : '',
            body: String(s.body || '• Тезис').trim().slice(0, 2500),
            layout: VALID_LAYOUTS.has(rawLayout) ? rawLayout : 'bullets',
            notes: typeof s.notes === 'string' ? s.notes.trim().slice(0, 1200) : '',
          };
        });
      if (slides.length === 0) return null;
      const title = typeof obj.title === 'string' && obj.title.trim() ? obj.title.trim().slice(0, 120) : undefined;
      return { type: 'slides_replace_deck', slides, ...(title ? { title } : {}) };
    }
    case 'slides_set_theme': {
      const themeId = typeof obj.themeId === 'string' ? (obj.themeId.trim().toLowerCase() as SlideThemeId) : null;
      if (!themeId || !VALID_THEMES.has(themeId)) return null;
      return { type: 'slides_set_theme', themeId };
    }
    case 'slides_navigate': {
      const dir = obj.direction;
      if (dir === 'next' || dir === 'prev' || dir === 'first' || dir === 'last') {
        return { type: 'slides_navigate', direction: dir };
      }
      if (dir === 'jump') {
        const slideIndex = typeof obj.slideIndex === 'number' && obj.slideIndex >= 1 ? Math.floor(obj.slideIndex) : 1;
        return { type: 'slides_navigate', direction: 'jump', slideIndex };
      }
      return null;
    }
    case 'slides_present': {
      return { type: 'slides_present', enter: obj.enter !== false };
    }
    case 'switch_module': {
      const mode = obj.mode;
      if (mode === 'word' || mode === 'excel' || mode === 'powerpoint') {
        return { type: 'switch_module', mode };
      }
      return null;
    }
    default:
      return null;
  }
}

export function parseAiCommandEnvelope(raw: unknown): AiCommandEnvelope {
  let obj: unknown = raw;
  if (typeof raw === 'string') {
    const cleaned = raw
      .replace(/^```(?:json)?\s*/i, '')
      .replace(/```\s*$/i, '')
      .trim();
    try {
      obj = JSON.parse(cleaned);
    } catch {
      const match = /\{[\s\S]*\}/.exec(cleaned);
      if (match) {
        try {
          obj = JSON.parse(match[0]);
        } catch {
          return { reply: raw.trim(), operations: [] };
        }
      } else {
        return { reply: raw.trim(), operations: [] };
      }
    }
  }

  if (!obj || typeof obj !== 'object') {
    return { reply: String(raw || '').trim(), operations: [] };
  }

  const record = obj as Record<string, unknown>;
  const reply =
    typeof record.reply === 'string' && record.reply.trim()
      ? record.reply.trim()
      : 'Команда выполнена.';
  const rawOps = Array.isArray(record.operations) ? record.operations : [];
  const operations = rawOps
    .map(validateCommandOp)
    .filter((op): op is DocumentCommandOp => Boolean(op))
    .slice(0, 20);

  return { reply, operations };
}

export function formatCommandSummary(op: DocumentCommandOp): string {
  switch (op.type) {
    case 'word_replace_text':
      return `Word: заменить «${op.find.slice(0, 32)}» → «${op.replace.slice(0, 32)}»`;
    case 'word_replace_html':
      return `Word: обновить текст документа${op.title ? ` (${op.title})` : ''}`;
    case 'word_append_html':
      return 'Word: добавить новый блок в конец документа';
    case 'word_set_header_footer':
      return 'Word: обновить колонтитулы / водяной знак';
    case 'word_apply_redlines':
      return `Word: применить правки (${op.edits.length} шт.)`;
    case 'word_format':
      return `Word: применить форматирование (${op.format})`;
    case 'word_command':
      return `Word: выполнить команду (${op.action})`;
    case 'excel_set_cells': {
      const keys = Object.keys(op.updates);
      const preview = keys.slice(0, 3).join(', ');
      return `Excel: обновить ${keys.length} яч. (${preview}${keys.length > 3 ? '…' : ''})${op.sheetName ? ` на листе «${op.sheetName}»` : ''}`;
    }
    case 'excel_select_cell':
      return `Excel: перейти к ячейке ${op.cell}`;
    case 'excel_set_active_cell':
      return `Excel: записать «${op.value.slice(0, 32)}» в ${op.cell || 'активную ячейку'}`;
    case 'excel_select_sheet':
      return `Excel: переключиться на лист «${op.sheetName}»`;
    case 'excel_delete_sheet':
      return `Excel: удалить лист${op.sheetName ? ` «${op.sheetName}»` : ''}`;
    case 'excel_open_chart':
      return `Excel: открыть диаграмму (${op.chartType})`;
    case 'excel_rename_sheet':
      return `Excel: переименовать лист в «${op.name}»`;
    case 'excel_add_sheet':
      return `Excel: создать лист «${op.name}» (${op.rows.length} строк)`;
    case 'excel_sort_active':
      return `Excel: отсортировать столбец ${op.colIndex + 1} (${op.direction === 'asc' ? 'по возрастанию' : 'по убыванию'})`;
    case 'slides_update_active':
      return `PowerPoint: обновить активный слайд${op.title ? ` («${op.title.slice(0, 28)}»)` : ''}`;
    case 'slides_add_slide':
      return `PowerPoint: добавить слайд «${op.title.slice(0, 32)}»`;
    case 'slides_replace_deck':
      return `PowerPoint: обновить всю презентацию (${op.slides.length} слайдов)`;
    case 'slides_set_theme':
      return `PowerPoint: применить тему «${op.themeId}»`;
    case 'slides_navigate':
      return `PowerPoint: перейти (${op.direction === 'next' ? 'следующий слайд' : op.direction === 'prev' ? 'предыдущий слайд' : op.direction === 'first' ? 'первый слайд' : op.direction === 'last' ? 'последний слайд' : `слайд #${op.slideIndex}`})`;
    case 'slides_present':
      return `PowerPoint: ${op.enter !== false ? 'запустить показ слайдов' : 'выйти из показа'}`;
    case 'switch_module':
      return `Переключить редактор на ${op.mode === 'word' ? 'Word' : op.mode === 'excel' ? 'Excel' : 'PowerPoint'}`;
  }
}

/**
 * Replaces text strictly outside HTML tags (`<...>`) so document structure stays valid.
 */
export function applyWordReplaceText(
  html: string,
  find: string,
  replace: string,
  options?: { replaceAll?: boolean; caseSensitive?: boolean }
): { html: string; count: number } {
  if (!find) return { html, count: 0 };
  const escaped = find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const flags = `${options?.replaceAll === false ? '' : 'g'}${options?.caseSensitive ? '' : 'i'}`;
  const regex = new RegExp(escaped, flags);
  const parts = html.split(/(<[^>]+>)/g);
  let count = 0;

  const updated = parts
    .map((part) => {
      if (part.startsWith('<') && part.endsWith('>')) return part;
      if (options?.replaceAll === false && count > 0) return part;
      return part.replace(regex, () => {
        count += 1;
        return replace;
      });
    })
    .join('');

  return { html: updated, count };
}

export function applyWordTextRedlines(
  html: string,
  edits: Array<{ before: string; after: string; reason?: string }>
): { html: string; appliedCount: number; missed: string[] } {
  let current = html;
  let appliedCount = 0;
  const missed: string[] = [];

  for (const edit of edits) {
    const res = applyWordReplaceText(current, edit.before, edit.after, {
      replaceAll: false,
      caseSensitive: false,
    });
    if (res.count > 0) {
      current = res.html;
      appliedCount += res.count;
    } else {
      missed.push(edit.before);
    }
  }

  return { html: current, appliedCount, missed };
}
