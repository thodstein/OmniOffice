import type { CellGrid } from './formulaEngine';
import { colIndexToLetter, evaluateCellValue } from './formulaEngine';

export interface OfficeMacroDefinition {
  id: string;
  target: 'word' | 'excel';
  name: string;
  description: string;
}

export const BUILTIN_MACROS: OfficeMacroDefinition[] = [
  {
    id: 'word-clean-spacing',
    target: 'word',
    name: 'Нормализовать пробелы',
    description: 'Убирает двойные пробелы и лишние переносы по всему документу Word.',
  },
  {
    id: 'word-auto-number',
    target: 'word',
    name: 'Автонумерация разделов',
    description: 'Проставляет сквозную нумерацию перед заголовками (# или ##).',
  },
  {
    id: 'word-extract-tasks',
    target: 'word',
    name: 'Собрать чек-лист задач',
    description: 'Находит пункты с «- [ ]» или нумерованные шаги и добавляет сводку в конец.',
  },
  {
    id: 'word-smart-quotes',
    target: 'word',
    name: 'Типографика «ёлочки»',
    description: 'Заменяет прямые двойные кавычки "..." на русские типографские «...».',
  },
  {
    id: 'excel-add-10-percent',
    target: 'excel',
    name: 'Резерв +10% (столбец C)',
    description: 'Увеличивает числовые значения в C2:C6 на 10% (округление вверх) с пересчётом формул.',
  },
  {
    id: 'excel-sort-col-c-desc',
    target: 'excel',
    name: 'Сортировка C ↓',
    description: 'Упорядочивает строки 2–6 по убыванию значений в столбце C.',
  },
  {
    id: 'excel-normalize-caps',
    target: 'excel',
    name: 'Заглавная буква (столбец A)',
    description: 'Приводит текст ячеек столбца A (строки 2–10) к аккуратному виду с заглавной буквы.',
  },
  {
    id: 'excel-fill-share',
    target: 'excel',
    name: 'Доля % в столбце D',
    description: 'Рассчитывает процентную долю каждой строки (C2:C6) от суммы C7 и пишет в столбец D.',
  },
];

export function runWordMacro(macroId: string, text: string): string {
  if (macroId === 'word-clean-spacing') {
    return text
      .split(/\r?\n/)
      .map((line) => line.replace(/[ \t]{2,}/g, ' ').trimEnd())
      .join('\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  if (macroId === 'word-auto-number') {
    let counter = 0;
    return text
      .split(/\r?\n/)
      .map((line) => {
        const m = /^(#{1,3}\s+)(?:\d+\.\s+)?(.+)$/.exec(line);
        if (!m) return line;
        counter += 1;
        return `${m[1]}${counter}. ${m[2]}`;
      })
      .join('\n');
  }

  if (macroId === 'word-smart-quotes') {
    return text.replace(/"([^"\n]+)"/g, '«$1»');
  }

  if (macroId === 'word-extract-tasks') {
    const lines = text.split(/\r?\n/);
    const items = lines
      .map((l) => l.trim())
      .filter((l) => /^- \[ \]/.test(l) || /^\d+\.\s+/.test(l))
      .slice(0, 8);
    if (items.length === 0) return text;
    const summary = `\n\n## Сводка задач (${items.length})\n` + items.map((it) => `- [ ] ${it.replace(/^- \[ \]\s*|^\d+\.\s+/, '')}`).join('\n');
    return `${text.trim()}${summary}`;
  }

  return text;
}

export function runExcelMacro(macroId: string, grid: CellGrid, cols = 5): CellGrid {
  const next: CellGrid = { ...grid };

  if (macroId === 'excel-add-10-percent') {
    for (let r = 2; r <= 6; r += 1) {
      const ref = `C${r}`;
      const raw = next[ref];
      if (raw && !raw.startsWith('=')) {
        const num = Number(raw);
        if (Number.isFinite(num)) {
          next[ref] = String(Math.ceil(num * 1.1));
        }
      }
    }
    return next;
  }

  if (macroId === 'excel-sort-col-c-desc') {
    const rowData: Array<{ sortVal: number; cells: string[] }> = [];
    for (let r = 2; r <= 6; r += 1) {
      const cells: string[] = [];
      for (let c = 0; c < cols; c += 1) {
        cells.push(next[`${colIndexToLetter(c)}${r}`] ?? '');
      }
      const sortVal = Number(evaluateCellValue(`C${r}`, next)) || 0;
      rowData.push({ sortVal, cells });
    }
    rowData.sort((a, b) => b.sortVal - a.sortVal);
    rowData.forEach((row, idx) => {
      const targetRow = idx + 2;
      row.cells.forEach((val, c) => {
        next[`${colIndexToLetter(c)}${targetRow}`] = val;
      });
    });
    return next;
  }

  if (macroId === 'excel-normalize-caps') {
    for (let r = 2; r <= 10; r += 1) {
      const ref = `A${r}`;
      const raw = next[ref]?.trim();
      if (raw && !raw.startsWith('=')) {
        next[ref] = raw.charAt(0).toUpperCase() + raw.slice(1);
      }
    }
    return next;
  }

  if (macroId === 'excel-fill-share') {
    let total = 0;
    for (let r = 2; r <= 6; r += 1) {
      const val = Number(evaluateCellValue(`C${r}`, next));
      if (Number.isFinite(val)) total += val;
    }
    if (total > 0) {
      next.D1 = 'Доля %';
      for (let r = 2; r <= 6; r += 1) {
        const val = Number(evaluateCellValue(`C${r}`, next));
        if (Number.isFinite(val)) {
          next[`D${r}`] = `${Math.round((val / total) * 100)}%`;
        }
      }
    }
    return next;
  }

  return next;
}
