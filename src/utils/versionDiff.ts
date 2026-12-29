export interface LocalVersionSnapshot {
  id: string;
  docKey: 'word' | 'excel' | 'slides' | 'tz';
  label: string;
  createdAt: string;
  summary: string;
  payload: string;
}

export interface DiffLine {
  type: 'same' | 'added' | 'removed';
  text: string;
}

export function computeLineDiff(beforeText: string, afterText: string): DiffLine[] {
  const beforeLines = beforeText.split(/\r?\n/);
  const afterLines = afterText.split(/\r?\n/);
  const result: DiffLine[] = [];

  const maxLen = Math.max(beforeLines.length, afterLines.length);
  for (let i = 0; i < maxLen; i += 1) {
    const oldLine = beforeLines[i];
    const newLine = afterLines[i];
    if (oldLine === newLine && oldLine !== undefined) {
      result.push({ type: 'same', text: oldLine });
    } else {
      if (oldLine !== undefined) {
        result.push({ type: 'removed', text: oldLine });
      }
      if (newLine !== undefined) {
        result.push({ type: 'added', text: newLine });
      }
    }
  }

  return result;
}

export function summarizeDiff(lines: DiffLine[]): { added: number; removed: number; unchanged: number } {
  let added = 0;
  let removed = 0;
  let unchanged = 0;
  for (const line of lines) {
    if (line.type === 'added') added += 1;
    else if (line.type === 'removed') removed += 1;
    else unchanged += 1;
  }
  return { added, removed, unchanged };
}
