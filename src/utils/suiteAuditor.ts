import type { ExcelSheetData, SlideDocumentItem } from './openXmlCodecs';
import { evaluateCellValue } from './formulaEngine';
import { extractTemplateVariables, lintSlideDeck } from './proOfficeFeatures';
import { auditTextSpelling } from './spellcheckEngine';

export type AuditSeverity = 'error' | 'warning' | 'info';
export type AuditModule = 'word' | 'excel' | 'powerpoint';

export interface SuiteAuditIssue {
  id: string;
  module: AuditModule;
  severity: AuditSeverity;
  title: string;
  detail: string;
  locationLabel?: string;
  jumpTarget?: {
    module: AuditModule;
    cellRef?: string;
    sheetName?: string;
    slideIndex?: number;
  };
  autoFixId?: 'fix-word-typography' | 'fix-word-pii';
  autoFixLabel?: string;
}

export interface SuiteAuditMetrics {
  wordCount: number;
  wordReadMinutes: number;
  excelSheetsCount: number;
  excelFormulaCount: number;
  excelErrorCount: number;
  slidesCount: number;
  slidesWithNotesCount: number;
  readinessPercent: number;
}

export interface SuiteAuditReport {
  generatedAt: string;
  issues: SuiteAuditIssue[];
  metrics: SuiteAuditMetrics;
}

const EXCEL_ERROR_TOKENS = ['#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#ERROR!', '#CYCLE!'];

function detectPiiMatches(text: string): { phones: number; emails: number; cards: number; inn: number } {
  const phones = (text.match(/(?:\+7|8)[\s(-]*\d{3}[\s)-]*\d{3}[\s-]*\d{2}[\s-]*\d{2}/g) || []).length;
  const emails = (text.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g) || []).length;
  const cards = (text.match(/\b(?:\d{4}[\s-]?){3}\d{4}\b/g) || []).length;
  const inn = (text.match(/\bИНН\s*:?\s*\d{10,12}\b/gi) || []).length;
  return { phones, emails, cards, inn };
}

export function runUnifiedSuiteAudit(input: {
  word: { title: string; html: string; plainText: string };
  excel: { title: string; sheets: ExcelSheetData[] };
  slides: { title: string; slides: SlideDocumentItem[] };
}): SuiteAuditReport {
  const issues: SuiteAuditIssue[] = [];

  // --- 1. WORD AUDIT ---
  const plainWord = (input.word.plainText || '').trim();
  const wordCount = plainWord ? plainWord.split(/\s+/).filter(Boolean).length : 0;
  const wordReadMinutes = Math.max(1, Math.ceil(wordCount / 180));

  if (wordCount === 0) {
    issues.push({
      id: 'word-empty',
      module: 'word',
      severity: 'warning',
      title: 'Документ Word пуст',
      detail: 'Добавьте текст вручную, через шаблон или голосовой диктовкой.',
      jumpTarget: { module: 'word' },
    });
  }

  const vars = extractTemplateVariables(input.word.html || '');
  if (vars.length > 0) {
    issues.push({
      id: 'word-unfilled-vars',
      module: 'word',
      severity: 'error',
      title: `Незаполненные поля шаблона (${vars.length})`,
      detail: `Остались переменные: ${vars.slice(0, 5).map((v) => `{{${v}}}`).join(', ')}${vars.length > 5 ? '…' : ''}. Заполните их перед отправкой документа.`,
      locationLabel: input.word.title,
      jumpTarget: { module: 'word' },
    });
  }

  const pii = detectPiiMatches(plainWord);
  const totalPii = pii.phones + pii.emails + pii.cards + pii.inn;
  if (totalPii > 0) {
    const parts: string[] = [];
    if (pii.phones > 0) parts.push(`тел.: ${pii.phones}`);
    if (pii.emails > 0) parts.push(`email: ${pii.emails}`);
    if (pii.cards > 0) parts.push(`карты: ${pii.cards}`);
    if (pii.inn > 0) parts.push(`ИНН: ${pii.inn}`);
    issues.push({
      id: 'word-pii',
      module: 'word',
      severity: 'warning',
      title: `Обнаружены персональные данные (${totalPii})`,
      detail: `Найдены чувствительные реквизиты (${parts.join(', ')}). Можно замаскировать в 1 клик перед публикацией.`,
      locationLabel: input.word.title,
      jumpTarget: { module: 'word' },
      autoFixId: 'fix-word-pii',
      autoFixLabel: 'Замаскировать ПДн',
    });
  }

  const hasStraightQuotes = /"[^"\n]{2,}"/.test(plainWord);
  const hasDoubleSpaces = / {2,}/.test(plainWord);
  const hasHyphenDash = /\s-\s/.test(plainWord);
  if (hasStraightQuotes || hasDoubleSpaces || hasHyphenDash) {
    const typReasons: string[] = [];
    if (hasStraightQuotes) typReasons.push('прямые кавычки "..." вместо «ёлочек»');
    if (hasHyphenDash) typReasons.push('дефисы вместо тире «—»');
    if (hasDoubleSpaces) typReasons.push('двойные пробелы');
    issues.push({
      id: 'word-typography',
      module: 'word',
      severity: 'info',
      title: 'Рекомендуется типографика текста',
      detail: `Найдены мелочи оформления: ${typReasons.join(', ')}.`,
      locationLabel: input.word.title,
      jumpTarget: { module: 'word' },
      autoFixId: 'fix-word-typography',
      autoFixLabel: 'Исправить типографику',
    });
  }

  if (plainWord.length >= 8) {
    const spelling = auditTextSpelling(plainWord);
    if (spelling.issues.length > 0) {
      const sampleWords = spelling.issues
        .slice(0, 4)
        .map((i) => `«${i.word}»`)
        .join(', ');
      issues.push({
        id: 'word-spelling',
        module: 'word',
        severity: spelling.issues.length >= 3 ? 'warning' : 'info',
        title: `Орфография Word: найдены возможные опечатки (${spelling.issues.length})`,
        detail: `Проверьте слова: ${sampleWords}${spelling.issues.length > 4 ? '…' : ''}. Откройте «Орфография» для исправления в 1 клик.`,
        locationLabel: input.word.title,
        jumpTarget: { module: 'word' },
      });
    }
  }

  // --- 2. EXCEL AUDIT ---
  let excelFormulaCount = 0;
  let excelErrorCount = 0;
  for (const sheet of input.excel.sheets) {
    const grid = sheet.grid || {};
    const entries = Object.entries(grid);
    if (entries.length === 0) {
      issues.push({
        id: `excel-empty-${sheet.id}`,
        module: 'excel',
        severity: 'info',
        title: `Пустой лист «${sheet.name}»`,
        detail: 'Лист не содержит данных или формул.',
        locationLabel: sheet.name,
        jumpTarget: { module: 'excel', sheetName: sheet.name },
      });
      continue;
    }

    for (const [cellRef, rawVal] of entries) {
      const str = String(rawVal ?? '').trim();
      if (str.startsWith('=')) {
        excelFormulaCount += 1;
      }
      const computed = str.startsWith('=')
        ? evaluateCellValue(cellRef, grid, new Set())
        : str;
      const errTok = EXCEL_ERROR_TOKENS.find((tok) => computed.toUpperCase().includes(tok));
      if (errTok) {
        excelErrorCount += 1;
        issues.push({
          id: `excel-err-${sheet.id}-${cellRef}`,
          module: 'excel',
          severity: 'error',
          title: `Ошибка формулы ${errTok} в ячейке ${cellRef}`,
          detail: `Лист «${sheet.name}», формула: ${str || computed}`,
          locationLabel: `${sheet.name} · ${cellRef}`,
          jumpTarget: { module: 'excel', sheetName: sheet.name, cellRef },
        });
      }
    }
  }

  // --- 3. POWERPOINT AUDIT ---
  const slidesList = input.slides.slides || [];
  const slidesWithNotesCount = slidesList.filter((s) => Boolean(s.notes && s.notes.trim())).length;
  const deckLint = lintSlideDeck(slidesList);
  for (const item of deckLint.items) {
    for (const msg of item.issues) {
      const isMissingTitle = /Отсутствует заголовок/i.test(msg);
      const isMissingNotes = /Нет заметок/i.test(msg);
      issues.push({
        id: `slides-${item.index}-${msg.slice(0, 16)}`,
        module: 'powerpoint',
        severity: isMissingTitle ? 'error' : isMissingNotes ? 'info' : 'warning',
        title: `Слайд ${item.index + 1}: ${item.title || 'Без заголовка'}`,
        detail: msg,
        locationLabel: `Слайд ${item.index + 1}`,
        jumpTarget: { module: 'powerpoint', slideIndex: item.index + 1 },
      });
    }
  }

  // Compute readiness score (0..100) from real issue counts
  const errCount = issues.filter((i) => i.severity === 'error').length;
  const warnCount = issues.filter((i) => i.severity === 'warning').length;
  const infoCount = issues.filter((i) => i.severity === 'info').length;
  const penalty = errCount * 22 + warnCount * 9 + infoCount * 3;
  const readinessPercent = Math.max(15, Math.min(100, 100 - penalty));

  return {
    generatedAt: new Date().toISOString(),
    issues,
    metrics: {
      wordCount,
      wordReadMinutes,
      excelSheetsCount: input.excel.sheets.length,
      excelFormulaCount,
      excelErrorCount,
      slidesCount: slidesList.length,
      slidesWithNotesCount,
      readinessPercent,
    },
  };
}
