import test from 'node:test';
import assert from 'node:assert/strict';
import { runUnifiedSuiteAudit } from './suiteAuditor';

test('suiteAuditor: detects unfilled variables, PII, typography, Excel formula errors, and slide issues', () => {
  const report = runUnifiedSuiteAudit({
    word: {
      title: 'Договор.docx',
      html: '<h1>Договор для {{Компания}}</h1><p>Контакт: +7 (999) 123-45-67, test@example.com. "Цитата" - пример.</p>',
      plainText: 'Договор для {{Компания}} Контакт: +7 (999) 123-45-67, test@example.com. "Цитата" - пример.',
    },
    excel: {
      title: 'План.xlsx',
      sheets: [
        {
          id: 'sh1',
          name: 'Бюджет',
          grid: {
            A1: 'Показатель',
            B1: 'Значение',
            A2: 'Доход',
            B2: '100',
            A3: 'Деление на 0',
            B3: '=100/0',
          },
        },
      ],
    },
    slides: {
      title: 'Презентация',
      slides: [
        {
          id: 'sl1',
          title: '',
          subtitle: '',
          body: 'Много текста '.repeat(75),
          notes: '',
        },
      ],
    },
  });

  assert.ok(report.issues.some((i) => i.id === 'word-unfilled-vars' && i.severity === 'error'));
  assert.ok(report.issues.some((i) => i.id === 'word-pii' && i.autoFixId === 'fix-word-pii'));
  assert.ok(report.issues.some((i) => i.id === 'word-typography' && i.autoFixId === 'fix-word-typography'));
  assert.ok(report.issues.some((i) => i.module === 'excel' && i.jumpTarget?.cellRef === 'B3'));
  assert.ok(report.issues.some((i) => i.module === 'powerpoint' && i.jumpTarget?.slideIndex === 1));
  assert.equal(report.metrics.excelFormulaCount, 1);
  assert.equal(report.metrics.excelErrorCount, 1);
  assert.ok(report.metrics.readinessPercent < 70);
});

test('suiteAuditor: clean documents report high readiness and zero errors', () => {
  const report = runUnifiedSuiteAudit({
    word: {
      title: 'Отчёт.docx',
      html: '<h1>Итоги года</h1><p>Все ключевые показатели выполнены в срок и в рамках бюджета.</p>',
      plainText: 'Итоги года Все ключевые показатели выполнены в срок и в рамках бюджета.',
    },
    excel: {
      title: 'Финансы.xlsx',
      sheets: [
        {
          id: 'sh1',
          name: 'KPI',
          grid: { A1: 'Сумма', B1: '100', B2: '=B1*2' },
        },
      ],
    },
    slides: {
      title: 'Отчёт',
      slides: [
        {
          id: 'sl1',
          title: 'Итоги года',
          subtitle: 'Короткий подзаголовок',
          body: '• Выручка выросла\n• Расходы снижены',
          notes: 'Подробные заметки докладчика для уверенного выступления на сцене.',
        },
      ],
    },
  });

  assert.equal(report.issues.filter((i) => i.severity === 'error').length, 0);
  assert.equal(report.metrics.excelErrorCount, 0);
  assert.equal(report.metrics.slidesWithNotesCount, 1);
  assert.ok(report.metrics.readinessPercent >= 90);
});
