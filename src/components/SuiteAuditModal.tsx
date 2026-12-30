import { useEffect, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  ArrowUpRight,
  CheckCircle2,
  FileSpreadsheet,
  FileText,
  Info,
  Presentation,
  RefreshCw,
  ShieldCheck,
  Wand2,
  X,
} from 'lucide-react';
import type { AuditModule, SuiteAuditIssue, SuiteAuditReport } from '../utils/suiteAuditor';

interface SuiteAuditModalProps {
  open: boolean;
  report: SuiteAuditReport | null;
  onClose: () => void;
  onRefresh: () => void;
  onJumpToIssue: (issue: SuiteAuditIssue) => void;
  onAutoFixIssue: (issue: SuiteAuditIssue) => void;
}

const MODULE_META: Record<AuditModule, { label: string; icon: typeof FileText; color: string }> = {
  word: { label: 'Word', icon: FileText, color: 'text-[#185ABD] dark:text-[#60A5FA]' },
  excel: { label: 'Excel', icon: FileSpreadsheet, color: 'text-[#107C41] dark:text-[#34D399]' },
  powerpoint: { label: 'PowerPoint', icon: Presentation, color: 'text-[#C43E1C] dark:text-[#FB923C]' },
};

export function SuiteAuditModal({
  open,
  report,
  onClose,
  onRefresh,
  onJumpToIssue,
  onAutoFixIssue,
}: SuiteAuditModalProps) {
  const [moduleFilter, setModuleFilter] = useState<'all' | AuditModule>('all');

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open || !report) return null;

  const filteredIssues =
    moduleFilter === 'all'
      ? report.issues
      : report.issues.filter((i) => i.module === moduleFilter);

  const errorCount = report.issues.filter((i) => i.severity === 'error').length;
  const warnCount = report.issues.filter((i) => i.severity === 'warning').length;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Проверка качества пакета OmniOffice"
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/55 p-3 sm:p-5 backdrop-blur-xs"
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="flex max-h-[88vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white text-slate-900 shadow-2xl dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-4 border-b border-slate-200 bg-slate-50 px-5 py-4 dark:border-slate-800 dark:bg-slate-950/60">
          <div className="flex items-center gap-3 min-w-0">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#107C41] text-white">
              <ShieldCheck className="h-4.5 w-4.5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="font-display text-base font-bold leading-tight truncate">
                Инспектор готовности пакета
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400 truncate">
                Сквозная проверка Word, Excel и PowerPoint перед экспортом и отправкой
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={onRefresh}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            >
              <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Обновить</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Закрыть инспектор качества"
              className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200/70 hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-slate-100"
            >
              <X className="h-4.5 w-4.5" />
            </button>
          </div>
        </div>

        {/* Summary Metrics Strip */}
        <div className="grid grid-cols-2 gap-3 border-b border-slate-200 bg-white px-5 py-3.5 sm:grid-cols-4 dark:border-slate-800 dark:bg-slate-900">
          <div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400">Готовность пакета</div>
            <div className="mt-0.5 font-mono text-lg font-bold tabular-nums text-slate-900 dark:text-slate-100">
              {report.metrics.readinessPercent}%
            </div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
              {errorCount} ошибок · {warnCount} предупрежд.
            </div>
          </div>
          <div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400">OmniWord</div>
            <div className="mt-0.5 font-mono text-lg font-bold tabular-nums text-[#185ABD] dark:text-[#60A5FA]">
              {report.metrics.wordCount}
            </div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
              слов · ~{report.metrics.wordReadMinutes} мин чтения
            </div>
          </div>
          <div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400">OmniExcel</div>
            <div className="mt-0.5 font-mono text-lg font-bold tabular-nums text-[#107C41] dark:text-[#34D399]">
              {report.metrics.excelFormulaCount}
            </div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
              формул · {report.metrics.excelSheetsCount} лист.
            </div>
          </div>
          <div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400">OmniSlides</div>
            <div className="mt-0.5 font-mono text-lg font-bold tabular-nums text-[#C43E1C] dark:text-[#FB923C]">
              {report.metrics.slidesCount}
            </div>
            <div className="text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
              слайдов · заметки: {report.metrics.slidesWithNotesCount}
            </div>
          </div>
        </div>

        {/* Filter Bar */}
        <div className="flex items-center gap-1 border-b border-slate-200 bg-slate-50/70 px-5 py-2 text-xs dark:border-slate-800 dark:bg-slate-950/40 overflow-x-auto">
          {(
            [
              { id: 'all', label: `Все замечания (${report.issues.length})` },
              {
                id: 'word',
                label: `Word (${report.issues.filter((i) => i.module === 'word').length})`,
              },
              {
                id: 'excel',
                label: `Excel (${report.issues.filter((i) => i.module === 'excel').length})`,
              },
              {
                id: 'powerpoint',
                label: `PowerPoint (${report.issues.filter((i) => i.module === 'powerpoint').length})`,
              },
            ] as const
          ).map((tab) => {
            const active = moduleFilter === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setModuleFilter(tab.id)}
                className={`rounded-md px-3 py-1 font-medium transition-colors whitespace-nowrap shrink-0 ${
                  active
                    ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-slate-100'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        {/* Issues List */}
        <div className="flex-1 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
          {filteredIssues.length === 0 ? (
            <div className="flex flex-col items-center justify-center px-6 py-12 text-center">
              <CheckCircle2 className="mb-2.5 h-9 w-9 text-[#16A34A]" aria-hidden="true" />
              <p className="text-sm font-semibold text-slate-800 dark:text-slate-100">
                Замечаний не обнаружено
              </p>
              <p className="mt-1 max-w-md text-xs text-slate-500 dark:text-slate-400">
                Документы проверены на ошибки формул, незаполненные переменные, персональные данные, типографику и перегруженные слайды.
              </p>
            </div>
          ) : (
            filteredIssues.map((issue) => {
              const modMeta = MODULE_META[issue.module];
              const SevIcon =
                issue.severity === 'error'
                  ? AlertCircle
                  : issue.severity === 'warning'
                    ? AlertTriangle
                    : Info;
              const sevColor =
                issue.severity === 'error'
                  ? 'text-[#DC2626] dark:text-[#F87171]'
                  : issue.severity === 'warning'
                    ? 'text-[#D97706] dark:text-[#FBBF24]'
                    : 'text-[#185ABD] dark:text-[#60A5FA]';
              const sevLabel =
                issue.severity === 'error'
                  ? 'Ошибка'
                  : issue.severity === 'warning'
                    ? 'Внимание'
                    : 'Совет';

              return (
                <div
                  key={issue.id}
                  className="flex flex-col gap-2.5 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between"
                >
                  <div className="flex items-start gap-3 min-w-0">
                    <SevIcon className={`mt-0.5 h-4 w-4 shrink-0 ${sevColor}`} aria-hidden="true" />
                    <div className="min-w-0">
                      <div className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                        {issue.title}
                      </div>
                      <p className="mt-0.5 text-xs text-slate-600 dark:text-slate-400">
                        {issue.detail}
                      </p>
                      <div className="mt-1 flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
                        <span className={`font-semibold ${sevColor}`}>{sevLabel}</span>
                        <span aria-hidden="true">·</span>
                        <span className={`font-medium ${modMeta.color}`}>{modMeta.label}</span>
                        {issue.locationLabel && (
                          <>
                            <span aria-hidden="true">·</span>
                            <span className="font-mono">{issue.locationLabel}</span>
                          </>
                        )}
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-2 shrink-0 pl-7 sm:pl-0">
                    {issue.autoFixId && (
                      <button
                        type="button"
                        onClick={() => onAutoFixIssue(issue)}
                        className="inline-flex items-center gap-1 rounded-md bg-[#185ABD] px-2.5 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C] whitespace-nowrap"
                      >
                        <Wand2 className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>{issue.autoFixLabel || 'Исправить'}</span>
                      </button>
                    )}
                    {issue.jumpTarget && (
                      <button
                        type="button"
                        onClick={() => {
                          onJumpToIssue(issue);
                          onClose();
                        }}
                        className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                      >
                        <span>Перейти</span>
                        <ArrowUpRight className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    )}
                  </div>
                </div>
              );
            })
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between border-t border-slate-200 bg-slate-50 px-5 py-2.5 text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950/60 dark:text-slate-400">
          <span>Проверка выполняется локально без отправки файлов в сеть</span>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md border border-slate-300 bg-white px-3 py-1 font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
          >
            Закрыть
          </button>
        </div>
      </div>
    </div>
  );
}
