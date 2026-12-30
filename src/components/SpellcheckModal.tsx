import { useEffect, useMemo, useState } from 'react';
import { SpellCheck2, CheckCircle2, PlusCircle, RefreshCw, X } from 'lucide-react';
import {
  addWordToCustomDictionary,
  auditTextSpelling,
  loadCustomDictionary,
  replaceMisspelledWordInHtml,
  type SpellingIssue,
} from '../utils/spellcheckEngine';

interface SpellcheckModalProps {
  isOpen: boolean;
  onClose: () => void;
  wordHtml: string;
  wordPlainText: string;
  slidesPlainText: string;
  onApplyWordHtml: (nextHtml: string, summary: string) => void;
}

export function SpellcheckModal({
  isOpen,
  onClose,
  wordHtml,
  wordPlainText,
  slidesPlainText,
  onApplyWordHtml,
}: SpellcheckModalProps) {
  const [scope, setScope] = useState<'word' | 'slides'>('word');
  const [revision, setRevision] = useState<number>(0);
  const [customCount, setCustomCount] = useState<number>(() => loadCustomDictionary().length);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isOpen, onClose]);

  const audit = useMemo(() => {
    void revision;
    const text = scope === 'word' ? wordPlainText : slidesPlainText;
    return auditTextSpelling(text);
  }, [scope, wordPlainText, slidesPlainText, revision]);

  if (!isOpen) return null;

  const handleReplace = (issue: SpellingIssue, replacement: string) => {
    if (scope !== 'word') return;
    const res = replaceMisspelledWordInHtml(wordHtml, issue.word, replacement);
    if (res.replacements > 0) {
      onApplyWordHtml(
        res.html,
        `Исправлено «${issue.word}» → «${replacement}» (${res.replacements} вх.)`
      );
      setStatusMessage(`Заменено «${issue.word}» на «${replacement}» (${res.replacements}).`);
      setRevision((r) => r + 1);
    }
  };

  const handleAddToDict = (word: string) => {
    const updated = addWordToCustomDictionary(word);
    setCustomCount(updated.length);
    setStatusMessage(`Слово «${word}» добавлено в пользовательский словарь.`);
    setRevision((r) => r + 1);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 backdrop-blur-[2px] p-3 sm:p-5"
      role="dialog"
      aria-modal="true"
      aria-label="Оффлайн-проверка орфографии RU + EN (nspell)"
      onClick={onClose}
    >
      <div
        className="flex max-h-[86vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-[#D8DDE6] bg-white shadow-2xl dark:border-[#334155] dark:bg-[#0F172A]"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5 dark:border-[#1E293B] dark:bg-[#1E293B]">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#185ABD] text-white">
              <SpellCheck2 className="h-4 w-4" aria-hidden="true" />
            </div>
            <div>
              <h2 className="text-sm font-bold text-[#0F172A] dark:text-[#F8FAFC]">
                Оффлайн-орфография RU + EN (Hunspell / nspell)
              </h2>
              <p className="text-[11px] text-[#64748B] dark:text-[#94A3B8]">
                Проверено слов: <span className="font-mono tabular-nums">{audit.checkedWords}</span> ·
                В вашем словаре: <span className="font-mono tabular-nums">{customCount}</span>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => setRevision((r) => r + 1)}
              className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#E2E8F0]"
            >
              <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Перепроверить</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Закрыть проверку орфографии"
              className="rounded-md p-1.5 text-[#64748B] hover:bg-[#E2E8F0] dark:text-[#94A3B8] dark:hover:bg-[#334155]"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Scope Tabs */}
        <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-white px-5 pt-2 dark:border-[#1E293B] dark:bg-[#0F172A]">
          <div className="flex gap-1">
            <button
              type="button"
              onClick={() => setScope('word')}
              className={`border-b-2 px-3 py-2 text-xs font-semibold transition-colors ${
                scope === 'word'
                  ? 'border-[#185ABD] text-[#185ABD] dark:border-[#60A5FA] dark:text-[#60A5FA]'
                  : 'border-transparent text-[#64748B] hover:text-[#1E2430] dark:text-[#94A3B8]'
              }`}
            >
              Документ Word
            </button>
            <button
              type="button"
              onClick={() => setScope('slides')}
              className={`border-b-2 px-3 py-2 text-xs font-semibold transition-colors ${
                scope === 'slides'
                  ? 'border-[#C43E1C] text-[#C43E1C] dark:border-[#FB923C] dark:text-[#FB923C]'
                  : 'border-transparent text-[#64748B] hover:text-[#1E2430] dark:text-[#94A3B8]'
              }`}
            >
              Слайды PowerPoint
            </button>
          </div>
          <span className="text-[11px] font-mono tabular-nums text-[#64748B] dark:text-[#94A3B8]">
            Найдено опечаток: {audit.issues.length}
          </span>
        </div>

        {/* Content */}
        <div className="flex-1 overflow-y-auto p-5 space-y-3">
          {statusMessage && (
            <div className="rounded-lg border border-[#BBF7D0] bg-[#F0FDF4] px-3 py-2 text-xs font-medium text-[#166534] dark:border-[#14532D] dark:bg-[#052E16]/40 dark:text-[#86EFAC]">
              {statusMessage}
            </div>
          )}

          {audit.issues.length === 0 ? (
            <div className="flex flex-col items-center justify-center py-12 text-center">
              <CheckCircle2 className="h-10 w-10 text-[#107C41] dark:text-[#34D399] mb-2.5" />
              <div className="text-sm font-semibold text-[#0F172A] dark:text-[#F8FAFC]">
                Орфографических ошибок не обнаружено
              </div>
              <p className="mt-1 max-w-sm text-xs text-[#64748B] dark:text-[#94A3B8]">
                Текст проверен локальным движком Hunspell (nspell) на русском и английском языках без отправки в интернет.
              </p>
            </div>
          ) : (
            audit.issues.map((issue) => (
              <div
                key={issue.normalized}
                className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5 dark:border-[#334155] dark:bg-[#1E293B]"
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <span className="text-sm font-bold text-[#DC2626] dark:text-[#F87171] underline decoration-wavy">
                      {issue.word}
                    </span>
                    <span className="text-[11px] font-mono text-[#64748B] dark:text-[#94A3B8]">
                      ×{issue.count} · {issue.language.toUpperCase()}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => handleAddToDict(issue.word)}
                    className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-medium text-[#334155] hover:bg-[#F1F5F9] dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#CBD5E1]"
                  >
                    <PlusCircle className="h-3 w-3" aria-hidden="true" />
                    <span>В словарь</span>
                  </button>
                </div>

                <p className="mt-1.5 text-[11px] text-[#64748B] dark:text-[#94A3B8] italic">
                  {issue.context}
                </p>

                {issue.suggestions.length > 0 && (
                  <div className="mt-2.5 flex flex-wrap items-center gap-1.5">
                    <span className="text-[11px] text-[#64748B] dark:text-[#94A3B8]">
                      {scope === 'word' ? 'Заменить на:' : 'Варианты:'}
                    </span>
                    {issue.suggestions.map((sug) => (
                      <button
                        key={sug}
                        type="button"
                        disabled={scope !== 'word'}
                        onClick={() => handleReplace(issue, sug)}
                        className="rounded-md bg-[#EFF6FF] px-2.5 py-1 text-xs font-semibold text-[#185ABD] hover:bg-[#DBEAFE] disabled:cursor-default dark:bg-[#1E3A8A]/40 dark:text-[#93C5FD] dark:hover:bg-[#1E3A8A]/70"
                      >
                        {sug}
                      </button>
                    ))}
                  </div>
                )}
              </div>
            ))
          )}
        </div>
      </div>
    </div>
  );
}
