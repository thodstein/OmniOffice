import { useEffect, useState } from 'react';
import { BookMarked, Check, FileCheck2, GitPullRequest, X } from 'lucide-react';
import {
  buildFootnotesHtmlBlock,
  checkRussianEnglishTypography,
  createTrackRevision,
  renumberFootnotes,
  resolveTrackRevision,
  type TrackRevisionItem,
  type WordFootnoteItem,
} from '../utils/wordProEngine';

interface WordProModalProps {
  open: boolean;
  plainText: string;
  headerText: string;
  footerText: string;
  onChangeHeaderFooter: (header: string, footer: string) => void;
  onInsertHtml: (html: string) => void;
  onApplyAutoFixText: (text: string) => void;
  onClose: () => void;
  onNotify: (msg: string) => void;
}

export function WordProModal({
  open,
  plainText,
  headerText,
  footerText,
  onChangeHeaderFooter,
  onInsertHtml,
  onApplyAutoFixText,
  onClose,
  onNotify,
}: WordProModalProps) {
  const [tab, setTab] = useState<'track' | 'footnotes' | 'headers' | 'spell'>('track');
  const [revisions, setRevisions] = useState<TrackRevisionItem[]>(() => [
    createTrackRevision('Юрист (Рецензия)', 'срок оплаты 30 дней', 'срок оплаты 15 банковских дней'),
    createTrackRevision('Руководитель', '', 'Добавить ответственность за задержку поставки.'),
  ]);
  const [newBefore, setNewBefore] = useState('');
  const [newAfter, setNewAfter] = useState('');
  const [newAuthor, setNewAuthor] = useState('Редактор');

  const [footnotes, setFootnotes] = useState<WordFootnoteItem[]>(() =>
    renumberFootnotes([
      { id: 'fn-1', text: 'Расчёт выполнен по актуальным данным локального листа Excel.' },
    ])
  );
  const [fnDraft, setFnDraft] = useState('');

  const [hdrDraft, setHdrDraft] = useState(headerText);
  const [ftrDraft, setFtrDraft] = useState(footerText);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const issues = checkRussianEnglishTypography(plainText);

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Word Pro: Рецензирование, сноски, колонтитулы и орфография"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/45 p-0 sm:p-4"
    >
      <div className="flex max-h-[88vh] w-full max-w-3xl flex-col rounded-t-2xl sm:rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-xl">
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] px-5 py-3.5">
          <div className="flex items-center gap-2">
            <FileCheck2 className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
              Word Pro — Рецензирование, сноски, колонтитулы A4 и корректор RU/EN
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть Word Pro"
            className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex items-center gap-1 border-b border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-4 py-2 overflow-x-auto text-xs">
          {[
            { id: 'track' as const, label: `Контроль правок (${revisions.filter((r) => r.status === 'pending').length})` },
            { id: 'footnotes' as const, label: `Сноски (${footnotes.length})` },
            { id: 'headers' as const, label: 'Колонтитулы A4' },
            { id: 'spell' as const, label: `Орфография (${issues.length})` },
          ].map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => setTab(t.id)}
              className={`rounded px-3 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                tab === t.id
                  ? 'bg-[#185ABD] text-white font-semibold'
                  : 'text-[#475569] dark:text-[#CBD5E1] hover:bg-[#E2E8F0] dark:hover:bg-[#334155]'
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>

        <div className="flex-1 overflow-y-auto p-5 text-xs space-y-4">
          {tab === 'track' && (
            <div className="space-y-3">
              <div className="grid grid-cols-1 gap-2 sm:grid-cols-3 rounded border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3">
                <input
                  value={newAuthor}
                  onChange={(e) => setNewAuthor(e.target.value)}
                  placeholder="Автор правки"
                  className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 text-[#1E2430] dark:text-[#F1F5F9]"
                />
                <input
                  value={newBefore}
                  onChange={(e) => setNewBefore(e.target.value)}
                  placeholder="Было (удалить)"
                  className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 text-[#1E2430] dark:text-[#F1F5F9]"
                />
                <div className="flex gap-1.5">
                  <input
                    value={newAfter}
                    onChange={(e) => setNewAfter(e.target.value)}
                    placeholder="Стало (вставить)"
                    className="flex-1 min-w-0 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 text-[#1E2430] dark:text-[#F1F5F9]"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      if (!newBefore.trim() && !newAfter.trim()) return;
                      setRevisions((prev) => [createTrackRevision(newAuthor, newBefore, newAfter), ...prev]);
                      setNewBefore('');
                      setNewAfter('');
                    }}
                    className="rounded bg-[#185ABD] px-2.5 py-1.5 font-semibold text-white shrink-0"
                  >
                    + Правка
                  </button>
                </div>
              </div>

              <div className="space-y-2">
                {revisions.map((r) => (
                  <div
                    key={r.id}
                    className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 rounded border border-[#E2E5EC] dark:border-[#334155] p-3"
                  >
                    <div className="space-y-1">
                      <div className="flex items-center gap-2 text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
                        <GitPullRequest className="h-3.5 w-3.5 text-[#185ABD]" />
                        <span className="font-semibold text-[#1E2430] dark:text-[#F1F5F9]">{r.author}</span>
                        <span>·</span>
                        <span>
                          {r.status === 'accepted'
                            ? 'Принято'
                            : r.status === 'rejected'
                              ? 'Отклонено'
                              : 'Ожидает решения'}
                        </span>
                      </div>
                      <div className="flex flex-wrap items-center gap-2">
                        {r.beforeText && (
                          <span className="rounded bg-[#FEF2F2] px-1.5 py-0.5 text-[#B91C1C] line-through">
                            {r.beforeText}
                          </span>
                        )}
                        {r.afterText && (
                          <span className="rounded bg-[#F0FDF4] px-1.5 py-0.5 text-[#166534] underline">
                            {r.afterText}
                          </span>
                        )}
                      </div>
                    </div>
                    {r.status === 'pending' && (
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => {
                            setRevisions((prev) => resolveTrackRevision(prev, r.id, 'accepted'));
                            if (r.afterText) {
                              onInsertHtml(`<p>${r.afterText}</p>`);
                            }
                            onNotify(`Правка от «${r.author}» принята.`);
                          }}
                          className="inline-flex items-center gap-1 rounded bg-[#16A34A] px-2.5 py-1 text-[11px] font-semibold text-white"
                        >
                          <Check className="h-3 w-3" /> Принять
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setRevisions((prev) => resolveTrackRevision(prev, r.id, 'rejected'));
                            onNotify(`Правка от «${r.author}» отклонена.`);
                          }}
                          className="rounded border border-[#CBD5E1] dark:border-[#475569] px-2.5 py-1 text-[11px] font-medium text-[#334155] dark:text-[#CBD5E1]"
                        >
                          Отклонить
                        </button>
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}

          {tab === 'footnotes' && (
            <div className="space-y-3">
              <div className="flex gap-2">
                <input
                  value={fnDraft}
                  onChange={(e) => setFnDraft(e.target.value)}
                  placeholder="Текст новой сноски (например: Источник — отчёт за Q4 2026)"
                  className="flex-1 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
                />
                <button
                  type="button"
                  onClick={() => {
                    if (!fnDraft.trim()) return;
                    setFootnotes((prev) =>
                      renumberFootnotes([...prev, { id: `fn-${Date.now()}`, text: fnDraft }])
                    );
                    setFnDraft('');
                  }}
                  className="rounded bg-[#185ABD] px-3 py-2 font-semibold text-white whitespace-nowrap"
                >
                  Добавить сноску
                </button>
              </div>
              <div className="space-y-1.5">
                {footnotes.map((fn) => (
                  <div
                    key={fn.id}
                    className="flex items-center justify-between gap-3 rounded border border-[#E2E5EC] dark:border-[#334155] px-3 py-2"
                  >
                    <div className="flex items-start gap-2">
                      <BookMarked className="mt-0.5 h-3.5 w-3.5 text-[#185ABD] shrink-0" />
                      <span>
                        <sup className="font-mono font-bold text-[#185ABD] mr-1">[{fn.number}]</sup>
                        {fn.text}
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setFootnotes((prev) => renumberFootnotes(prev.filter((i) => i.id !== fn.id)))
                      }
                      aria-label="Удалить сноску"
                      className="text-[#64748B] hover:text-[#DC2626]"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
              <button
                type="button"
                disabled={footnotes.length === 0}
                onClick={() => {
                  onInsertHtml(buildFootnotesHtmlBlock(footnotes));
                  onNotify(`Блок сносок (${footnotes.length} шт.) вставлен в документ Word.`);
                  onClose();
                }}
                className="rounded bg-[#185ABD] px-4 py-2 font-semibold text-white disabled:opacity-50"
              >
                Вставить нумерованный блок сносок в документ
              </button>
            </div>
          )}

          {tab === 'headers' && (
            <div className="space-y-3">
              <label className="block space-y-1">
                <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">
                  Верхний колонтитул (A4 / печать)
                </span>
                <input
                  value={hdrDraft}
                  onChange={(e) => setHdrDraft(e.target.value)}
                  placeholder="Например: OmniOffice · Конфиденциально"
                  className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
                />
              </label>
              <label className="block space-y-1">
                <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">
                  Нижний колонтитул (автонумерация поддерживается)
                </span>
                <input
                  value={ftrDraft}
                  onChange={(e) => setFtrDraft(e.target.value)}
                  placeholder="Например: Страница {page} · 2026"
                  className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
                />
              </label>
              <button
                type="button"
                onClick={() => {
                  onChangeHeaderFooter(hdrDraft, ftrDraft);
                  onNotify('Колонтитулы A4 обновлены для просмотра и печати.');
                  onClose();
                }}
                className="rounded bg-[#185ABD] px-4 py-2 font-semibold text-white"
              >
                Применить колонтитулы A4
              </button>
            </div>
          )}

          {tab === 'spell' && (
            <div className="space-y-3">
              {issues.length === 0 ? (
                <div className="rounded border border-[#BBF7D0] bg-[#F0FDF4] p-4 text-[#166534] font-medium">
                  Замечаний по типографике и орфографии RU/EN не найдено.
                </div>
              ) : (
                <>
                  <div className="space-y-2">
                    {issues.map((iss) => (
                      <div
                        key={iss.id}
                        className="rounded border border-[#E2E5EC] dark:border-[#334155] px-3 py-2.5 space-y-0.5"
                      >
                        <div className="font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
                          <span className="text-[#DC2626]">{iss.token}</span> →{' '}
                          <span className="text-[#16A34A]">{iss.suggestion}</span>
                        </div>
                        <p className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">{iss.reason}</p>
                      </div>
                    ))}
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onApplyAutoFixText(plainText);
                      onNotify(`Применена автокоррекция типографики (${issues.length} рекомендаций).`);
                      onClose();
                    }}
                    className="rounded bg-[#185ABD] px-4 py-2 font-semibold text-white"
                  >
                    Исправить всё автоматически
                  </button>
                </>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
