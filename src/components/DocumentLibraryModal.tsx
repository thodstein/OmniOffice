import { useEffect, useMemo, useState } from 'react';
import {
  Copy,
  FileSpreadsheet,
  FileText,
  FolderKanban,
  Pin,
  PinOff,
  Plus,
  Presentation,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import {
  filterLibraryEntries,
  formatRelativeTimeRu,
  type DocumentLibraryEntry,
  type LibraryDocModule,
} from '../utils/documentLibrary';

interface DocumentLibraryModalProps {
  open: boolean;
  entries: DocumentLibraryEntry[];
  activeModule: LibraryDocModule;
  onClose: () => void;
  onSaveCurrentActive: (module: LibraryDocModule) => void;
  onSaveAllThree: () => void;
  onOpenEntry: (entry: DocumentLibraryEntry) => void;
  onTogglePin: (id: string) => void;
  onDuplicate: (id: string) => void;
  onDelete: (id: string) => void;
}

const MODULE_INFO: Record<
  LibraryDocModule,
  { label: string; ext: string; color: string; icon: typeof FileText }
> = {
  word: {
    label: 'Word',
    ext: '.docx',
    color: 'text-[#185ABD] dark:text-[#60A5FA]',
    icon: FileText,
  },
  excel: {
    label: 'Excel',
    ext: '.xlsx',
    color: 'text-[#107C41] dark:text-[#34D399]',
    icon: FileSpreadsheet,
  },
  powerpoint: {
    label: 'PowerPoint',
    ext: '.pptx',
    color: 'text-[#C43E1C] dark:text-[#FB923C]',
    icon: Presentation,
  },
};

export function DocumentLibraryModal({
  open,
  entries,
  activeModule,
  onClose,
  onSaveCurrentActive,
  onSaveAllThree,
  onOpenEntry,
  onTogglePin,
  onDuplicate,
  onDelete,
}: DocumentLibraryModalProps) {
  const [filterModule, setFilterModule] = useState<'all' | LibraryDocModule>('all');
  const [query, setQuery] = useState('');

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

  const filtered = useMemo(
    () => filterLibraryEntries(entries, { module: filterModule, query }),
    [entries, filterModule, query]
  );

  if (!open) return null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Библиотека сохранённых документов OmniOffice"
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
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#185ABD] text-white">
              <FolderKanban className="h-4.5 w-4.5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="font-display text-base font-bold leading-tight truncate">
                Мои документы OmniOffice
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400 truncate">
                Локальное хранилище · {entries.length} сохранённых файлов · Мгновенное переключение без потери правок
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть библиотеку документов"
            className="rounded-lg p-1.5 text-slate-500 transition-colors hover:bg-slate-200/70 hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-slate-100"
          >
            <X className="h-4.5 w-4.5" />
          </button>
        </div>

        {/* Save Action Strip */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-5 py-3 dark:border-slate-800 dark:bg-slate-900">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => onSaveCurrentActive(activeModule)}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#185ABD] px-3.5 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Сохранить текущий {MODULE_INFO[activeModule].label}</span>
            </button>
            <button
              type="button"
              onClick={onSaveAllThree}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
            >
              <span>Сохранить все 3 модуля</span>
            </button>
          </div>

          <div className="relative w-full sm:w-56">
            <Search
              className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Поиск по названию..."
              aria-label="Поиск по библиотеке документов"
              className="w-full rounded-lg border border-slate-200 bg-slate-50 py-1.5 pl-8 pr-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#185ABD] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
            />
          </div>
        </div>

        {/* Segmented Filter Tabs */}
        <div className="flex items-center gap-1 border-b border-slate-200 bg-slate-50/70 px-5 py-2 text-xs dark:border-slate-800 dark:bg-slate-950/40 overflow-x-auto">
          {(
            [
              { id: 'all', label: `Все (${entries.length})` },
              {
                id: 'word',
                label: `Word (${entries.filter((e) => e.module === 'word').length})`,
              },
              {
                id: 'excel',
                label: `Excel (${entries.filter((e) => e.module === 'excel').length})`,
              },
              {
                id: 'powerpoint',
                label: `PowerPoint (${entries.filter((e) => e.module === 'powerpoint').length})`,
              },
            ] as const
          ).map((tab) => {
            const active = filterModule === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setFilterModule(tab.id)}
                className={`rounded-md px-3 py-1 font-medium transition-colors whitespace-nowrap shrink-0 ${
                  active
                    ? 'bg-white text-[#185ABD] shadow-xs dark:bg-slate-800 dark:text-[#60A5FA]'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        {/* Document List */}
        <div className="flex-1 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
          {filtered.length === 0 ? (
            <div className="flex flex-col items-center justify-center px-6 py-12 text-center">
              <FolderKanban className="mb-2.5 h-8 w-8 text-slate-300 dark:text-slate-600" aria-hidden="true" />
              <p className="text-sm font-semibold text-slate-700 dark:text-slate-200">
                {entries.length === 0
                  ? 'Библиотека пока пуста'
                  : `По запросу «${query}» ничего не найдено`}
              </p>
              <p className="mt-1 max-w-md text-xs text-slate-500 dark:text-slate-400">
                {entries.length === 0
                  ? 'Сохраните текущий документ Word, книгу Excel или презентацию — вы сможете мгновенно возвращаться к ним в один клик.'
                  : 'Сбросьте фильтр или сохраните открытый документ в библиотеку.'}
              </p>
            </div>
          ) : (
            filtered.map((entry) => {
              const meta = MODULE_INFO[entry.module];
              const Icon = meta.icon;
              return (
                <div
                  key={entry.id}
                  className="flex items-center justify-between gap-3 px-5 py-3 transition-colors hover:bg-slate-50 dark:hover:bg-slate-800/50"
                >
                  <button
                    type="button"
                    onClick={() => {
                      onOpenEntry(entry);
                      onClose();
                    }}
                    className="flex flex-1 items-start gap-3 text-left min-w-0"
                  >
                    <Icon className={`mt-0.5 h-4.5 w-4.5 shrink-0 ${meta.color}`} aria-hidden="true" />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center gap-2">
                        <span className="truncate text-sm font-semibold text-slate-900 dark:text-slate-100">
                          {entry.title}
                        </span>
                        {entry.pinned && (
                          <span className="text-[11px] font-medium text-[#185ABD] dark:text-[#60A5FA] whitespace-nowrap">
                            · Закреплён
                          </span>
                        )}
                      </div>
                      <div className="mt-0.5 flex flex-wrap items-center gap-1.5 text-xs text-slate-500 dark:text-slate-400">
                        <span className={`font-medium ${meta.color}`}>{meta.label}</span>
                        <span aria-hidden="true">·</span>
                        <span className="truncate">{entry.preview}</span>
                        <span aria-hidden="true">·</span>
                        <span className="tabular-nums whitespace-nowrap">
                          {formatRelativeTimeRu(entry.updatedAt)}
                        </span>
                      </div>
                    </div>
                  </button>

                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => onTogglePin(entry.id)}
                      aria-label={entry.pinned ? `Открепить ${entry.title}` : `Закрепить ${entry.title}`}
                      title={entry.pinned ? 'Открепить' : 'Закрепить вверху'}
                      className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-slate-200/70 hover:text-[#185ABD] dark:text-slate-400 dark:hover:bg-slate-700"
                    >
                      {entry.pinned ? (
                        <PinOff className="h-3.5 w-3.5 text-[#185ABD] dark:text-[#60A5FA]" />
                      ) : (
                        <Pin className="h-3.5 w-3.5" />
                      )}
                    </button>
                    <button
                      type="button"
                      onClick={() => onDuplicate(entry.id)}
                      aria-label={`Дублировать ${entry.title}`}
                      title="Создать копию"
                      className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-slate-200/70 hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-700 dark:hover:text-slate-100"
                    >
                      <Copy className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onDelete(entry.id)}
                      aria-label={`Удалить ${entry.title}`}
                      title="Удалить из библиотеки"
                      className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-rose-50 hover:text-rose-600 dark:text-slate-400 dark:hover:bg-rose-950/60 dark:hover:text-rose-400"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>
              );
            })
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between border-t border-slate-200 bg-slate-50 px-5 py-2.5 text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950/60 dark:text-slate-400">
          <span>Хранится локально в браузере (до 30 документов) · Горячая клавиша Ctrl+O</span>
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
