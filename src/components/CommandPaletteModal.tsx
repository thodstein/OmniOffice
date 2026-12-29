import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Calculator,
  Command,
  Copy,
  CornerDownLeft,
  FileSpreadsheet,
  FileText,
  Presentation,
  Search,
  X,
} from 'lucide-react';
import { safeEvalArithmetic } from '../utils/formulaEngine';
import { fuzzySearchItems } from '../utils/excelStatsDonor';

export interface CommandPaletteAction {
  id: string;
  label: string;
  category: string;
  shortcut?: string;
  onExecute: () => void;
}

export interface CrossDocSearchHit {
  id: string;
  mode: 'word' | 'excel' | 'powerpoint';
  title: string;
  snippet: string;
  onOpen: () => void;
}

interface CommandPaletteModalProps {
  open: boolean;
  actions: CommandPaletteAction[];
  searchDocuments?: (query: string) => CrossDocSearchHit[];
  onNotify?: (msg: string) => void;
  onClose: () => void;
}

function tryEvaluateQuickMath(rawQuery: string): { expr: string; formatted: string; rawValue: string } | null {
  const trimmed = rawQuery.trim();
  if (!trimmed) return null;
  const startsWithEq = trimmed.startsWith('=');
  const expr = (startsWithEq ? trimmed.slice(1) : trimmed).replace(/,/g, '.').trim();
  if (!expr) return null;
  // Must contain at least one digit and one arithmetic operator (or start with '=')
  if (!/^[0-9+\-*/^().%\s]+$/.test(expr)) return null;
  if (!startsWithEq && !/[+\-*/^%]/.test(expr)) return null;
  if (!/\d/.test(expr)) return null;

  try {
    const val = safeEvalArithmetic(expr);
    if (!Number.isFinite(val)) return null;
    const rounded = Math.round(val * 1_000_000) / 1_000_000;
    return {
      expr,
      formatted: rounded.toLocaleString('ru-RU', { maximumFractionDigits: 6 }),
      rawValue: String(rounded),
    };
  } catch {
    return null;
  }
}

export function CommandPaletteModal({
  open,
  actions,
  searchDocuments,
  onNotify,
  onClose,
}: CommandPaletteModalProps) {
  const [query, setQuery] = useState('');
  const [selectedIndex, setSelectedIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);

  const mathResult = useMemo(() => tryEvaluateQuickMath(query), [query]);

  const docHits = useMemo(() => {
    const q = query.trim();
    if (!q || q.length < 2 || !searchDocuments) return [];
    return searchDocuments(q).slice(0, 8);
  }, [query, searchDocuments]);

  const filtered = useMemo(() => {
    const rawQ = query.trim();
    if (!rawQ) return actions;
    const q = rawQ.toLowerCase();
    const exact = actions.filter((a) => `${a.label} ${a.category}`.toLowerCase().includes(q));
    const fuzzy = fuzzySearchItems(actions, rawQ, ['label', 'category'], 0.42);
    const seen = new Set<string>();
    const merged: CommandPaletteAction[] = [];
    for (const item of [...exact, ...fuzzy]) {
      if (!seen.has(item.id)) {
        seen.add(item.id);
        merged.push(item);
      }
    }
    return merged;
  }, [actions, query]);

  useEffect(() => {
    if (open) {
      setQuery('');
      setSelectedIndex(0);
      window.setTimeout(() => inputRef.current?.focus(), 20);
    }
  }, [open]);

  useEffect(() => {
    if (selectedIndex >= filtered.length) {
      setSelectedIndex(0);
    }
  }, [filtered.length, selectedIndex]);

  if (!open) return null;

  const copyMathResult = () => {
    if (!mathResult) return;
    if (navigator.clipboard?.writeText) {
      void navigator.clipboard.writeText(mathResult.rawValue);
    }
    onNotify?.(`Результат «${mathResult.formatted}» скопирован в буфер обмена.`);
    onClose();
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      onClose();
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedIndex((idx) => (filtered.length > 0 ? (idx + 1) % filtered.length : 0));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedIndex((idx) =>
        filtered.length > 0 ? (idx - 1 + filtered.length) % filtered.length : 0
      );
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (mathResult && filtered.length === 0) {
        copyMathResult();
      } else if (filtered[selectedIndex]) {
        filtered[selectedIndex].onExecute();
        onClose();
      } else if (docHits[0]) {
        docHits[0].onOpen();
        onClose();
      }
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-start justify-center bg-[#1E2430]/45 px-4 pt-20"
      role="dialog"
      aria-modal="true"
      aria-label="Командная палитра OmniOffice"
      onClick={onClose}
    >
      <div
        className="w-full max-w-xl overflow-hidden rounded-lg border border-[#CBD5E1] bg-white shadow-xl"
        onClick={(e) => e.stopPropagation()}
        onKeyDown={handleKeyDown}
      >
        <div className="flex items-center gap-2.5 border-b border-[#E2E5EC] px-4 py-3">
          <Search className="h-4 w-4 shrink-0 text-[#64748B]" aria-hidden="true" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Поиск команды, текста в документах или расчёт (=125000*1.2)..."
            aria-label="Поиск команд в палитре"
            className="flex-1 bg-transparent text-sm text-[#1E2430] placeholder:text-[#94A3B8] focus:outline-none"
          />
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть командную палитру"
            className="rounded p-1 text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#1E2430]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="max-h-96 overflow-y-auto py-1.5">
          {/* Live Instant Calculator */}
          {mathResult && (
            <div className="mx-2 mb-2 flex items-center justify-between gap-3 rounded-md border border-[#BBF7D0] bg-[#F0FDF4] px-3.5 py-2.5">
              <div className="flex items-center gap-2.5 min-w-0">
                <Calculator className="h-4 w-4 shrink-0 text-[#107C41]" aria-hidden="true" />
                <div className="min-w-0">
                  <div className="text-[11px] font-mono text-[#475569] truncate">
                    {mathResult.expr} =
                  </div>
                  <div className="text-base font-bold font-mono tabular-nums text-[#107C41]">
                    {mathResult.formatted}
                  </div>
                </div>
              </div>
              <button
                type="button"
                onClick={copyMathResult}
                className="inline-flex items-center gap-1.5 rounded bg-[#107C41] px-2.5 py-1.5 text-xs font-semibold text-white hover:bg-[#0D6635] shrink-0"
              >
                <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Копировать</span>
              </button>
            </div>
          )}

          {/* Live Cross-Document Search Matches */}
          {docHits.length > 0 && (
            <div className="mb-1.5 border-b border-[#EEF1F5] pb-1.5">
              <div className="px-4 py-1 text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                Найдено в документах ({docHits.length})
              </div>
              {docHits.map((hit) => (
                <button
                  key={hit.id}
                  type="button"
                  onClick={() => {
                    hit.onOpen();
                    onClose();
                  }}
                  className="flex w-full items-start justify-between gap-3 px-4 py-2 text-left text-xs text-[#1E2430] hover:bg-[#F8FAFC]"
                >
                  <div className="flex items-start gap-2.5 min-w-0">
                    {hit.mode === 'word' ? (
                      <FileText className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#185ABD]" />
                    ) : hit.mode === 'excel' ? (
                      <FileSpreadsheet className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#107C41]" />
                    ) : (
                      <Presentation className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#C43E1C]" />
                    )}
                    <div className="min-w-0">
                      <div className="font-semibold truncate">{hit.title}</div>
                      <div className="text-[11px] text-[#64748B] truncate">{hit.snippet}</div>
                    </div>
                  </div>
                  <span className="shrink-0 text-[10px] font-medium uppercase text-[#64748B]">
                    {hit.mode === 'word' ? 'Word' : hit.mode === 'excel' ? 'Excel' : 'Слайды'}
                  </span>
                </button>
              ))}
            </div>
          )}

          {/* Command Actions */}
          {filtered.length === 0 && !mathResult && docHits.length === 0 ? (
            <div className="px-4 py-8 text-center text-xs text-[#64748B]">
              Команд и совпадений по запросу «{query}» не найдено.
            </div>
          ) : (
            filtered.map((action, idx) => {
              const active = idx === selectedIndex;
              return (
                <button
                  key={action.id}
                  type="button"
                  onMouseEnter={() => setSelectedIndex(idx)}
                  onClick={() => {
                    action.onExecute();
                    onClose();
                  }}
                  className={`flex w-full items-center justify-between gap-4 px-4 py-2.5 text-left text-xs transition-colors ${
                    active ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#1E2430] hover:bg-[#F8FAFC]'
                  }`}
                >
                  <div className="flex items-center gap-2.5 min-w-0">
                    <Command className="h-3.5 w-3.5 shrink-0 opacity-60" aria-hidden="true" />
                    <span className="font-medium truncate">{action.label}</span>
                  </div>
                  <div className="flex items-center gap-2 shrink-0 text-[11px] text-[#64748B]">
                    <span>{action.category}</span>
                    {action.shortcut && (
                      <kbd className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-1.5 py-0.5 font-mono text-[10px] text-[#334155]">
                        {action.shortcut}
                      </kbd>
                    )}
                    {active && <CornerDownLeft className="h-3 w-3 text-[#185ABD]" aria-hidden="true" />}
                  </div>
                </button>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
}
