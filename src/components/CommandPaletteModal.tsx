import { useEffect, useRef, useState } from 'react';
import { Command, CornerDownLeft, Search, X } from 'lucide-react';

export interface CommandPaletteAction {
  id: string;
  label: string;
  category: string;
  shortcut?: string;
  onExecute: () => void;
}

interface CommandPaletteModalProps {
  open: boolean;
  actions: CommandPaletteAction[];
  onClose: () => void;
}

export function CommandPaletteModal({ open, actions, onClose }: CommandPaletteModalProps) {
  const [query, setQuery] = useState('');
  const [selectedIndex, setSelectedIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);

  const filtered = actions.filter((a) => {
    const q = query.trim().toLowerCase();
    if (!q) return true;
    return `${a.label} ${a.category}`.toLowerCase().includes(q);
  });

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
    } else if (e.key === 'Enter' && filtered[selectedIndex]) {
      e.preventDefault();
      filtered[selectedIndex].onExecute();
      onClose();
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
            placeholder="Поиск команды, документа или действия (Ctrl+K)..."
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

        <div className="max-h-80 overflow-y-auto py-1.5">
          {filtered.length === 0 ? (
            <div className="px-4 py-8 text-center text-xs text-[#64748B]">
              Команд по запросу «{query}» не найдено.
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
