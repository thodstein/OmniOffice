import { useEffect } from 'react';
import { Keyboard, X } from 'lucide-react';

interface KeyboardShortcutsModalProps {
  open: boolean;
  onClose: () => void;
}

const SHORTCUT_GROUPS = [
  {
    title: 'Общие (MS Office Shell)',
    items: [
      { keys: 'Ctrl + K', desc: 'Командная палитра и сквозной поиск по документам и ТЗ' },
      { keys: 'Ctrl + Z / Ctrl + Y', desc: 'Отменить / Повторить правку в Word, Excel и Slides' },
      { keys: 'Ctrl + S', desc: 'Создать локальный Time-Travel снапшот текущего документа' },
    ],
  },
  {
    title: 'OmniWord (Документы)',
    items: [
      { keys: 'Ctrl + B / I / U', desc: 'Полужирный / Курсив / Подчёркнутый текст' },
      { keys: 'Ctrl + H', desc: 'Открыть панель «Найти и заменить»' },
    ],
  },
  {
    title: 'OmniExcel (Таблицы)',
    items: [
      { keys: 'Enter / Shift + Enter', desc: 'Перейти к ячейке ниже / выше' },
      { keys: 'Tab / Shift + Tab', desc: 'Перейти к ячейке правее / левее' },
      { keys: 'Ctrl + V (TSV/CSV)', desc: 'Вставить многострочный диапазон из Excel / Sheets' },
    ],
  },
  {
    title: 'OmniSlides (Показ слайдов)',
    items: [
      { keys: '← / → / Пробел', desc: 'Предыдущий / следующий слайд в режиме докладчика' },
      { keys: 'Esc', desc: 'Выйти из полноэкранного режима показа слайдов' },
    ],
  },
];

export function KeyboardShortcutsModal({ open, onClose }: KeyboardShortcutsModalProps) {
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#1E2430]/45 px-4"
      role="dialog"
      aria-modal="true"
      aria-label="Справочник горячих клавиш MS Office"
      onClick={onClose}
    >
      <div
        className="w-full max-w-2xl rounded-lg border border-[#CBD5E1] bg-white p-6 shadow-xl space-y-5"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between border-b border-[#E2E5EC] pb-3">
          <div className="flex items-center gap-2">
            <Keyboard className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="font-display text-sm font-semibold text-[#1E2430]">
              Горячие клавиши OmniOffice (стандарт MS Office)
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть справочник горячих клавиш"
            className="rounded p-1 text-[#64748B] hover:bg-[#F3F4F6]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
          {SHORTCUT_GROUPS.map((group) => (
            <div key={group.title} className="rounded border border-[#E2E5EC] bg-[#F8FAFC] p-3.5 space-y-2.5">
              <div className="text-xs font-semibold text-[#185ABD]">{group.title}</div>
              <ul className="space-y-2 text-xs">
                {group.items.map((item) => (
                  <li key={item.keys} className="flex flex-col gap-0.5">
                    <kbd className="w-fit rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#1E2430]">
                      {item.keys}
                    </kbd>
                    <span className="text-[11px] text-[#525C6E]">{item.desc}</span>
                  </li>
                ))}
              </ul>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
