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
      { keys: 'Ctrl + K', desc: 'Командная палитра и сквозной поиск по документам' },
      { keys: 'Ctrl + O', desc: 'Открыть библиотеку «Мои документы» (сохранение и переключение проектов)' },
      { keys: 'Ctrl + Shift + F', desc: 'Режим фокуса (Zen Mode) — скрыть верхние панели' },
      { keys: 'Ctrl + Shift + A', desc: 'Открыть или скрыть панель ИИ Copilot' },
      { keys: 'Alt + V', desc: 'Голосовое управление (20 команд, диктовка, чтение вслух, формулы)' },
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
      { keys: 'Esc', desc: 'Выйти из полноэкранного режима показа или режима фокуса' },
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
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 px-4 backdrop-blur-xs"
      role="dialog"
      aria-modal="true"
      aria-label="Справочник горячих клавиш MS Office"
      onClick={onClose}
    >
      <div
        className="w-full max-w-2xl rounded-xl border border-[#CBD5E1] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 shadow-2xl space-y-5"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] pb-3">
          <div className="flex items-center gap-2">
            <Keyboard className="h-4 w-4 text-[#185ABD] dark:text-[#60A5FA]" aria-hidden="true" />
            <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
              Горячие клавиши OmniOffice (стандарт MS Office)
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть справочник горячих клавиш"
            className="rounded p-1 text-[#64748B] dark:text-[#94A3B8] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
          {SHORTCUT_GROUPS.map((group) => (
            <div
              key={group.title}
              className="rounded-lg border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3.5 space-y-2.5"
            >
              <div className="text-xs font-semibold text-[#185ABD] dark:text-[#60A5FA]">{group.title}</div>
              <ul className="space-y-2 text-xs">
                {group.items.map((item) => (
                  <li key={item.keys} className="flex flex-col gap-0.5">
                    <kbd className="w-fit rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
                      {item.keys}
                    </kbd>
                    <span className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">{item.desc}</span>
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
