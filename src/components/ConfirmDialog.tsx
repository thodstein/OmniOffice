import { AlertTriangle, ShieldCheck, X } from 'lucide-react';

interface ConfirmDialogProps {
  open: boolean;
  title: string;
  description: string;
  details?: string[];
  confirmLabel: string;
  cancelLabel?: string;
  variant?: 'primary' | 'danger';
  isBusy?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function ConfirmDialog({
  open,
  title,
  description,
  details,
  confirmLabel,
  cancelLabel = 'Отмена',
  variant = 'primary',
  isBusy = false,
  onConfirm,
  onCancel,
}: ConfirmDialogProps) {
  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 p-4 backdrop-blur-xs"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-dialog-title"
    >
      <div className="w-full max-w-lg rounded-xl border border-[#E2E5EC] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-2xl">
        <div className="flex items-start justify-between gap-4 border-b border-[#E2E5EC] dark:border-[#334155] px-6 py-4">
          <div className="flex items-center gap-3">
            {variant === 'danger' ? (
              <AlertTriangle className="h-5 w-5 shrink-0 text-[#DC2626]" aria-hidden="true" />
            ) : (
              <ShieldCheck className="h-5 w-5 shrink-0 text-[#185ABD] dark:text-[#60A5FA]" aria-hidden="true" />
            )}
            <h2
              id="confirm-dialog-title"
              className="font-display text-base font-semibold text-[#1E2430] dark:text-[#F8FAFC]"
            >
              {title}
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            disabled={isBusy}
            aria-label="Закрыть окно подтверждения"
            className="rounded p-1 text-[#525C6E] dark:text-[#94A3B8] transition-colors hover:bg-[#F3F4F6] dark:hover:bg-[#334155] hover:text-[#1E2430] dark:hover:text-[#F8FAFC]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-3 px-6 py-5 text-sm leading-relaxed text-[#334155] dark:text-[#CBD5E1]">
          <p>{description}</p>
          {details && details.length > 0 && (
            <ul className="space-y-1.5 rounded-md border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-4 py-3 text-xs text-[#334155] dark:text-[#CBD5E1]">
              {details.map((item, idx) => (
                <li key={idx} className="break-words">
                  • {item}
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="flex items-center justify-end gap-3 border-t border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-6 py-3.5 rounded-b-xl">
          <button
            type="button"
            onClick={onCancel}
            disabled={isBusy}
            className="rounded-md border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-4 py-2 text-sm font-medium text-[#334155] dark:text-[#E2E8F0] transition-colors hover:bg-[#F1F5F9] dark:hover:bg-[#334155] whitespace-nowrap shrink-0"
          >
            {cancelLabel}
          </button>
          <button
            type="button"
            onClick={onConfirm}
            disabled={isBusy}
            className={`rounded-md px-4 py-2 text-sm font-medium text-white transition-colors whitespace-nowrap shrink-0 disabled:opacity-60 ${
              variant === 'danger'
                ? 'bg-[#DC2626] hover:bg-[#B91C1C]'
                : 'bg-[#185ABD] hover:bg-[#144A9C]'
            }`}
          >
            {isBusy ? 'Выполняется...' : confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
}
