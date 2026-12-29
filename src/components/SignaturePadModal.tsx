import { useEffect, useRef, useState } from 'react';
import SignaturePad from 'signature_pad';
import { Check, Eraser, PenTool, RotateCcw, X } from 'lucide-react';

interface SignaturePadModalProps {
  open: boolean;
  onClose: () => void;
  onInsertSignature: (pngDataUrl: string, signerCaption?: string) => void;
}

const PEN_COLORS = [
  { id: 'blue', label: 'Синяя ручка', hex: '#185ABD' },
  { id: 'black', label: 'Чёрная', hex: '#0F172A' },
  { id: 'red', label: 'Красная', hex: '#B91C1C' },
];

export function SignaturePadModal({
  open,
  onClose,
  onInsertSignature,
}: SignaturePadModalProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const padRef = useRef<SignaturePad | null>(null);
  const [penColor, setPenColor] = useState('#185ABD');
  const [signerName, setSignerName] = useState('');
  const [isEmpty, setIsEmpty] = useState(true);

  useEffect(() => {
    if (!open) return;
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ratio = Math.max(window.devicePixelRatio || 1, 1);
    const width = 520;
    const height = 190;
    canvas.width = width * ratio;
    canvas.height = height * ratio;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.scale(ratio, ratio);
    }

    const pad = new SignaturePad(canvas, {
      penColor,
      minWidth: 1.2,
      maxWidth: 3.0,
      backgroundColor: 'rgba(255, 255, 255, 0)',
    });
    pad.addEventListener('endStroke', () => {
      setIsEmpty(pad.isEmpty());
    });
    padRef.current = pad;
    setIsEmpty(true);

    return () => {
      pad.off();
      padRef.current = null;
    };
  }, [open]);

  useEffect(() => {
    if (padRef.current) {
      padRef.current.penColor = penColor;
    }
  }, [penColor]);

  if (!open) return null;

  const handleClear = () => {
    padRef.current?.clear();
    setIsEmpty(true);
  };

  const handleUndoStroke = () => {
    const pad = padRef.current;
    if (!pad) return;
    const data = pad.toData();
    if (data.length > 0) {
      data.pop();
      pad.fromData(data);
      setIsEmpty(pad.isEmpty());
    }
  };

  const handleConfirm = () => {
    const pad = padRef.current;
    if (!pad || pad.isEmpty()) return;
    const pngDataUrl = pad.toDataURL('image/png');
    onInsertSignature(pngDataUrl, signerName.trim() || undefined);
    onClose();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Рукописная подпись для документа"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
      onClick={onClose}
    >
      <div
        className="w-full max-w-xl rounded-lg border border-[#CBD5E1] bg-white shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#F8FAFC] px-4 py-3">
          <div className="flex items-center gap-2">
            <PenTool className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="text-sm font-bold text-[#1E2430]">
              Рукописная подпись (Signature Pad · Bézier)
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть окно подписи"
            className="rounded p-1 text-[#64748B] hover:bg-[#E2E8F0]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="flex items-center gap-1.5">
              <span className="font-medium text-[#475569]">Чернила:</span>
              {PEN_COLORS.map((c) => (
                <button
                  key={c.id}
                  type="button"
                  onClick={() => setPenColor(c.hex)}
                  className={`inline-flex items-center gap-1.5 rounded border px-2 py-1 text-[11px] font-medium ${
                    penColor === c.hex
                      ? 'border-[#185ABD] bg-[#EFF6FF] text-[#185ABD]'
                      : 'border-[#CBD5E1] bg-white text-[#334155]'
                  }`}
                >
                  <span
                    className="h-2.5 w-2.5 rounded-full"
                    style={{ backgroundColor: c.hex }}
                  />
                  <span>{c.label}</span>
                </button>
              ))}
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={handleUndoStroke}
                className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] text-[#334155] hover:bg-[#F8FAFC]"
              >
                <RotateCcw className="h-3 w-3" />
                <span>Назад</span>
              </button>
              <button
                type="button"
                onClick={handleClear}
                className="inline-flex items-center gap-1 rounded border border-[#FECACA] bg-[#FEF2F2] px-2 py-1 text-[11px] text-[#B91C1C] hover:bg-[#FEE2E2]"
              >
                <Eraser className="h-3 w-3" />
                <span>Очистить</span>
              </button>
            </div>
          </div>

          <div className="relative rounded-md border-2 border-dashed border-[#CBD5E1] bg-[#FAFAFC] overflow-hidden">
            <canvas
              ref={canvasRef}
              style={{ width: '100%', height: '190px', touchAction: 'none' }}
              className="block cursor-crosshair"
            />
            {isEmpty && (
              <div className="pointer-events-none absolute inset-0 flex items-center justify-center text-xs text-[#94A3B8]">
                Распишитесь мышкой, стилусом или пальцем здесь
              </div>
            )}
            <div className="pointer-events-none absolute bottom-4 left-6 right-6 border-b border-[#CBD5E1]" />
          </div>

          <label className="block space-y-1 text-xs">
            <span className="font-medium text-[#475569]">Расшифровка подписи (опционально):</span>
            <input
              type="text"
              value={signerName}
              onChange={(e) => setSignerName(e.target.value)}
              placeholder="Напр.: Генеральный директор И.И. Иванов"
              className="w-full rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
            />
          </label>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-4 py-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#334155] hover:bg-[#F1F5F9]"
          >
            Отмена
          </button>
          <button
            type="button"
            disabled={isEmpty}
            onClick={handleConfirm}
            className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C] disabled:opacity-45"
          >
            <Check className="h-3.5 w-3.5" />
            <span>Вставить подпись в документ</span>
          </button>
        </div>
      </div>
    </div>
  );
}
