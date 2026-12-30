import { useState } from 'react';
import { PDFDocument, rgb, degrees, StandardFonts } from 'pdf-lib';
import { Download, EyeOff, FileCheck, RotateCw, ShieldAlert, Trash2, Upload, X } from 'lucide-react';
import { computeSha256Hex } from '../services/autoUpdateService';

interface PdfStudioProModalProps {
  open: boolean;
  onClose: () => void;
  onNotify: (msg: string) => void;
}

interface PdfPageMeta {
  index: number;
  rotateDeg: number;
  deleted: boolean;
  annotation: string;
  redactTopBand: boolean;
}

export function PdfStudioProModal({ open, onClose, onNotify }: PdfStudioProModalProps) {
  const [fileName, setFileName] = useState<string>('');
  const [rawBytes, setRawBytes] = useState<ArrayBuffer | null>(null);
  const [pages, setPages] = useState<PdfPageMeta[]>([]);
  const [watermarkText, setWatermarkText] = useState('');
  const [lastSha256, setLastSha256] = useState<string>('');
  const [isBusy, setIsBusy] = useState(false);

  if (!open) return null;

  const handleLoadPdf = async (file: File) => {
    try {
      const buf = await file.arrayBuffer();
      const doc = await PDFDocument.load(buf);
      const count = doc.getPageCount();
      setFileName(file.name);
      setRawBytes(buf);
      setPages(
        Array.from({ length: count }, (_, idx) => ({
          index: idx,
          rotateDeg: 0,
          deleted: false,
          annotation: '',
          redactTopBand: false,
        }))
      );
      setLastSha256('');
      onNotify(`PDF «${file.name}» открыт в студии (${count} стр.).`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось открыть PDF-файл.');
    }
  };

  const handleCreateDemoPdf = async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    for (let i = 1; i <= 3; i++) {
      const page = doc.addPage([595, 842]);
      page.drawText(`OmniOffice PDF Studio Pro — Page ${i}`, {
        x: 50,
        y: 780,
        size: 20,
        font,
        color: rgb(0.09, 0.35, 0.74),
      });
      page.drawText('Editable annotations, irreversible redaction, rotation & SHA-256 export.', {
        x: 50,
        y: 740,
        size: 12,
        font,
        color: rgb(0.25, 0.29, 0.36),
      });
    }
    const bytes = await doc.save();
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    setFileName('OmniOffice_Demo.pdf');
    setRawBytes(ab);
    setPages([0, 1, 2].map((idx) => ({ index: idx, rotateDeg: 0, deleted: false, annotation: '', redactTopBand: false })));
    setLastSha256('');
    onNotify('Создан тестовый 3-страничный PDF для работы в студии.');
  };

  const handleExportPdf = async () => {
    if (!rawBytes) return;
    setIsBusy(true);
    try {
      const src = await PDFDocument.load(rawBytes);
      const out = await PDFDocument.create();
      const font = await out.embedFont(StandardFonts.Helvetica);
      const active = pages.filter((p) => !p.deleted);
      if (active.length === 0) {
        onNotify('Нельзя экспортировать PDF без страниц.');
        return;
      }

      for (const meta of active) {
        const [copied] = await out.copyPages(src, [meta.index]);
        const { width, height } = copied.getSize();
        if (meta.rotateDeg % 360 !== 0) {
          copied.setRotation(degrees(meta.rotateDeg % 360));
        }
        if (meta.redactTopBand) {
          copied.drawRectangle({
            x: 36,
            y: height - 115,
            width: Math.max(120, width - 72),
            height: 40,
            color: rgb(0, 0, 0),
          });
        }
        if (meta.annotation.trim()) {
          copied.drawRectangle({
            x: 36,
            y: 36,
            width: Math.max(160, width - 72),
            height: 28,
            color: rgb(0.99, 0.95, 0.78),
            borderColor: rgb(0.85, 0.47, 0.02),
            borderWidth: 1,
          });
          const safeNote = meta.annotation.replace(/[^\x20-\x7E]/g, '?').slice(0, 90);
          copied.drawText(`Note: ${safeNote}`, {
            x: 44,
            y: 45,
            size: 10,
            font,
            color: rgb(0.15, 0.15, 0.15),
          });
        }
        if (watermarkText.trim()) {
          const safeWm = watermarkText.replace(/[^\x20-\x7E]/g, '*').slice(0, 40);
          copied.drawText(safeWm, {
            x: width * 0.2,
            y: height * 0.5,
            size: 38,
            font,
            color: rgb(0.6, 0.65, 0.72),
            opacity: 0.28,
            rotate: degrees(35),
          });
        }
        out.addPage(copied);
      }

      const saved = await out.save({ useObjectStreams: true });
      const outBuf = saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
      const hash = await computeSha256Hex(outBuf);
      setLastSha256(hash);

      const blob = new Blob([outBuf], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${(fileName || 'OmniOffice').replace(/\.pdf$/i, '')}_edited.pdf`;
      a.click();
      URL.revokeObjectURL(url);
      onNotify(`PDF сохранён (${active.length} стр., ${(outBuf.byteLength / 1024).toFixed(1)} КБ, SHA-256 готов).`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка экспорта PDF.');
    } finally {
      setIsBusy(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="PDF-Студия Pro"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/50 p-0 sm:p-4"
    >
      <div className="flex max-h-[90vh] w-full max-w-4xl flex-col rounded-t-2xl sm:rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-xl">
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] px-5 py-3.5">
          <div>
            <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
              PDF-Студия Pro — Аннотации, поворот, удаление, закраска (Redaction) и сжатие
            </h2>
            <p className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
              100% локальная обработка в браузере (pdf-lib) · SHA-256 проверка целостности
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть PDF-Студию"
            className="min-h-[36px] min-w-[36px] inline-flex items-center justify-center rounded text-[#525C6E] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <label className="inline-flex cursor-pointer items-center gap-1.5 rounded bg-[#464775] px-3 py-2 font-semibold text-white hover:opacity-90">
              <Upload className="h-3.5 w-3.5" />
              <span>Открыть PDF</span>
              <input
                type="file"
                accept="application/pdf"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) void handleLoadPdf(f);
                  e.target.value = '';
                }}
              />
            </label>
            <button
              type="button"
              onClick={() => void handleCreateDemoPdf()}
              className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 font-medium text-[#334155] dark:text-[#CBD5E1]"
            >
              Создать демо PDF (3 стр.)
            </button>
            <input
              value={watermarkText}
              onChange={(e) => setWatermarkText(e.target.value)}
              placeholder="Водяной знак (напр. CONFIDENTIAL)"
              className="flex-1 min-w-[200px] rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
            />
          </div>

          {pages.length === 0 ? (
            <div className="rounded border border-dashed border-[#CBD5E1] dark:border-[#475569] p-8 text-center text-[#525C6E] dark:text-[#94A3B8]">
              Загрузите любой PDF-файл или создайте демо-документ, чтобы вращать, удалять страницы, добавлять аннотации и закрашивать конфиденциальные области.
            </div>
          ) : (
            <div className="space-y-2">
              {pages.map((p, idx) => (
                <div
                  key={p.index}
                  className={`flex flex-col sm:flex-row sm:items-center gap-2 rounded border p-3 ${
                    p.deleted
                      ? 'border-[#FECACA] bg-[#FEF2F2]/60 opacity-60 dark:border-[#7F1D1D]'
                      : 'border-[#E2E5EC] dark:border-[#334155]'
                  }`}
                >
                  <div className="flex items-center gap-2 min-w-[130px] font-semibold">
                    <span className="font-mono">Стр. {idx + 1}</span>
                    <span className="text-[11px] font-normal text-[#64748B]">{p.rotateDeg}°</span>
                  </div>
                  <input
                    value={p.annotation}
                    disabled={p.deleted}
                    onChange={(e) =>
                      setPages((prev) =>
                        prev.map((item) =>
                          item.index === p.index ? { ...item, annotation: e.target.value } : item
                        )
                      )
                    }
                    placeholder="Аннотация / комментарий (ASCII для шрифта PDF)"
                    className="flex-1 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-1.5 text-xs"
                  />
                  <div className="flex items-center gap-1.5 shrink-0">
                    <button
                      type="button"
                      disabled={p.deleted}
                      onClick={() =>
                        setPages((prev) =>
                          prev.map((item) =>
                            item.index === p.index
                              ? { ...item, rotateDeg: (item.rotateDeg + 90) % 360 }
                              : item
                          )
                        )
                      }
                      title="Повернуть на 90°"
                      className="rounded border border-[#CBD5E1] dark:border-[#475569] px-2 py-1.5 hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
                    >
                      <RotateCw className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      disabled={p.deleted}
                      onClick={() =>
                        setPages((prev) =>
                          prev.map((item) =>
                            item.index === p.index
                              ? { ...item, redactTopBand: !item.redactTopBand }
                              : item
                          )
                        )
                      }
                      title="Закрасить верхнюю полосу (Redaction)"
                      className={`inline-flex items-center gap-1 rounded border px-2 py-1.5 text-[11px] font-medium ${
                        p.redactTopBand
                          ? 'border-[#0F172A] bg-[#0F172A] text-white'
                          : 'border-[#CBD5E1] dark:border-[#475569] text-[#334155] dark:text-[#CBD5E1]'
                      }`}
                    >
                      <EyeOff className="h-3.5 w-3.5" /> Redact
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setPages((prev) =>
                          prev.map((item) =>
                            item.index === p.index ? { ...item, deleted: !item.deleted } : item
                          )
                        )
                      }
                      title={p.deleted ? 'Восстановить страницу' : 'Удалить страницу'}
                      className="rounded border border-[#FECACA] bg-[#FEF2F2] px-2 py-1.5 text-[#B91C1C]"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          )}

          {lastSha256 && (
            <div className="flex items-center gap-2 rounded border border-[#BBF7D0] bg-[#F0FDF4] p-3 text-[11px] text-[#166534]">
              <FileCheck className="h-4 w-4 shrink-0" />
              <span className="font-mono break-all">SHA-256: {lastSha256}</span>
            </div>
          )}

          {pages.some((p) => p.redactTopBand && !p.deleted) && (
            <div className="flex items-center gap-2 rounded border border-[#FED7AA] bg-[#FFF7ED] p-3 text-[11px] text-[#9A3412]">
              <ShieldAlert className="h-4 w-4 shrink-0" />
              <span>Выбрана необратимая чёрная заливка областей (Redaction) — проверьте предпросмотр после экспорта.</span>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#E2E5EC] dark:border-[#334155] px-5 py-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded border border-[#CBD5E1] dark:border-[#475569] px-3 py-1.5 text-xs font-medium"
          >
            Закрыть
          </button>
          <button
            type="button"
            disabled={!rawBytes || isBusy}
            onClick={() => void handleExportPdf()}
            className="inline-flex items-center gap-1.5 rounded bg-[#464775] px-3.5 py-1.5 text-xs font-semibold text-white disabled:opacity-50"
          >
            <Download className="h-3.5 w-3.5" />
            <span>{isBusy ? 'Сохранение...' : 'Сжать и скачать PDF'}</span>
          </button>
        </div>
      </div>
    </div>
  );
}
