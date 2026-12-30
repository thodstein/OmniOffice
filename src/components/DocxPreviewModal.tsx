import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import {
  FileText,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
  Printer,
  ArrowRightCircle,
  Loader2,
  AlertTriangle,
} from 'lucide-react';
import { buildRichDocxBlob } from '../utils/richDocxCodec';

interface DocxPreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
  currentWordTitle: string;
  currentWordHtml: string;
  onImportDocxFile?: (file: File) => void;
}

export function DocxPreviewModal({
  isOpen,
  onClose,
  currentWordTitle,
  currentWordHtml,
  onImportDocxFile,
}: DocxPreviewModalProps) {
  const hostRef = useRef<HTMLDivElement | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [sourceLabel, setSourceLabel] = useState<string>(currentWordTitle || 'Документ.docx');
  const [uploadedFile, setUploadedFile] = useState<File | null>(null);
  const [zoom, setZoom] = useState<number>(100);
  const [loading, setLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isOpen, onClose]);

  useEffect(() => {
    if (!isOpen) return;
    let cancelled = false;

    const renderPreview = async () => {
      setLoading(true);
      setError(null);
      try {
        let buffer: ArrayBuffer;
        if (uploadedFile) {
          buffer = await uploadedFile.arrayBuffer();
          setSourceLabel(uploadedFile.name);
        } else {
          const blob = await buildRichDocxBlob(
            currentWordTitle || 'Документ_OmniOffice',
            currentWordHtml
          );
          buffer = await blob.arrayBuffer();
          const cleanTitle = (currentWordTitle || 'Документ_OmniOffice').replace(/\.docx$/i, '');
          setSourceLabel(`${cleanTitle}.docx (текущий)`);
        }

        if (cancelled || !hostRef.current) return;
        hostRef.current.innerHTML = '';
        await renderAsync(buffer, hostRef.current, undefined, {
          className: 'docx-preview-sheet',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          breakPages: true,
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
          useBase64URL: true,
        });
      } catch (err) {
        if (!cancelled) {
          setError(
            err instanceof Error
              ? `Не удалось отрендерить .docx: ${err.message}`
              : 'Ошибка рендеринга .docx через docx-preview.'
          );
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    };

    void renderPreview();
    return () => {
      cancelled = true;
    };
  }, [isOpen, uploadedFile, currentWordTitle, currentWordHtml]);

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 backdrop-blur-[2px] p-3 sm:p-6"
      role="dialog"
      aria-modal="true"
      aria-label="Точный предпросмотр DOCX"
      onClick={onClose}
    >
      <div
        className="flex h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-xl border border-[#D8DDE6] bg-white shadow-2xl dark:border-[#334155] dark:bg-[#0F172A]"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] bg-[#F8FAFC] px-4 py-3 dark:border-[#1E293B] dark:bg-[#1E293B]">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#185ABD] text-white">
              <FileText className="h-4 w-4" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-[#0F172A] dark:text-[#F8FAFC] truncate">
                Точный предпросмотр Microsoft Word (docx-preview)
              </h2>
              <p className="text-[11px] text-[#64748B] dark:text-[#94A3B8] truncate">
                {sourceLabel}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 flex-wrap">
            <input
              ref={fileInputRef}
              type="file"
              accept=".docx"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) setUploadedFile(file);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Открыть .docx с диска</span>
            </button>

            {uploadedFile && (
              <>
                <button
                  type="button"
                  onClick={() => setUploadedFile(null)}
                  className="rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#475569] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#CBD5E1]"
                >
                  Текущий документ
                </button>
                {onImportDocxFile && (
                  <button
                    type="button"
                    onClick={() => {
                      onImportDocxFile(uploadedFile);
                      onClose();
                    }}
                    className="inline-flex items-center gap-1 rounded-md bg-[#185ABD] px-2.5 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C]"
                  >
                    <ArrowRightCircle className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Редактировать в Word</span>
                  </button>
                )}
              </>
            )}

            <div className="flex items-center rounded-md border border-[#CBD5E1] bg-white dark:border-[#334155] dark:bg-[#0F172A]">
              <button
                type="button"
                onClick={() => setZoom((z) => Math.max(60, z - 15))}
                aria-label="Уменьшить масштаб"
                className="p-1.5 text-[#475569] hover:bg-[#F1F5F9] dark:text-[#CBD5E1] dark:hover:bg-[#334155]"
              >
                <ZoomOut className="h-3.5 w-3.5" />
              </button>
              <span className="px-2 text-[11px] font-mono tabular-nums text-[#1E2430] dark:text-[#E2E8F0]">
                {zoom}%
              </span>
              <button
                type="button"
                onClick={() => setZoom((z) => Math.min(160, z + 15))}
                aria-label="Увеличить масштаб"
                className="p-1.5 text-[#475569] hover:bg-[#F1F5F9] dark:text-[#CBD5E1] dark:hover:bg-[#334155]"
              >
                <ZoomIn className="h-3.5 w-3.5" />
              </button>
            </div>

            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
              title="Печать"
            >
              <Printer className="h-3.5 w-3.5" aria-hidden="true" />
            </button>

            <button
              type="button"
              onClick={onClose}
              aria-label="Закрыть предпросмотр DOCX"
              className="rounded-md p-1.5 text-[#64748B] hover:bg-[#E2E8F0] dark:text-[#94A3B8] dark:hover:bg-[#334155]"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Viewport */}
        <div className="relative flex-1 overflow-auto bg-[#E8ECF2] p-4 sm:p-6 dark:bg-[#0B1120]">
          {loading && (
            <div className="flex items-center justify-center gap-2 py-12 text-xs font-medium text-[#475569] dark:text-[#94A3B8]">
              <Loader2 className="h-4 w-4 animate-spin text-[#185ABD]" />
              <span>Построение точного макета страниц Word (.docx)…</span>
            </div>
          )}

          {error && (
            <div className="mx-auto max-w-lg rounded-lg border border-[#FECACA] bg-[#FEF2F2] p-4 text-xs text-[#991B1B] dark:border-[#7F1D1D] dark:bg-[#450A0A]/40 dark:text-[#FCA5A5]">
              <div className="flex items-center gap-2 font-semibold mb-1">
                <AlertTriangle className="h-4 w-4 shrink-0" />
                <span>Ошибка предпросмотра</span>
              </div>
              <p>{error}</p>
            </div>
          )}

          <div
            className="mx-auto origin-top transition-transform"
            style={{
              transform: `scale(${zoom / 100})`,
              width: zoom > 100 ? `${(100 / zoom) * 100}%` : '100%',
            }}
          >
            <div ref={hostRef} className="text-[#1E2430]" />
          </div>
        </div>
      </div>
    </div>
  );
}
