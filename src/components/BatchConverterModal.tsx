import { useEffect, useRef, useState } from 'react';
import { ArrowRightLeft, Download, FileArchive, Trash2, Upload, X } from 'lucide-react';
import {
  runBatchConversionZip,
  type BatchConvertedItem,
  type BatchTargetFormat,
} from '../utils/batchConverter';

interface BatchConverterModalProps {
  open: boolean;
  onClose: () => void;
  onNotify: (msg: string) => void;
}

const TARGET_FORMATS: Array<{ value: BatchTargetFormat; label: string }> = [
  { value: 'docx', label: 'Word (.docx)' },
  { value: 'xlsx', label: 'Excel (.xlsx)' },
  { value: 'pdf', label: 'PDF (.pdf)' },
  { value: 'md', label: 'Markdown (.md)' },
  { value: 'html', label: 'HTML (.html)' },
  { value: 'csv', label: 'CSV (.csv)' },
  { value: 'json', label: 'JSON (.json)' },
  { value: 'yaml', label: 'YAML (.yaml)' },
  { value: 'xml', label: 'XML (.xml)' },
];

export function BatchConverterModal({ open, onClose, onNotify }: BatchConverterModalProps) {
  const [files, setFiles] = useState<File[]>([]);
  const [target, setTarget] = useState<BatchTargetFormat>('docx');
  const [results, setResults] = useState<BatchConvertedItem[]>([]);
  const [isBusy, setIsBusy] = useState(false);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const handleConvertAll = async () => {
    if (files.length === 0) return;
    setIsBusy(true);
    try {
      const inputs = await Promise.all(
        files.map(async (f) => ({ name: f.name, buffer: await f.arrayBuffer() }))
      );
      const { converted, zipBlob } = await runBatchConversionZip(inputs, target);
      setResults(converted);

      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `OmniOffice_Converted_${target}_${converted.length}files.zip`;
      a.click();
      URL.revokeObjectURL(url);
      onNotify(`Пакетная конвертация завершена: ${converted.length} файл(ов) → .${target} (архив .zip скачан).`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка пакетной конвертации.');
    } finally {
      setIsBusy(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Пакетный конвертер форматов OmniOffice"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/50 p-0 sm:p-4"
    >
      <div className="flex max-h-[88vh] w-full max-w-3xl flex-col rounded-t-2xl sm:rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-xl">
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] px-5 py-3.5">
          <div className="flex items-center gap-2">
            <ArrowRightLeft className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <div>
              <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
                Массовый конвертер форматов (100% локально)
              </h2>
              <p className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
                Пакетное преобразование .docx / .xlsx / .pdf / .md / .html / .csv / .yaml / .xml / .json
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть конвертер"
            className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
          <input
            ref={inputRef}
            type="file"
            multiple
            accept=".docx,.xlsx,.xls,.ods,.pdf,.md,.html,.htm,.txt,.csv,.tsv,.yaml,.yml,.xml,.json"
            className="hidden"
            onChange={(e) => {
              const list = Array.from(e.target.files || []);
              if (list.length > 0) {
                setFiles((prev) => [...prev, ...list]);
                setResults([]);
              }
              e.target.value = '';
            }}
          />

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3.5 py-2 font-semibold text-white hover:bg-[#144A9C]"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Выбрать файлы ({files.length})</span>
            </button>

            <label className="inline-flex items-center gap-2 text-[#334155] dark:text-[#E2E8F0]">
              <span className="font-semibold">Целевой формат:</span>
              <select
                value={target}
                onChange={(e) => setTarget(e.target.value as BatchTargetFormat)}
                aria-label="Целевой формат конвертации"
                className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-2 text-xs text-[#1E2430] dark:text-[#F1F5F9]"
              >
                {TARGET_FORMATS.map((f) => (
                  <option key={f.value} value={f.value}>
                    {f.label}
                  </option>
                ))}
              </select>
            </label>

            {files.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setFiles([]);
                  setResults([]);
                }}
                className="inline-flex items-center gap-1 rounded border border-[#FECACA] bg-[#FEF2F2] dark:bg-[#450A0A] px-2.5 py-2 text-[11px] font-medium text-[#B91C1C] dark:text-[#FCA5A5]"
              >
                <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Очистить</span>
              </button>
            )}
          </div>

          {files.length === 0 ? (
            <div className="rounded border border-dashed border-[#CBD5E1] dark:border-[#475569] p-8 text-center text-[#525C6E] dark:text-[#94A3B8]">
              Выберите один или несколько файлов (.docx, .xlsx, .pdf, .md, .csv, .yaml, .xml, .json), выберите целевой формат и скачайте готовый ZIP-пакет.
            </div>
          ) : (
            <div className="space-y-1.5">
              {files.map((f, idx) => (
                <div
                  key={`${f.name}-${idx}`}
                  className="flex items-center justify-between rounded border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-3 py-2"
                >
                  <span className="font-medium text-[#1E2430] dark:text-[#F1F5F9] truncate">{f.name}</span>
                  <span className="font-mono text-[11px] text-[#64748B] dark:text-[#94A3B8] ml-3 shrink-0">
                    {(f.size / 1024).toFixed(1)} КБ
                  </span>
                </div>
              ))}
            </div>
          )}

          {results.length > 0 && (
            <div className="rounded border border-[#BBF7D0] dark:border-[#15803D] bg-[#F0FDF4] dark:bg-[#052E16]/40 p-3 space-y-1.5 text-[11px] text-[#166534] dark:text-[#BBF7D0]">
              <div className="flex items-center gap-1.5 font-semibold">
                <FileArchive className="h-4 w-4" aria-hidden="true" />
                <span>Сконвертировано и упаковано в ZIP ({results.length}):</span>
              </div>
              <div className="flex flex-wrap gap-1.5">
                {results.map((r) => (
                  <span key={r.outputName} className="rounded bg-white/70 dark:bg-[#0F172A]/60 px-2 py-0.5 font-mono">
                    {r.outputName} ({(r.sizeBytes / 1024).toFixed(1)} КБ)
                  </span>
                ))}
              </div>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#E2E5EC] dark:border-[#334155] px-5 py-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded border border-[#CBD5E1] dark:border-[#475569] px-3 py-1.5 text-xs font-medium text-[#334155] dark:text-[#E2E8F0]"
          >
            Закрыть
          </button>
          <button
            type="button"
            disabled={files.length === 0 || isBusy}
            onClick={() => void handleConvertAll()}
            className="inline-flex items-center gap-1.5 rounded bg-[#107C41] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#0C6434] disabled:opacity-50"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{isBusy ? 'Конвертация...' : 'Конвертировать и скачать .zip'}</span>
          </button>
        </div>
      </div>
    </div>
  );
}
