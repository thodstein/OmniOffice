import { useEffect, useRef, useState } from 'react';
import {
  ArrowRightLeft,
  CloudUpload,
  Cpu,
  Download,
  FileArchive,
  FileCheck2,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  HardDrive,
  Laptop,
  Layers,
  Presentation,
  RefreshCw,
  ScanText,
  ShieldCheck,
  Smartphone,
  Terminal,
  Trash2,
} from 'lucide-react';
import {
  deleteNativeDocument,
  getNativeRuntimeInfo,
  listNativeWorkspaceFiles,
  openNativeDocument,
  verifyNativeWorkspaceIntegrity,
  type NativeFileIntegrityEntry,
  type NativeRuntimeInfo,
  type NativeWorkspaceFile,
} from '../services/nativeBridge';
import type { DriveFileItem } from '../types/office';
import { mergePdfBuffers } from '../utils/pdfDonorEngine';
import { extractPdfTextToWordHtml } from '../utils/pdfReaderDonor';
import { buildRichDocxBlob } from '../utils/richDocxCodec';
import { recognizeImageOfflineOcr } from '../utils/offlineOcrDonor';
import { sanitizeOfficeHtml } from '../utils/structuredDataDonor';
import { AutoUpdateCard } from './AutoUpdateCard';
import { BatchConverterModal } from './BatchConverterModal';
import { PdfStudioProModal } from './PdfStudioProModal';
import { VaultAndLanSyncCard } from './VaultAndLanSyncCard';

interface NativeFilesHubViewProps {
  onOpenNativeBytes: (fileName: string, bytes: Uint8Array) => void;
  onDownloadWorkspaceZip: () => void;
  onSaveToGoogleDrive: () => void;
  hasDriveToken: boolean;
  onSignInDrive: () => void;
  isSigningIn: boolean;
  driveFiles: DriveFileItem[];
  isLoadingDrive: boolean;
  onRefreshDrive: () => void;
  onOpenDriveFileInOffice: (file: DriveFileItem) => void;
  onDeleteDriveFile: (file: DriveFileItem) => void;
  onBackToOffice: () => void;
  onNotify: (msg: string) => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} Б`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} КБ`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} МБ`;
}

export function NativeFilesHubView({
  onOpenNativeBytes,
  onDownloadWorkspaceZip,
  onSaveToGoogleDrive,
  hasDriveToken,
  onSignInDrive,
  isSigningIn,
  driveFiles,
  isLoadingDrive,
  onRefreshDrive,
  onOpenDriveFileInOffice,
  onDeleteDriveFile,
  onBackToOffice,
  onNotify,
}: NativeFilesHubViewProps) {
  const [runtime, setRuntime] = useState<NativeRuntimeInfo | null>(null);
  const [nativeFiles, setNativeFiles] = useState<NativeWorkspaceFile[]>([]);
  const [isLoadingNative, setIsLoadingNative] = useState(false);
  const [integrityReport, setIntegrityReport] = useState<NativeFileIntegrityEntry[] | null>(null);
  const [isAuditing, setIsAuditing] = useState(false);
  const [pdfFiles, setPdfFiles] = useState<File[]>([]);
  const [pdfWatermark, setPdfWatermark] = useState('OMNIOFFICE');
  const [pdfAddNumbers, setPdfAddNumbers] = useState(true);
  const [isMergingPdf, setIsMergingPdf] = useState(false);
  const [isConvertingPdfToWord, setIsConvertingPdfToWord] = useState(false);
  const [isRunningHubOcr, setIsRunningHubOcr] = useState(false);
  const [hubOcrProgress, setHubOcrProgress] = useState(0);
  const [showPdfProModal, setShowPdfProModal] = useState(false);
  const [showBatchConverter, setShowBatchConverter] = useState(false);
  const pdfInputRef = useRef<HTMLInputElement | null>(null);
  const pdfToWordInputRef = useRef<HTMLInputElement | null>(null);
  const ocrToWordInputRef = useRef<HTMLInputElement | null>(null);

  const handleConvertPdfToWord = async (file: File) => {
    setIsConvertingPdfToWord(true);
    try {
      const buf = await file.arrayBuffer();
      const extracted = await extractPdfTextToWordHtml(buf, file.name);
      const docxBlob = await buildRichDocxBlob(
        file.name.replace(/\.pdf$/i, ''),
        extracted.richHtml
      );
      const bytes = new Uint8Array(await docxBlob.arrayBuffer());
      const outName = file.name.replace(/\.pdf$/i, '.docx');
      onOpenNativeBytes(outName, bytes);
      onBackToOffice();
      onNotify(
        `PDF «${file.name}» (${extracted.pageCount} стр.) распознан через Mozilla PDF.js и открыт в OmniWord.`
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось извлечь текст из PDF.');
    } finally {
      setIsConvertingPdfToWord(false);
    }
  };

  const handleOfflineOcrToWord = async (file: File) => {
    setIsRunningHubOcr(true);
    setHubOcrProgress(5);
    try {
      const res = await recognizeImageOfflineOcr(file, 'rus+eng', (pct) => setHubOcrProgress(pct));
      const cleanHtml = sanitizeOfficeHtml(res.richHtml);
      const docxBlob = await buildRichDocxBlob(
        file.name.replace(/\.[^.]+$/, '') || 'OCR_Скан',
        cleanHtml
      );
      const bytes = new Uint8Array(await docxBlob.arrayBuffer());
      const outName = `${file.name.replace(/\.[^.]+$/, '') || 'OCR_Скан'}.docx`;
      const wordsCount = res.text ? res.text.split(/\s+/).filter(Boolean).length : 0;
      onOpenNativeBytes(outName, bytes);
      onBackToOffice();
      onNotify(
        `Офлайн OCR (Tesseract.js): распознан скан «${file.name}» (${wordsCount} сл., точность ${res.confidence}%) и открыт в OmniWord.`
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка офлайн-распознавания OCR.');
    } finally {
      setIsRunningHubOcr(false);
      setHubOcrProgress(0);
    }
  };

  const handleMergePdfStudio = async () => {
    if (pdfFiles.length === 0) {
      onNotify('Выберите хотя бы один PDF-файл для склейки или штампа.');
      return;
    }
    setIsMergingPdf(true);
    try {
      const buffers = await Promise.all(pdfFiles.map((f) => f.arrayBuffer()));
      const result = await mergePdfBuffers(buffers, {
        watermark: pdfWatermark.trim() || undefined,
        addPageNumbers: pdfAddNumbers,
      });
      const url = URL.createObjectURL(result.blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `OmniOffice_Merged_${pdfFiles.length}files.pdf`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      onNotify(
        `PDF-Студия: собран бинарный документ (${result.pageCount} стр.) из ${pdfFiles.length} файл(ов).`
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка обработки PDF в pdf-lib.');
    } finally {
      setIsMergingPdf(false);
    }
  };

  const handleAuditIntegrity = async () => {
    setIsAuditing(true);
    try {
      const report = await verifyNativeWorkspaceIntegrity();
      setIntegrityReport(report);
      onNotify(
        report.length > 0
          ? `Проверка целостности завершена: проверено объектов — ${report.length} (FNV-1a 64-bit).`
          : 'Нет сохранённых документов для проверки целостности.'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка проверки целостности.');
    } finally {
      setIsAuditing(false);
    }
  };

  const refreshNativeFiles = async () => {
    setIsLoadingNative(true);
    try {
      const info = await getNativeRuntimeInfo();
      setRuntime(info);
      if (info.isNativeTauri) {
        const list = await listNativeWorkspaceFiles();
        setNativeFiles(list);
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось прочитать папку документов.');
    } finally {
      setIsLoadingNative(false);
    }
  };

  useEffect(() => {
    void refreshNativeFiles();
  }, []);

  const handleOpenNative = async (file: NativeWorkspaceFile) => {
    try {
      const bytes = await openNativeDocument(file.name);
      onOpenNativeBytes(file.name, bytes);
      onBackToOffice();
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка открытия файла.');
    }
  };

  const handleDeleteNative = async (file: NativeWorkspaceFile) => {
    try {
      await deleteNativeDocument(file.name);
      await refreshNativeFiles();
      onNotify(`Файл «${file.name}» удалён с диска.`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка удаления файла.');
    }
  };

  return (
    <div className="omni-dark-surface mx-auto max-w-6xl px-4 py-6 sm:px-6 space-y-8 pb-24 md:pb-8">
      {/* Section 1: Native Rust + Tauri v2 Windows & Android Build */}
      <section className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-5">
        <div className="flex flex-col gap-4 sm:flex-row sm:items-start sm:justify-between border-b border-[#E2E5EC] dark:border-[#334155] pb-5">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2 text-xs text-[#525C6E] dark:text-[#94A3B8]">
              <span>Rust + Tauri v2</span>
              <span aria-hidden="true">·</span>
              <span>Windows (.exe / .msi)</span>
              <span aria-hidden="true">·</span>
              <span>Android (.apk)</span>
              <span aria-hidden="true">·</span>
              <span>Без Google Play Services</span>
            </div>
            <h1 className="font-display text-xl font-bold tracking-tight text-[#1E2430] dark:text-[#F1F5F9]">
              Нативное приложение OmniOffice на Rust (минимум ОЗУ)
            </h1>
            <p className="max-w-3xl text-sm leading-relaxed text-[#475569] dark:text-[#CBD5E1]">
              В проект встроен полноценный Rust-бэкенд (<code className="font-mono text-xs">src-tauri/</code>) с
              потоковым OpenXML-парсером (<code className="font-mono text-xs">quick-xml</code> +{' '}
              <code className="font-mono text-xs">zip</code>) и атомарным сохранением файлов на диск.
              Использует системный WebView2 (Windows) и Android WebView без встроенного Chromium —
              потребление памяти около 20–30 МБ ОЗУ вместо 300+ МБ у Electron.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <a
              href="/api/download-source-zip"
              download="OmniOffice_Rust_Win_Android.zip"
              className="inline-flex items-center gap-2 rounded-md bg-[#185ABD] px-4 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap shrink-0"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              <span>Скачать Rust-проект (.zip)</span>
            </a>
            <button
              type="button"
              onClick={onDownloadWorkspaceZip}
              className="inline-flex items-center gap-2 rounded-md border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-4 py-2.5 text-xs font-semibold text-[#1E2430] dark:text-[#F1F5F9] transition-colors hover:bg-[#F8FAFC] dark:hover:bg-[#334155] whitespace-nowrap shrink-0"
            >
              <FileArchive className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
              <span>Документы (.zip)</span>
            </button>
          </div>
        </div>

        {/* Concrete Build Methods Grid */}
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-3">
          <div className="space-y-2 border-t border-[#E2E5EC] dark:border-[#334155] pt-4 lg:border-t-0 lg:pt-0">
            <div className="flex items-center gap-2 text-sm font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
              <Laptop className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
              <span>1. Windows (.exe / .msi)</span>
            </div>
            <p className="text-xs leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">
              Распакуйте <code className="font-mono">OmniOffice_Rust_Win_Android.zip</code> и запустите
              скрипт в PowerShell (нужны Rust и Node.js):
            </p>
            <pre className="overflow-x-auto rounded bg-[#F8FAFC] dark:bg-[#0F172A] border border-[#E2E5EC] dark:border-[#334155] px-3 py-2 font-mono text-[11px] text-[#1E2430] dark:text-[#E2E8F0]">
              .\build-windows.ps1
            </pre>
            <p className="text-[11px] text-[#64748B]">
              Готовый установщик: <code className="font-mono">src-tauri\target\release\bundle\nsis\</code>
            </p>
          </div>

          <div className="space-y-2 border-t border-[#E2E5EC] dark:border-[#334155] pt-4 lg:border-t-0 lg:border-l lg:pl-6 lg:pt-0">
            <div className="flex items-center gap-2 text-sm font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
              <Smartphone className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
              <span>2. Android (.apk без GMS)</span>
            </div>
            <p className="text-xs leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">
              Сборка чистого Android APK для ARM64/ARMv7 с нативным Rust-ядром через Tauri v2 Mobile:
            </p>
            <pre className="overflow-x-auto rounded bg-[#F8FAFC] dark:bg-[#0F172A] border border-[#E2E5EC] dark:border-[#334155] px-3 py-2 font-mono text-[11px] text-[#1E2430] dark:text-[#E2E8F0]">
              ./build-android.sh
            </pre>
            <p className="text-[11px] text-[#64748B]">
              Готовый APK: <code className="font-mono">src-tauri/gen/android/.../apk/</code>
            </p>
          </div>

          <div className="space-y-2 border-t border-[#E2E5EC] dark:border-[#334155] pt-4 lg:border-t-0 lg:border-l lg:pl-6 lg:pt-0">
            <div className="flex items-center gap-2 text-sm font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
              <Terminal className="h-4 w-4 text-[#464775]" aria-hidden="true" />
              <span>3. Автосборка .exe и .apk на GitHub</span>
            </div>
            <p className="text-xs leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">
              Если не хотите ставить Rust и Android SDK на свой ПК: загрузите архив в свой репозиторий
              GitHub. Внутри уже есть workflow:
            </p>
            <pre className="whitespace-pre-wrap break-all rounded bg-[#F8FAFC] dark:bg-[#0F172A] border border-[#E2E5EC] dark:border-[#334155] px-3 py-2 font-mono text-[11px] leading-snug text-[#1E2430] dark:text-[#E2E8F0]">
              .github/workflows/build-windows-android.yml
            </pre>
            <p className="text-[11px] text-[#64748B]">
              GitHub сам скомпилирует оба файла, посчитает <code className="font-mono">SHA256SUMS.txt</code>, создаст{' '}
              <code className="font-mono">latest.json</code> и опубликует релиз во вкладке <strong>Releases</strong> (встроенный <code className="font-mono">GITHUB_TOKEN</code>).
            </p>
          </div>
        </div>

        {/* Real Runtime Inspection */}
        {runtime && (
          <div className="flex flex-wrap items-center gap-x-6 gap-y-2 border-t border-[#E2E5EC] dark:border-[#334155] pt-4 text-xs text-[#525C6E] dark:text-[#94A3B8]">
            <span className="inline-flex items-center gap-1.5 font-medium text-[#1E2430] dark:text-[#F1F5F9]">
              <Cpu className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
              <span>Текущая среда: {runtime.engine}</span>
            </span>
            <span>ОС: {runtime.platform}</span>
            <span>Папка хранения: {runtime.workspaceDir}</span>
          </div>
        )}
      </section>

      {/* Section 1B: GitHub Releases & In-App Auto-Updater */}
      <AutoUpdateCard onNotify={onNotify} />

      {/* Section 1C: Encrypted Vault (AES-256-GCM) & Real CRDT/LAN Sync (Yjs + WebSocket) */}
      <VaultAndLanSyncCard onNotify={onNotify} />

      {/* Section 2: Native Local Disk Files (Rust FS) */}
      <section className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-4">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-2">
            <HardDrive className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="font-display text-base font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
              Локальные документы на диске (Documents/OmniOffice)
            </h2>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void handleAuditIntegrity()}
              disabled={isAuditing}
              className="inline-flex items-center gap-1.5 rounded border border-[#107C41] bg-[#F0FDF4] dark:bg-[#052E16]/40 px-3 py-1.5 text-xs font-semibold text-[#107C41] dark:text-[#34D399] hover:bg-[#DCFCE7] whitespace-nowrap shrink-0"
            >
              <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{isAuditing ? 'Проверка...' : 'Целостность (FNV-1a)'}</span>
            </button>
            <button
              type="button"
              onClick={() => void refreshNativeFiles()}
              disabled={isLoadingNative}
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-1.5 text-xs font-medium text-[#334155] dark:text-[#E2E8F0] hover:bg-[#F8FAFC] dark:hover:bg-[#334155] whitespace-nowrap shrink-0"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${isLoadingNative ? 'animate-spin' : ''}`} aria-hidden="true" />
              <span>Обновить</span>
            </button>
          </div>
        </div>

        {integrityReport && integrityReport.length > 0 && (
          <div className="rounded-md border border-[#BBF7D0] dark:border-[#15803D] bg-[#F0FDF4]/60 dark:bg-[#052E16]/40 p-3 space-y-2">
            <div className="flex items-center justify-between text-xs font-semibold text-[#166534] dark:text-[#BBF7D0]">
              <span>Отчёт целостности документов (потоковый FNV-1a 64-bit)</span>
              <span className="font-mono tabular-nums">{integrityReport.length} объ.</span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left text-[11px]">
                <thead>
                  <tr className="border-b border-[#BBF7D0] dark:border-[#15803D] text-[#166534] dark:text-[#86EFAC]">
                    <th className="py-1 pr-3 font-medium">Документ</th>
                    <th className="py-1 pr-3 font-medium text-right">Размер</th>
                    <th className="py-1 pr-3 font-medium">Контрольная сумма (64-bit)</th>
                    <th className="py-1 text-right font-medium">Структура</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#DCFCE7] dark:divide-[#14532D]">
                  {integrityReport.map((item) => (
                    <tr key={item.name}>
                      <td className="py-1.5 pr-3 font-medium text-[#1E2430] dark:text-[#F1F5F9]">{item.name}</td>
                      <td className="py-1.5 pr-3 text-right font-mono tabular-nums text-[#475569] dark:text-[#CBD5E1]">
                        {formatBytes(item.sizeBytes)}
                      </td>
                      <td className="py-1.5 pr-3 font-mono text-[#166534] dark:text-[#86EFAC]">{item.fnv1a64Hex}</td>
                      <td className="py-1.5 text-right font-medium text-[#15803D] dark:text-[#4ADE80]">
                        {item.validOpenxmlHeader ? 'OK (целостен)' : 'Требует проверки'}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {runtime?.isNativeTauri ? (
          nativeFiles.length > 0 ? (
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs">
                <thead>
                  <tr className="border-b border-[#E2E5EC] dark:border-[#334155] text-[#525C6E] dark:text-[#94A3B8]">
                    <th className="py-2 pr-4 font-medium">Файл</th>
                    <th className="py-2 pr-4 font-medium">Формат</th>
                    <th className="py-2 pr-4 font-medium text-right">Размер</th>
                    <th className="py-2 text-right font-medium">Действия</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EEF1F5] dark:divide-[#334155]">
                  {nativeFiles.map((file) => (
                    <tr key={file.path} className="hover:bg-[#F8FAFC] dark:hover:bg-[#0F172A]/60">
                      <td className="py-2.5 pr-4 font-medium text-[#1E2430] dark:text-[#F1F5F9]">{file.name}</td>
                      <td className="py-2.5 pr-4 font-mono text-[#525C6E] dark:text-[#94A3B8]">.{file.extension}</td>
                      <td className="py-2.5 pr-4 text-right font-mono tabular-nums text-[#525C6E] dark:text-[#94A3B8]">
                        {formatBytes(file.sizeBytes)}
                      </td>
                      <td className="py-2.5 text-right space-x-2">
                        <button
                          type="button"
                          onClick={() => void handleOpenNative(file)}
                          className="rounded bg-[#EFF6FF] dark:bg-[#1E3A8A]/40 px-2.5 py-1 font-semibold text-[#185ABD] dark:text-[#93C5FD] hover:bg-[#DBEAFE]"
                        >
                          Открыть
                        </button>
                        <button
                          type="button"
                          onClick={() => void handleDeleteNative(file)}
                          aria-label={`Удалить ${file.name}`}
                          className="rounded p-1 text-[#64748B] hover:bg-[#FEF2F2] hover:text-[#B91C1C]"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <p className="text-xs text-[#525C6E] dark:text-[#94A3B8]">
              В локальной папке Documents/OmniOffice пока нет сохранённых файлов. Сохраните документ из Word, Excel или PowerPoint — он появится здесь автоматически.
            </p>
          )
        ) : (
          <p className="text-xs leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">
            Сейчас открыт веб-предпросмотр: все правки автоматически сохраняются локально в памяти браузера, а импорт/экспорт файлов{' '}
            <code className="font-mono">.docx</code>, <code className="font-mono">.xlsx</code>,{' '}
            <code className="font-mono">.pptx</code> доступен прямо в редакторе. После сборки Windows{' '}
            <code className="font-mono">.exe</code> или Android <code className="font-mono">.apk</code> этот список напрямую читает системную папку{' '}
            <code className="font-mono">Documents/OmniOffice</code> через Rust.
          </p>
        )}
      </section>

      {/* Section 3: Optional Google Drive Sync (Non-blocking) */}
      <section className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-4">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-2">
            <FolderOpen className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="font-display text-base font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
              Google Диск — папка OmniOffice (опционально)
            </h2>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {hasDriveToken ? (
              <>
                <button
                  type="button"
                  onClick={onSaveToGoogleDrive}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#144A9C] whitespace-nowrap shrink-0"
                >
                  <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Сохранить документы + Rust-код на Диск</span>
                </button>
                <button
                  type="button"
                  onClick={onRefreshDrive}
                  disabled={isLoadingDrive}
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-xs font-medium text-[#334155] dark:text-[#E2E8F0] hover:bg-[#F8FAFC] dark:hover:bg-[#334155] whitespace-nowrap shrink-0"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${isLoadingDrive ? 'animate-spin' : ''}`} aria-hidden="true" />
                  <span>Обновить</span>
                </button>
              </>
            ) : (
              <button
                type="button"
                onClick={onSignInDrive}
                disabled={isSigningIn}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#185ABD] bg-white dark:bg-[#0F172A] px-3.5 py-2 text-xs font-semibold text-[#185ABD] dark:text-[#60A5FA] hover:bg-[#EFF6FF] dark:hover:bg-[#1E3A8A]/30 whitespace-nowrap shrink-0 disabled:opacity-60"
              >
                <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                <span>{isSigningIn ? 'Подключение...' : 'Подключить Google Диск'}</span>
              </button>
            )}
          </div>
        </div>

        {hasDriveToken ? (
          driveFiles.length > 0 ? (
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs">
                <thead>
                  <tr className="border-b border-[#E2E5EC] dark:border-[#334155] text-[#525C6E] dark:text-[#94A3B8]">
                    <th className="py-2 pr-4 font-medium">Файл на Google Диске</th>
                    <th className="py-2 pr-4 font-medium">Изменён</th>
                    <th className="py-2 text-right font-medium">Действия</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EEF1F5] dark:divide-[#334155]">
                  {driveFiles.slice(0, 15).map((file) => {
                    const isSheet = file.name.endsWith('.xlsx') || file.mimeType.includes('spreadsheet');
                    const isSlide = file.name.endsWith('.pptx') || file.mimeType.includes('presentation');
                    return (
                      <tr key={file.id} className="hover:bg-[#F8FAFC] dark:hover:bg-[#0F172A]/60">
                        <td className="py-2.5 pr-4 font-medium text-[#1E2430] dark:text-[#F1F5F9]">
                          <span className="inline-flex items-center gap-2">
                            {isSheet ? (
                              <FileSpreadsheet className="h-3.5 w-3.5 text-[#107C41]" aria-hidden="true" />
                            ) : isSlide ? (
                              <Presentation className="h-3.5 w-3.5 text-[#C43E1C]" aria-hidden="true" />
                            ) : (
                              <FileText className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
                            )}
                            <span>{file.name}</span>
                          </span>
                        </td>
                        <td className="py-2.5 pr-4 font-mono tabular-nums text-[#525C6E] dark:text-[#94A3B8]">
                          {file.modifiedTime
                            ? new Date(file.modifiedTime).toLocaleDateString('ru-RU')
                            : '—'}
                        </td>
                        <td className="py-2.5 text-right space-x-2">
                          <button
                            type="button"
                            onClick={() => onOpenDriveFileInOffice(file)}
                            className="rounded bg-[#EFF6FF] dark:bg-[#1E3A8A]/40 px-2.5 py-1 font-semibold text-[#185ABD] dark:text-[#93C5FD] hover:bg-[#DBEAFE]"
                          >
                            В Офис
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteDriveFile(file)}
                            aria-label={`Удалить ${file.name} с Диска`}
                            className="rounded p-1 text-[#64748B] hover:bg-[#FEF2F2] hover:text-[#B91C1C]"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          ) : (
            <p className="text-xs text-[#525C6E] dark:text-[#94A3B8]">
              Подключено. Нажмите «Сохранить документы + Rust-код на Диск», чтобы создать папку{' '}
              <strong>OmniOffice</strong> и выгрузить туда рабочие файлы и исходники.
            </p>
          )
        ) : (
          <p className="text-xs text-[#525C6E] dark:text-[#94A3B8]">
            Google Диск не обязателен — приложение полностью работает локально. При желании подключите Диск, чтобы выгрузить рабочие файлы и архив Rust-исходников в папку <strong>Мой диск / OmniOffice</strong>.
          </p>
        )}
      </section>

      {/* Section 4: PDF Studio (pdf-lib) & Batch Converter */}
      <section className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-4">
        <div className="flex flex-col gap-1 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-2">
            <Layers className="h-4 w-4 text-[#C43E1C]" aria-hidden="true" />
            <h2 className="font-display text-base font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
              PDF-Студия Pro и Пакетный конвертер форматов
            </h2>
          </div>
          <span className="font-mono text-[11px] font-semibold text-[#C43E1C] dark:text-[#FB923C]">
            100% локально · бинарный PDF и ZIP
          </span>
        </div>
        <p className="text-xs leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">
          Объединяйте и редактируйте <code className="font-mono">.pdf</code> (аннотации, поля AcroForm, закраска Redaction, перестановка/выделение страниц, водяной знак) и массово конвертируйте документы и таблицы между{' '}
          <code className="font-mono">.docx / .xlsx / .pdf / .md / .csv / .yaml / .xml</code>.
        </p>
        <input
          ref={pdfInputRef}
          type="file"
          accept=".pdf,application/pdf"
          multiple
          className="hidden"
          onChange={(e) => {
            const list = Array.from(e.target.files || []);
            if (list.length > 0) setPdfFiles((prev) => [...prev, ...list]);
            e.target.value = '';
          }}
        />
        <input
          ref={pdfToWordInputRef}
          type="file"
          accept=".pdf,application/pdf"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void handleConvertPdfToWord(f);
            e.target.value = '';
          }}
        />
        <input
          ref={ocrToWordInputRef}
          type="file"
          accept="image/*"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void handleOfflineOcrToWord(f);
            e.target.value = '';
          }}
        />
        <div className="flex flex-wrap items-center gap-2.5 text-xs">
          <button
            type="button"
            onClick={() => pdfInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] dark:border-[#475569] bg-[#F8FAFC] dark:bg-[#0F172A] px-3 py-1.5 font-semibold text-[#1E2430] dark:text-[#F1F5F9] hover:bg-[#EFF6FF] dark:hover:bg-[#334155]"
          >
            <FileCheck2 className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
            <span>Выбрать PDF-файлы ({pdfFiles.length})</span>
          </button>
          <button
            type="button"
            onClick={() => setShowPdfProModal(true)}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#464775] px-3 py-1.5 font-semibold text-white hover:bg-[#373861]"
          >
            <Layers className="h-3.5 w-3.5" aria-hidden="true" />
            <span>PDF-Студия Pro (Редактор)</span>
          </button>
          <button
            type="button"
            onClick={() => setShowBatchConverter(true)}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
          >
            <ArrowRightLeft className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Пакетный конвертер (.zip)</span>
          </button>
          <button
            type="button"
            disabled={isConvertingPdfToWord}
            onClick={() => pdfToWordInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-md border border-[#185ABD] bg-[#EFF6FF] dark:bg-[#1E3A8A]/40 px-3 py-1.5 font-semibold text-[#185ABD] dark:text-[#93C5FD] hover:bg-[#DBEAFE] disabled:opacity-50"
          >
            <FileText className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{isConvertingPdfToWord ? 'Извлечение PDF.js...' : 'Открыть PDF в Word (PDF.js)'}</span>
          </button>
          <button
            type="button"
            disabled={isRunningHubOcr}
            onClick={() => ocrToWordInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-md border border-[#107C41] bg-[#F0FDF4] dark:bg-[#052E16]/40 px-3 py-1.5 font-semibold text-[#107C41] dark:text-[#34D399] hover:bg-[#DCFCE7] disabled:opacity-50"
            title="100% локальное распознавание текста на фото/скане (RUS+ENG) без интернета"
          >
            <ScanText className="h-3.5 w-3.5" aria-hidden="true" />
            <span>
              {isRunningHubOcr ? `Офлайн OCR ${hubOcrProgress}%...` : 'Офлайн OCR скана → Word (Tesseract)'}
            </span>
          </button>
          <input
            type="text"
            value={pdfWatermark}
            onChange={(e) => setPdfWatermark(e.target.value)}
            placeholder="Водяной знак (напр. CONFIDENTIAL)"
            aria-label="Текст водяного знака PDF"
            className="w-full sm:w-56 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-1.5 text-xs text-[#1E2430] dark:text-[#F1F5F9] focus:border-[#C43E1C] focus:outline-none"
          />
          <label className="inline-flex items-center gap-1.5 text-xs text-[#334155] dark:text-[#CBD5E1] cursor-pointer">
            <input
              type="checkbox"
              checked={pdfAddNumbers}
              onChange={(e) => setPdfAddNumbers(e.target.checked)}
              className="rounded border-[#CBD5E1]"
            />
            <span>Нумерация страниц</span>
          </label>
          <button
            type="button"
            disabled={isMergingPdf || pdfFiles.length === 0}
            onClick={() => void handleMergePdfStudio()}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#C43E1C] px-3.5 py-1.5 font-semibold text-white hover:bg-[#A63417] disabled:opacity-50"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{isMergingPdf ? 'Сборка PDF...' : 'Собрать и скачать .pdf'}</span>
          </button>
          {pdfFiles.length > 0 && (
            <button
              type="button"
              onClick={() => setPdfFiles([])}
              className="rounded border border-[#FECACA] bg-[#FEF2F2] dark:bg-[#450A0A] px-2.5 py-1.5 text-[11px] font-medium text-[#B91C1C] dark:text-[#FCA5A5] hover:bg-[#FEE2E2]"
            >
              Очистить список
            </button>
          )}
        </div>
        {pdfFiles.length > 0 && (
          <div className="flex flex-wrap gap-1.5 pt-1 text-[11px]">
            {pdfFiles.map((f, idx) => (
              <span
                key={`${f.name}-${idx}`}
                className="inline-flex items-center gap-1.5 rounded border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-2 py-0.5 text-[#334155] dark:text-[#E2E8F0]"
              >
                <span className="font-mono text-[#94A3B8]">{idx + 1}.</span>
                <span className="font-medium">{f.name}</span>
                <span className="font-mono text-[10px] text-[#64748B] dark:text-[#94A3B8]">({formatBytes(f.size)})</span>
              </span>
            ))}
          </div>
        )}
      </section>

      {/* Section 5: Integrated Open-Source Donor Engines */}
      <section className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-4">
        <div className="flex flex-col gap-1 sm:flex-row sm:items-center sm:justify-between">
          <h2 className="font-display text-base font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
            Интегрированные Open-Source доноры (ядро OmniOffice)
          </h2>
          <span className="font-mono text-[11px] font-semibold text-[#185ABD]">
            38 промышленных движков
          </span>
        </div>
        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2 lg:grid-cols-3 text-xs">
          {[
            {
              name: '@tanstack/react-virtual',
              role: 'Excel · 100 000 строк (v2.0)',
              desc: 'Виртуализация DOM с плавной прокруткой на 100K строк, фильтрацией, поиском и экспортом CSV без тормозов.',
            },
            {
              name: 'Konva (konva)',
              role: 'Slides · Векторный холст (v2.0)',
              desc: 'Свободный векторный холст для фигур, поворота, масштабирования Transformer, анимаций Tween и экспорта PNG 2×.',
            },
            {
              name: 'Yjs + y-indexeddb',
              role: 'Синхронизация · CRDT (v2.0)',
              desc: 'Конфликт-свободная совместная работа с локальным хранилищем IndexedDB и очередью офлайн-изменений.',
            },
            {
              name: 'WebSocket Server (ws)',
              role: 'LAN Sync · Реальное время (v2.0)',
              desc: 'Встроенный сервер комнат /lan-sync на том же порту для прямой синхронизации ПК и телефона без облака.',
            },
            {
              name: 'MiniSearch (minisearch)',
              role: 'Поиск · Полнотекстовый RU/EN (v2.0)',
              desc: 'Мгновенный нечёткий префиксный поиск сразу по документам Word, книгам Excel, слайдам и сейфу.',
            },
            {
              name: 'AES-256-GCM + Argon2id',
              role: 'Сейф · Zero-Cloud (v2.0)',
              desc: 'Нативное шифрование в Rust и Web Crypto (PBKDF2-SHA256) в переносимый контейнер .omnivault с проверкой GCM.',
            },
            {
              name: 'Zod (zod)',
              role: 'Безопасность · Схемы API/WS (v2.0)',
              desc: 'Строгая runtime-валидация всех входящих запросов ИИ-агента и сообщений LAN WebSocket на сервере.',
            },
            {
              name: 'AlaSQL (alasql)',
              role: 'Excel · SQL / Power Query',
              desc: 'Полноценные аналитические SQL-запросы (SELECT, WHERE, GROUP BY, ORDER BY) прямо над листом Excel с выгрузкой в новый лист.',
            },
            {
              name: 'Highlight.js (highlight.js)',
              role: 'Word · Подсветка кода (8 языков)',
              desc: 'Вставка блоков кода Rust, TypeScript, Python, SQL, JSON, YAML, Bash и XML с IDE-подсветкой синтаксиса и XSS-очисткой.',
            },
            {
              name: 'LZ-String (lz-string)',
              role: 'Word · Сжатые снимки (.omz)',
              desc: 'Сверхбыстрое локальное сжатие документов в компактный формат .omz и экономия места в браузерном хранилище.',
            },
            {
              name: 'Chroma.js (chroma-js)',
              role: 'Slides · WCAG Контраст и палитра',
              desc: 'Автоматический аудит контрастности тем презентации (AA/AAA) и генерация гармоничных цветовых акцентов в LCH.',
            },
            {
              name: 'Apache ECharts (echarts)',
              role: 'Excel · BI-Дашборд (5 видов)',
              desc: 'Корпоративные BI-диаграммы Waterfall (каскад), Treemap, Воронка, KPI-спидометр и Scatter с 1-клик экспортом на слайд.',
            },
            {
              name: 'Math.js (mathjs)',
              role: 'Excel + Word · CAS, матрицы, единицы',
              desc: 'Символьная алгебра, производные (d/dx), определители и обратные матрицы, комплексные числа и конвертер величин.',
            },
            {
              name: 'Tesseract.js (tesseract.js)',
              role: 'Word + Файлы · Офлайн OCR (RUS+ENG)',
              desc: '100% локальное распознавание текста с фото и сканов документов прямо в браузере/приложении без отправки на сервер.',
            },
            {
              name: 'html-to-image',
              role: 'Slides + Word · HD-снимки .png (2x)',
              desc: 'Экспорт страниц Word и презентационных слайдов PowerPoint в сверхчёткий растровый PNG (Retina 2×) в 1 клик.',
            },
            {
              name: 'DOMPurify (dompurify)',
              role: 'Word · Защита импорта HTML/DOCX',
              desc: 'Промышленная XSS-санитизация при открытии внешних .docx, .pdf, .md, .html и OCR-документов.',
            },
            {
              name: 'js-yaml',
              role: 'Excel · Импорт/Экспорт YAML',
              desc: 'Двусторонняя загрузка конфигов и таблиц .yaml / .yml в ячейки Excel и чистый экспорт листа обратно в YAML.',
            },
            {
              name: 'fast-xml-parser',
              role: 'Excel · Импорт/Экспорт XML',
              desc: 'Сверхбыстрый парсер и генератор структурированного XML для обмена табличными данными с 1С, ERP и веб-сервисами.',
            },
            {
              name: 'HyperFormula (Handsontable)',
              role: 'Excel · 450+ формул',
              desc: 'Матричные (MMULT, MDETERM), статистика (SLOPE, T.DIST, BINOM.DIST, POISSON.DIST), финансы и EN/RU алиасы.',
            },
            {
              name: 'SheetJS (xlsx)',
              role: 'Excel · .xlsx / .xls / .ods / .csv',
              desc: 'Чтение и экспорт многолистовых книг MS Excel 97–365 и LibreOffice Calc (.ods) с сохранением формул.',
            },
            {
              name: 'simple-statistics',
              role: 'Excel · Пакет анализа (ToolPak)',
              desc: 'Описательная статистика (Mean, Median, σ, Q1/Q3/IQR, выбросы Z-score) и линейная регрессия (R², корреляция r).',
            },
            {
              name: 'PapaParse',
              role: 'Excel + Word · RFC-4180 CSV/TSV',
              desc: 'Автоопределение разделителя (; , TAB |) для мгновенного импорта таблиц из 1С/Excel и баз получателей Mail Merge.',
            },
            {
              name: 'Mozilla PDF.js (pdfjs-dist)',
              role: 'Word + PDF-Студия · Импорт PDF',
              desc: 'Постраничное извлечение текста из любых бинарных .pdf файлов прямо в редактируемый документ OmniWord.',
            },
            {
              name: 'pdf-lib',
              role: 'Word + Slides + PDF-Студия · .pdf',
              desc: 'Экспорт Word (A4) и PowerPoint (16:9) в настоящий бинарный .pdf + склейка PDF, водяные знаки и нумерация.',
            },
            {
              name: 'Handlebars',
              role: 'Word · Пакетная рассылка Mail Merge',
              desc: 'Шаблонизатор {{Поле}} с пакетной генерацией индивидуальных .docx договоров и писем в одном .zip архиве.',
            },
            {
              name: 'Signature Pad',
              role: 'Word · Рукописная подпись пером',
              desc: 'Плавные кривые Безье для живой подписи договоров мышью или пальцем (синие/чёрные/красные чернила → PNG).',
            },
            {
              name: 'JsBarcode',
              role: 'Word + Slides · Штрихкоды',
              desc: 'Генерация товарных и складских штрихкодов CODE128, EAN13, CODE39 и ITF14 прямо в документ или на слайд.',
            },
            {
              name: 'Fuse.js',
              role: 'Ctrl+K + Excel · Нечёткий поиск',
              desc: 'Мгновенный поиск команд и 450+ формул с защитой от опечаток на русском и английском языках.',
            },
            {
              name: 'Chart.js',
              role: 'Excel · 6 типов Pro-графиков',
              desc: 'Интерактивные диаграммы План/Факт (Столбцы, Линия, Круговая, Кольцо, Радар, Полярная), экспорт PNG и 1-клик на слайд.',
            },
            {
              name: 'Mermaid.js',
              role: 'Word + Slides + ИИ · SmartArt',
              desc: 'Блок-схемы, диаграммы Ганта, оргструктуры, mindmap и sequence-схемы с живым предпросмотром и экспортом PNG 2x.',
            },
            {
              name: 'diff (jsdiff Redline)',
              role: 'Word · Сравнение версий',
              desc: 'Пословное сравнение редакций документа MS Word с зелёной подсветкой вставок и красным зачёркиванием удалений.',
            },
            {
              name: 'Marked + Turndown',
              role: 'Word · Двусторонний Markdown (.md)',
              desc: 'Мгновенный импорт Markdown-документов в форматированный Word и чистый экспорт обратно в .md.',
            },
            {
              name: 'QRCode',
              role: 'Word + Slides · Генератор QR',
              desc: 'Генерация чётких QR-кодов для ссылок, контактов и визиток прямо в текст документа Word или на слайд PowerPoint.',
            },
            {
              name: 'Mammoth.js + Rich OpenXML',
              role: 'Word · .docx импорт/экспорт',
              desc: 'Высокоточный импорт Word .docx (таблицы, заголовки, списки, изображения) и экспорт со шрифтами и индексами.',
            },
            {
              name: 'PptxGenJS',
              role: 'PowerPoint · .pptx экспорт',
              desc: 'Генерация нативных презентаций PowerPoint с графиками (Bar Chart), таблицами, KPI-карточками и заметками.',
            },
            {
              name: 'TipTap / ProseMirror',
              role: 'Word · WYSIWYG редактор',
              desc: 'Промышленный редактор с таблицами, надстрочными/подстрочными индексами, шрифтами и историей Undo/Redo.',
            },
            {
              name: 'KaTeX',
              role: 'Word + Slides · LaTeX формулы',
              desc: 'Молниеносный рендер научных математических уравнений на полотне документа Word и слайдах PowerPoint.',
            },
            {
              name: 'Rust + Tauri v2 (zip / quick-xml)',
              role: 'Windows .exe & Android .apk',
              desc: 'Минимальное потребление RAM, прямой доступ к диску, потоковый FNV-1a и прокси к локальным LLM.',
            },
          ].map((donor) => (
            <div
              key={donor.name}
              className="rounded-md border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3 space-y-1"
            >
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-[#1E2430] dark:text-[#F1F5F9]">{donor.name}</span>
              </div>
              <div className="font-mono text-[10px] font-semibold text-[#185ABD]">{donor.role}</div>
              <p className="text-[11px] leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">{donor.desc}</p>
            </div>
          ))}
        </div>
      </section>

      <PdfStudioProModal
        open={showPdfProModal}
        onClose={() => setShowPdfProModal(false)}
        onNotify={onNotify}
      />

      <BatchConverterModal
        open={showBatchConverter}
        onClose={() => setShowBatchConverter(false)}
        onNotify={onNotify}
      />
    </div>
  );
}
