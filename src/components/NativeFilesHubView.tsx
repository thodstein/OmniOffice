import { useEffect, useState } from 'react';
import {
  CloudUpload,
  Cpu,
  Download,
  FileArchive,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  HardDrive,
  Laptop,
  Presentation,
  RefreshCw,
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
    <div className="mx-auto max-w-6xl px-4 py-6 sm:px-6 space-y-8 pb-24 md:pb-8">
      {/* Section 1: Native Rust + Tauri v2 Windows & Android Build */}
      <section className="rounded-lg border border-[#D8DDE6] bg-white p-6 space-y-5">
        <div className="flex flex-col gap-4 sm:flex-row sm:items-start sm:justify-between border-b border-[#E2E5EC] pb-5">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2 text-xs text-[#525C6E]">
              <span>Rust + Tauri v2</span>
              <span aria-hidden="true">·</span>
              <span>Windows (.exe / .msi)</span>
              <span aria-hidden="true">·</span>
              <span>Android (.apk)</span>
              <span aria-hidden="true">·</span>
              <span>Без Google Play Services</span>
            </div>
            <h1 className="font-display text-xl font-bold tracking-tight text-[#1E2430]">
              Нативное приложение OmniOffice на Rust (минимум ОЗУ)
            </h1>
            <p className="max-w-3xl text-sm leading-relaxed text-[#475569]">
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
              className="inline-flex items-center gap-2 rounded-md border border-[#CBD5E1] bg-white px-4 py-2.5 text-xs font-semibold text-[#1E2430] transition-colors hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
            >
              <FileArchive className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
              <span>Документы (.zip)</span>
            </button>
          </div>
        </div>

        {/* Concrete Build Methods Grid */}
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-3">
          <div className="space-y-2 border-t border-[#E2E5EC] pt-4 lg:border-t-0 lg:pt-0">
            <div className="flex items-center gap-2 text-sm font-semibold text-[#1E2430]">
              <Laptop className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
              <span>1. Windows (.exe / .msi)</span>
            </div>
            <p className="text-xs leading-relaxed text-[#525C6E]">
              Распакуйте <code className="font-mono">OmniOffice_Rust_Win_Android.zip</code> и запустите
              скрипт в PowerShell (нужны Rust и Node.js):
            </p>
            <pre className="overflow-x-auto rounded bg-[#F8FAFC] border border-[#E2E5EC] px-3 py-2 font-mono text-[11px] text-[#1E2430]">
              .\build-windows.ps1
            </pre>
            <p className="text-[11px] text-[#64748B]">
              Готовый установщик: <code className="font-mono">src-tauri\target\release\bundle\nsis\</code>
            </p>
          </div>

          <div className="space-y-2 border-t border-[#E2E5EC] pt-4 lg:border-t-0 lg:border-l lg:pl-6 lg:pt-0">
            <div className="flex items-center gap-2 text-sm font-semibold text-[#1E2430]">
              <Smartphone className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
              <span>2. Android (.apk без GMS)</span>
            </div>
            <p className="text-xs leading-relaxed text-[#525C6E]">
              Сборка чистого Android APK для ARM64/ARMv7 с нативным Rust-ядром через Tauri v2 Mobile:
            </p>
            <pre className="overflow-x-auto rounded bg-[#F8FAFC] border border-[#E2E5EC] px-3 py-2 font-mono text-[11px] text-[#1E2430]">
              ./build-android.sh
            </pre>
            <p className="text-[11px] text-[#64748B]">
              Готовый APK: <code className="font-mono">src-tauri/gen/android/.../apk/</code>
            </p>
          </div>

          <div className="space-y-2 border-t border-[#E2E5EC] pt-4 lg:border-t-0 lg:border-l lg:pl-6 lg:pt-0">
            <div className="flex items-center gap-2 text-sm font-semibold text-[#1E2430]">
              <Terminal className="h-4 w-4 text-[#464775]" aria-hidden="true" />
              <span>3. Автосборка .exe и .apk на GitHub</span>
            </div>
            <p className="text-xs leading-relaxed text-[#525C6E]">
              Если не хотите ставить Rust и Android SDK на свой ПК: загрузите архив в свой репозиторий
              GitHub. Внутри уже есть workflow:
            </p>
            <pre className="overflow-x-auto rounded bg-[#F8FAFC] border border-[#E2E5EC] px-3 py-2 font-mono text-[11px] text-[#1E2430]">
              .github/workflows/build-windows-android.yml
            </pre>
            <p className="text-[11px] text-[#64748B]">
              GitHub сам скомпилирует оба файла — скачайте <code className="font-mono">.exe</code> и{' '}
              <code className="font-mono">.apk</code> во вкладке Actions → Artifacts.
            </p>
          </div>
        </div>

        {/* Real Runtime Inspection */}
        {runtime && (
          <div className="flex flex-wrap items-center gap-x-6 gap-y-2 border-t border-[#E2E5EC] pt-4 text-xs text-[#525C6E]">
            <span className="inline-flex items-center gap-1.5 font-medium text-[#1E2430]">
              <Cpu className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
              <span>Текущая среда: {runtime.engine}</span>
            </span>
            <span>ОС: {runtime.platform}</span>
            <span>Папка хранения: {runtime.workspaceDir}</span>
          </div>
        )}
      </section>

      {/* Section 2: Native Local Disk Files (Rust FS) */}
      <section className="rounded-lg border border-[#D8DDE6] bg-white p-6 space-y-4">
        <div className="flex items-center justify-between gap-4">
          <div className="flex items-center gap-2">
            <HardDrive className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="font-display text-base font-semibold text-[#1E2430]">
              Локальные документы на диске (Documents/OmniOffice)
            </h2>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void handleAuditIntegrity()}
              disabled={isAuditing}
              className="inline-flex items-center gap-1.5 rounded border border-[#107C41] bg-[#F0FDF4] px-3 py-1.5 text-xs font-semibold text-[#107C41] hover:bg-[#DCFCE7] whitespace-nowrap shrink-0"
            >
              <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{isAuditing ? 'Проверка...' : 'Целостность (FNV-1a)'}</span>
            </button>
            <button
              type="button"
              onClick={() => void refreshNativeFiles()}
              disabled={isLoadingNative}
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#334155] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${isLoadingNative ? 'animate-spin' : ''}`} aria-hidden="true" />
              <span>Обновить</span>
            </button>
          </div>
        </div>

        {integrityReport && integrityReport.length > 0 && (
          <div className="rounded-md border border-[#BBF7D0] bg-[#F0FDF4]/60 p-3 space-y-2">
            <div className="flex items-center justify-between text-xs font-semibold text-[#166534]">
              <span>Отчёт целостности документов (потоковый FNV-1a 64-bit)</span>
              <span className="font-mono tabular-nums">{integrityReport.length} объ.</span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left text-[11px]">
                <thead>
                  <tr className="border-b border-[#BBF7D0] text-[#166534]">
                    <th className="py-1 pr-3 font-medium">Документ</th>
                    <th className="py-1 pr-3 font-medium text-right">Размер</th>
                    <th className="py-1 pr-3 font-medium">Контрольная сумма (64-bit)</th>
                    <th className="py-1 text-right font-medium">Структура</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#DCFCE7]">
                  {integrityReport.map((item) => (
                    <tr key={item.name}>
                      <td className="py-1.5 pr-3 font-medium text-[#1E2430]">{item.name}</td>
                      <td className="py-1.5 pr-3 text-right font-mono tabular-nums text-[#475569]">
                        {formatBytes(item.sizeBytes)}
                      </td>
                      <td className="py-1.5 pr-3 font-mono text-[#166534]">{item.fnv1a64Hex}</td>
                      <td className="py-1.5 text-right font-medium text-[#15803D]">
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
                  <tr className="border-b border-[#E2E5EC] text-[#525C6E]">
                    <th className="py-2 pr-4 font-medium">Файл</th>
                    <th className="py-2 pr-4 font-medium">Формат</th>
                    <th className="py-2 pr-4 font-medium text-right">Размер</th>
                    <th className="py-2 text-right font-medium">Действия</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EEF1F5]">
                  {nativeFiles.map((file) => (
                    <tr key={file.path} className="hover:bg-[#F8FAFC]">
                      <td className="py-2.5 pr-4 font-medium text-[#1E2430]">{file.name}</td>
                      <td className="py-2.5 pr-4 font-mono text-[#525C6E]">.{file.extension}</td>
                      <td className="py-2.5 pr-4 text-right font-mono tabular-nums text-[#525C6E]">
                        {formatBytes(file.sizeBytes)}
                      </td>
                      <td className="py-2.5 text-right space-x-2">
                        <button
                          type="button"
                          onClick={() => void handleOpenNative(file)}
                          className="rounded bg-[#EFF6FF] px-2.5 py-1 font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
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
            <p className="text-xs text-[#525C6E]">
              В локальной папке Documents/OmniOffice пока нет сохранённых файлов. Сохраните документ из Word, Excel или PowerPoint — он появится здесь автоматически.
            </p>
          )
        ) : (
          <p className="text-xs leading-relaxed text-[#525C6E]">
            Сейчас открыт веб-предпросмотр: все правки автоматически сохраняются локально в памяти браузера, а импорт/экспорт файлов{' '}
            <code className="font-mono">.docx</code>, <code className="font-mono">.xlsx</code>,{' '}
            <code className="font-mono">.pptx</code> доступен прямо в редакторе. После сборки Windows{' '}
            <code className="font-mono">.exe</code> или Android <code className="font-mono">.apk</code> этот список напрямую читает системную папку{' '}
            <code className="font-mono">Documents/OmniOffice</code> через Rust.
          </p>
        )}
      </section>

      {/* Section 3: Optional Google Drive Sync (Non-blocking) */}
      <section className="rounded-lg border border-[#D8DDE6] bg-white p-6 space-y-4">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-2">
            <FolderOpen className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
            <h2 className="font-display text-base font-semibold text-[#1E2430]">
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
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-medium text-[#334155] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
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
                className="inline-flex items-center gap-1.5 rounded-md border border-[#185ABD] bg-white px-3.5 py-2 text-xs font-semibold text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0 disabled:opacity-60"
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
                  <tr className="border-b border-[#E2E5EC] text-[#525C6E]">
                    <th className="py-2 pr-4 font-medium">Файл на Google Диске</th>
                    <th className="py-2 pr-4 font-medium">Изменён</th>
                    <th className="py-2 text-right font-medium">Действия</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EEF1F5]">
                  {driveFiles.slice(0, 15).map((file) => {
                    const isSheet = file.name.endsWith('.xlsx') || file.mimeType.includes('spreadsheet');
                    const isSlide = file.name.endsWith('.pptx') || file.mimeType.includes('presentation');
                    return (
                      <tr key={file.id} className="hover:bg-[#F8FAFC]">
                        <td className="py-2.5 pr-4 font-medium text-[#1E2430]">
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
                        <td className="py-2.5 pr-4 font-mono tabular-nums text-[#525C6E]">
                          {file.modifiedTime
                            ? new Date(file.modifiedTime).toLocaleDateString('ru-RU')
                            : '—'}
                        </td>
                        <td className="py-2.5 text-right space-x-2">
                          <button
                            type="button"
                            onClick={() => onOpenDriveFileInOffice(file)}
                            className="rounded bg-[#EFF6FF] px-2.5 py-1 font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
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
            <p className="text-xs text-[#525C6E]">
              Подключено. Нажмите «Сохранить документы + Rust-код на Диск», чтобы создать папку{' '}
              <strong>OmniOffice</strong> и выгрузить туда рабочие файлы и исходники.
            </p>
          )
        ) : (
          <p className="text-xs text-[#525C6E]">
            Google Диск не обязателен — приложение полностью работает локально. При желании подключите Диск, чтобы выгрузить рабочие файлы и архив Rust-исходников в папку <strong>Мой диск / OmniOffice</strong>.
          </p>
        )}
      </section>

      {/* Section 4: Integrated Open-Source Donor Engines */}
      <section className="rounded-lg border border-[#D8DDE6] bg-white p-6 space-y-4">
        <div className="flex flex-col gap-1 sm:flex-row sm:items-center sm:justify-between">
          <h2 className="font-display text-base font-semibold text-[#1E2430]">
            Интегрированные Open-Source доноры (ядро OmniOffice)
          </h2>
          <span className="font-mono text-[11px] font-semibold text-[#185ABD]">
            7 промышленных движков
          </span>
        </div>
        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2 lg:grid-cols-3 text-xs">
          {[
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
              className="rounded-md border border-[#E2E5EC] bg-[#F8FAFC] p-3 space-y-1"
            >
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-[#1E2430]">{donor.name}</span>
              </div>
              <div className="font-mono text-[10px] font-semibold text-[#185ABD]">{donor.role}</div>
              <p className="text-[11px] leading-relaxed text-[#525C6E]">{donor.desc}</p>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
}
