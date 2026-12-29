import { useState } from 'react';
import {
  AlertCircle,
  Check,
  ChevronRight,
  ExternalLink,
  FileEdit,
  FileText,
  Folder,
  History,
  Loader2,
  Plus,
  Search,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import type {
  ArchitecturePresetId,
  DriveFileItem,
  LoadedDriveContextFile,
  OmniCoreAnalysisResult,
} from '../types/office';
import { formatFileSize, getMimeFriendlyLabel } from '../utils/tzBuilder';
import { GoogleSignInButton } from './GoogleSignInButton';

interface DriveOmniCoreViewProps {
  hasDriveToken: boolean;
  onSignIn: () => void;
  isSigningIn: boolean;
  files: DriveFileItem[];
  isLoadingFiles: boolean;
  driveError: string | null;
  searchQuery: string;
  onSearchQueryChange: (q: string) => void;
  onlyOmniCoreHint: boolean;
  onToggleOmniCoreHint: (v: boolean) => void;
  folderTrail: Array<{ id: string | null; name: string }>;
  onNavigateFolder: (folderId: string | null, folderName?: string) => void;
  onRefresh: () => void;
  loadedFiles: LoadedDriveContextFile[];
  loadingFileIds: string[];
  onLoadFileForContext: (file: DriveFileItem) => void;
  onOpenFileInOffice: (file: DriveFileItem) => void;
  onRemoveLoadedFile: (fileId: string) => void;
  onInspectRevisions: (file: DriveFileItem) => void;
  onRequestDeleteFile: (file: DriveFileItem) => void;
  onRunAnalysis: (customNotes: string) => Promise<void>;
  isAnalyzing: boolean;
  analysisError: string | null;
  analysisResult: OmniCoreAnalysisResult | null;
  onApplyRecommendedPreset: (presetId: ArchitecturePresetId) => void;
  onApplyAnalysisToTz: () => void;
}

export function DriveOmniCoreView({
  hasDriveToken,
  onSignIn,
  isSigningIn,
  files,
  isLoadingFiles,
  driveError,
  searchQuery,
  onSearchQueryChange,
  onlyOmniCoreHint,
  onToggleOmniCoreHint,
  folderTrail,
  onNavigateFolder,
  onRefresh,
  loadedFiles,
  loadingFileIds,
  onLoadFileForContext,
  onOpenFileInOffice,
  onRemoveLoadedFile,
  onInspectRevisions,
  onRequestDeleteFile,
  onRunAnalysis,
  isAnalyzing,
  analysisError,
  analysisResult,
  onApplyRecommendedPreset,
  onApplyAnalysisToTz,
}: DriveOmniCoreViewProps) {
  const [customNotes, setCustomNotes] = useState(
    'Нужно встроить гибридный MS Office («Франкенштейн» из нескольких open-source доноров, лицензия не важна) в Омникор с привычными вкладками MS Office, облачным управлением файлами, совместным редактированием и историей версий.'
  );

  if (!hasDriveToken) {
    return (
      <div className="mx-auto max-w-3xl py-12 px-4">
        <div className="rounded-lg border border-[#E2E5EC] bg-white p-8 text-center">
          <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-lg bg-[#EFF6FF] text-[#185ABD]">
            <Folder className="h-6 w-6" aria-hidden="true" />
          </div>
          <h2 className="font-display text-xl font-semibold text-[#1E2430]">
            Подключите Google Диск для анализа проекта Омникор
          </h2>
          <p className="mx-auto mt-2 max-w-lg text-sm leading-relaxed text-[#525C6E]">
            Чтобы просматривать реальные файлы и ТЗ вашего Омникора, загружать их в AI-анализ и
            сохранять итоговое ТЗ обратно в облако, выполните вход через Google.
          </p>
          <div className="mt-6 flex justify-center">
            <GoogleSignInButton
              onClick={onSignIn}
              disabled={isSigningIn}
              label={isSigningIn ? 'Выполняется вход...' : 'Войти через Google'}
            />
          </div>
        </div>
      </div>
    );
  }

  const loadedIds = new Set(loadedFiles.map((f) => f.id));

  return (
    <div className="mx-auto max-w-[1380px] p-6 space-y-6">
      {/* Top Toolbar & Search */}
      <div className="flex flex-col gap-4 rounded-lg border border-[#E2E5EC] bg-white p-5 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h1 className="font-display text-lg font-semibold text-[#1E2430]">
            Проводник Google Диска и анализ Омникора
          </h1>
          <p className="mt-0.5 text-xs text-[#525C6E]">
            Выберите файлы ТЗ или документации вашего Омникора на Google Диске, добавьте их в
            контекст и запустите разбор интеграции.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <div className="flex items-center rounded-md bg-[#F1F5F9] p-1">
            <button
              type="button"
              onClick={() => onToggleOmniCoreHint(true)}
              className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                onlyOmniCoreHint
                  ? 'bg-white text-[#185ABD] shadow-xs'
                  : 'text-[#525C6E] hover:text-[#1E2430]'
              }`}
            >
              Найти Омникор / ТЗ
            </button>
            <button
              type="button"
              onClick={() => onToggleOmniCoreHint(false)}
              className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                !onlyOmniCoreHint
                  ? 'bg-white text-[#185ABD] shadow-xs'
                  : 'text-[#525C6E] hover:text-[#1E2430]'
              }`}
            >
              Все файлы Диска
            </button>
          </div>

          <form
            onSubmit={(e) => {
              e.preventDefault();
              onRefresh();
            }}
            className="flex items-center gap-1.5"
          >
            <div className="relative">
              <Search
                className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#64748B]"
                aria-hidden="true"
              />
              <input
                type="search"
                value={searchQuery}
                onChange={(e) => {
                  if (onlyOmniCoreHint) onToggleOmniCoreHint(false);
                  onSearchQueryChange(e.target.value);
                }}
                placeholder="Поиск по имени файла..."
                aria-label="Поиск файлов на Google Диске"
                className="h-9 w-56 rounded-md border border-[#CBD5E1] bg-white pl-8 pr-3 text-xs text-[#1E2430] placeholder:text-[#94A3B8] focus:border-[#185ABD] focus:outline-none"
              />
            </div>
            <button
              type="submit"
              className="h-9 rounded-md border border-[#CBD5E1] bg-white px-3 text-xs font-medium text-[#334155] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
            >
              Найти
            </button>
          </form>
        </div>
      </div>

      {driveError && (
        <div
          role="alert"
          className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-[#FECACA] bg-[#FEF2F2] px-5 py-3.5 text-sm text-[#991B1B]"
        >
          <div className="flex items-center gap-2.5">
            <AlertCircle className="h-4 w-4 shrink-0" aria-hidden="true" />
            <span>{driveError}</span>
          </div>
          <button
            type="button"
            onClick={onRefresh}
            className="rounded border border-[#FCA5A5] bg-white px-3 py-1 text-xs font-medium text-[#991B1B] hover:bg-[#FEE2E2] whitespace-nowrap shrink-0"
          >
            Повторить
          </button>
        </div>
      )}

      {/* Main Split: Drive File Table (7 cols) + OmniCore Analyzer Panel (5 cols) */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 items-start">
        <section className="lg:col-span-7 rounded-lg border border-[#E2E5EC] bg-white overflow-hidden">
          {/* Breadcrumbs */}
          <div className="flex items-center justify-between border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-2.5 text-xs">
            <nav aria-label="Путь папок Google Диска" className="flex items-center gap-1 flex-wrap">
              {folderTrail.map((crumb, idx) => (
                <div key={`${crumb.id ?? 'root'}-${idx}`} className="flex items-center gap-1">
                  {idx > 0 && <ChevronRight className="h-3.5 w-3.5 text-[#94A3B8]" />}
                  <button
                    type="button"
                    onClick={() => onNavigateFolder(crumb.id, crumb.name)}
                    className={`rounded px-1.5 py-0.5 transition-colors ${
                      idx === folderTrail.length - 1
                        ? 'font-semibold text-[#1E2430]'
                        : 'text-[#525C6E] hover:bg-[#E2E8F0] hover:text-[#1E2430]'
                    }`}
                  >
                    {crumb.name}
                  </button>
                </div>
              ))}
            </nav>
            <span className="font-mono text-[11px] tabular-nums text-[#64748B]">
              {isLoadingFiles ? 'Загрузка...' : `Файлов: ${files.length}`}
            </span>
          </div>

          {/* File Table */}
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-[#E2E5EC] bg-[#FAFBFC] text-[11px] font-semibold text-[#525C6E]">
                  <th className="py-2.5 pl-4 pr-3">Имя файла</th>
                  <th className="py-2.5 px-3">Тип</th>
                  <th className="py-2.5 px-3 text-right">Размер</th>
                  <th className="py-2.5 pl-3 pr-4 text-right">Действия</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EEF1F5] text-xs">
                {isLoadingFiles ? (
                  Array.from({ length: 6 }).map((_, idx) => (
                    <tr key={idx} className="h-10">
                      <td className="py-2.5 pl-4 pr-3">
                        <div className="h-4 w-48 animate-pulse rounded bg-[#E2E8F0]" />
                      </td>
                      <td className="py-2.5 px-3">
                        <div className="h-4 w-24 animate-pulse rounded bg-[#E2E8F0]" />
                      </td>
                      <td className="py-2.5 px-3 text-right">
                        <div className="ml-auto h-4 w-14 animate-pulse rounded bg-[#E2E8F0]" />
                      </td>
                      <td className="py-2.5 pl-3 pr-4 text-right">
                        <div className="ml-auto h-4 w-28 animate-pulse rounded bg-[#E2E8F0]" />
                      </td>
                    </tr>
                  ))
                ) : files.length === 0 ? (
                  <tr>
                    <td colSpan={4} className="px-6 py-10 text-center text-sm text-[#525C6E]">
                      {onlyOmniCoreHint ? (
                        <div className="space-y-3">
                          <p>
                            По фильтру «Омникор / ТЗ» файлы не найдены. Переключитесь на «Все файлы
                            Диска» или введите название вашего файла в поиске.
                          </p>
                          <button
                            type="button"
                            onClick={() => onToggleOmniCoreHint(false)}
                            className="rounded-md bg-[#185ABD] px-4 py-2 text-xs font-semibold text-white hover:bg-[#144A9C]"
                          >
                            Показать все файлы Google Диска
                          </button>
                        </div>
                      ) : (
                        <p>В этой папке или по данному запросу файлы отсутствуют.</p>
                      )}
                    </td>
                  </tr>
                ) : (
                  files.map((file) => {
                    const isFolder = file.mimeType === 'application/vnd.google-apps.folder';
                    const isLoaded = loadedIds.has(file.id);
                    const isReading = loadingFileIds.includes(file.id);
                    return (
                      <tr key={file.id} className="h-10 hover:bg-[#F8FAFC] transition-colors">
                        <td className="py-2 pl-4 pr-3 font-medium text-[#1E2430]">
                          {isFolder ? (
                            <button
                              type="button"
                              onClick={() => onNavigateFolder(file.id, file.name)}
                              className="flex items-center gap-2 text-left text-[#185ABD] hover:underline"
                            >
                              <Folder className="h-4 w-4 shrink-0 text-[#D97706]" />
                              <span className="truncate max-w-[260px]">{file.name}</span>
                            </button>
                          ) : (
                            <div className="flex items-center gap-2">
                              <FileText className="h-4 w-4 shrink-0 text-[#525C6E]" />
                              <span className="truncate max-w-[260px]" title={file.name}>
                                {file.name}
                              </span>
                            </div>
                          )}
                        </td>
                        <td className="py-2 px-3 text-[#525C6E] whitespace-nowrap">
                          {getMimeFriendlyLabel(file.mimeType)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono text-[11px] tabular-nums text-[#525C6E] whitespace-nowrap">
                          {formatFileSize(file.size)}
                        </td>
                        <td className="py-2 pl-3 pr-4 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            {!isFolder && (
                              <>
                                <button
                                  type="button"
                                  disabled={isReading}
                                  onClick={() =>
                                    isLoaded
                                      ? onRemoveLoadedFile(file.id)
                                      : onLoadFileForContext(file)
                                  }
                                  className={`inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium transition-colors ${
                                    isLoaded
                                      ? 'bg-[#EFF6FF] text-[#185ABD]'
                                      : 'border border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F1F5F9]'
                                  }`}
                                >
                                  {isReading ? (
                                    <Loader2 className="h-3 w-3 animate-spin" />
                                  ) : isLoaded ? (
                                    <Check className="h-3 w-3" />
                                  ) : (
                                    <Plus className="h-3 w-3" />
                                  )}
                                  <span>{isLoaded ? 'В анализе' : 'В анализ'}</span>
                                </button>

                                <button
                                  type="button"
                                  disabled={isReading}
                                  onClick={() => onOpenFileInOffice(file)}
                                  title="Открыть файл прямо в редакторе OmniOffice (Word / Excel / Slides)"
                                  className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-medium text-[#185ABD] hover:bg-[#EFF6FF] disabled:opacity-50"
                                >
                                  <FileEdit className="h-3 w-3" />
                                  <span>В Офис</span>
                                </button>

                                <button
                                  type="button"
                                  onClick={() => onInspectRevisions(file)}
                                  aria-label={`История версий файла ${file.name}`}
                                  title="История версий"
                                  className="rounded p-1.5 text-[#525C6E] hover:bg-[#EEF1F5] hover:text-[#185ABD]"
                                >
                                  <History className="h-3.5 w-3.5" />
                                </button>

                                <button
                                  type="button"
                                  onClick={() => onRequestDeleteFile(file)}
                                  aria-label={`Удалить файл ${file.name}`}
                                  title="Удалить файл (с подтверждением)"
                                  className="rounded p-1.5 text-[#525C6E] hover:bg-[#FEF2F2] hover:text-[#DC2626]"
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>
                              </>
                            )}
                            {file.webViewLink && (
                              <a
                                href={file.webViewLink}
                                target="_blank"
                                rel="noreferrer"
                                aria-label={`Открыть ${file.name} в Google Диске`}
                                className="rounded p-1.5 text-[#525C6E] hover:bg-[#EEF1F5] hover:text-[#185ABD]"
                              >
                                <ExternalLink className="h-3.5 w-3.5" />
                              </a>
                            )}
                          </div>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </section>

        {/* Right Panel: Selected Context & AI Analysis */}
        <aside className="lg:col-span-5 space-y-5">
          <div className="rounded-lg border border-[#E2E5EC] bg-white p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h2 className="font-display text-sm font-semibold text-[#1E2430]">
                Файлы Омникора для анализа ({loadedFiles.length})
              </h2>
              <span className="text-[11px] text-[#64748B]">Google Docs · DOCX · MD · TXT</span>
            </div>

            {loadedFiles.length === 0 ? (
              <div className="rounded-md border border-dashed border-[#CBD5E1] bg-[#F8FAFC] p-4 text-xs leading-relaxed text-[#525C6E]">
                Нажмите «В анализ» рядом с одним или несколькими файлами вашего ТЗ Омникора в
                таблице слева — система прочитает их содержимое с Google Диска и подберёт
                оптимального «Франкенштейна» именно под вашу архитектуру.
              </div>
            ) : (
              <ul className="space-y-2">
                {loadedFiles.map((lf) => (
                  <li
                    key={lf.id}
                    className="flex items-start justify-between gap-2 rounded-md border border-[#E2E5EC] bg-[#F8FAFC] px-3 py-2 text-xs"
                  >
                    <div className="min-w-0">
                      <div className="font-medium text-[#1E2430] truncate">{lf.name}</div>
                      <div className="mt-0.5 font-mono text-[11px] tabular-nums text-[#64748B]">
                        {lf.content.length.toLocaleString('ru-RU')} симв.
                        {lf.truncated ? ' (обрезано до 30k)' : ''}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => onRemoveLoadedFile(lf.id)}
                      aria-label={`Убрать ${lf.name} из анализа`}
                      className="rounded p-1 text-[#64748B] hover:bg-[#E2E8F0] hover:text-[#1E2430]"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </li>
                ))}
              </ul>
            )}

            <div>
              <label
                htmlFor="omnicore-notes"
                className="block text-xs font-medium text-[#334155] mb-1.5"
              >
                Уточнения для анализа и подбора доноров
              </label>
              <textarea
                id="omnicore-notes"
                rows={3}
                value={customNotes}
                onChange={(e) => setCustomNotes(e.target.value)}
                className="w-full rounded-md border border-[#CBD5E1] bg-white p-2.5 text-xs leading-relaxed text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
              />
            </div>

            {analysisError && (
              <div
                role="alert"
                className="rounded-md border border-[#FECACA] bg-[#FEF2F2] px-3 py-2.5 text-xs text-[#991B1B]"
              >
                {analysisError}
              </div>
            )}

            <button
              type="button"
              disabled={loadedFiles.length === 0 || isAnalyzing}
              onClick={() => onRunAnalysis(customNotes)}
              className="w-full inline-flex items-center justify-center gap-2 rounded-md bg-[#185ABD] px-4 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] disabled:cursor-not-allowed disabled:opacity-50"
            >
              {isAnalyzing ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  <span>Анализируем Омникор и подбираем доноров...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" aria-hidden="true" />
                  <span>Проанализировать Омникор и адаптировать ТЗ</span>
                </>
              )}
            </button>
          </div>

          {analysisResult && (
            <div className="rounded-lg border border-[#E2E5EC] bg-white p-5 space-y-4">
              <div className="flex items-start justify-between gap-3">
                <div>
                  <h3 className="font-display text-sm font-semibold text-[#1E2430]">
                    Результат анализа вашего Омникора
                  </h3>
                  <div className="mt-1 text-xs text-[#525C6E]">
                    Стек: {analysisResult.detectedStack.join(' · ')}
                  </div>
                </div>
              </div>

              <p className="text-xs leading-relaxed text-[#334155]">{analysisResult.summary}</p>

              <div className="rounded-md border border-[#E2E5EC] bg-[#F8FAFC] p-3.5 text-xs space-y-2">
                <div className="font-semibold text-[#1E2430]">
                  Рекомендуемый профиль: {analysisResult.recommendedPreset}
                </div>
                <p className="text-[#475569] leading-relaxed">{analysisResult.presetRationale}</p>
                <div className="flex flex-wrap gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => onApplyRecommendedPreset(analysisResult.recommendedPreset)}
                    className="rounded border border-[#185ABD] bg-white px-3 py-1.5 text-xs font-medium text-[#185ABD] hover:bg-[#EFF6FF]"
                  >
                    Применить пресет доноров
                  </button>
                  <button
                    type="button"
                    onClick={onApplyAnalysisToTz}
                    className="rounded bg-[#185ABD] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#144A9C]"
                  >
                    Открыть обновлённое ТЗ
                  </button>
                </div>
              </div>

              {analysisResult.integrationPoints.length > 0 && (
                <div className="space-y-2">
                  <h4 className="text-xs font-semibold text-[#1E2430]">Ключевые точки интеграции</h4>
                  <ul className="space-y-1.5 text-xs text-[#334155]">
                    {analysisResult.integrationPoints.map((pt, i) => (
                      <li key={i} className="leading-relaxed">
                        <strong className="text-[#1E2430]">{pt.area}:</strong> {pt.approach}{' '}
                        <span className="text-[#525C6E]">({pt.donorSource})</span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          )}
        </aside>
      </div>
    </div>
  );
}
