import type { User } from 'firebase/auth';
import {
  CloudUpload,
  Command,
  Download,
  FileArchive,
  FileCode2,
  LogOut,
  Printer,
  RefreshCw,
  RotateCcw,
  Sparkles,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { RibbonTabId } from '../types/office';

interface RibbonHeaderProps {
  activeTab: RibbonTabId;
  onSelectTab: (tab: RibbonTabId) => void;
  user: User | null;
  hasDriveToken: boolean;
  onSignIn: () => void;
  onSignOut: () => void;
  isSigningIn: boolean;
  documentTitle: string;
  onExportMarkdown: () => void;
  onExportHtml: () => void;
  onDownloadOmniOfficeZip: () => void;
  onPrintTz: () => void;
  onSaveToDrive: () => void;
  onResetTzFromStack: () => void;
  onOpenCommandPalette: () => void;
  onRefreshDrive?: () => void;
  isDriveLoading?: boolean;
  tzZoom: number;
  onChangeZoom: (next: number) => void;
  selectedDonorCount: number;
  hasAnalysis: boolean;
}

const RIBBON_TABS: Array<{ id: RibbonTabId; label: string }> = [
  { id: 'home', label: 'Главная' },
  { id: 'prototype', label: 'Офис (Word/Excel/PPT)' },
  { id: 'tz', label: 'Техническое задание' },
  { id: 'donors', label: 'Доноры GitHub' },
  { id: 'drive', label: 'Омникор (Диск)' },
  { id: 'versions', label: 'История версий' },
];

export function RibbonHeader({
  activeTab,
  onSelectTab,
  user,
  hasDriveToken,
  onSignIn,
  onSignOut,
  isSigningIn,
  documentTitle,
  onExportMarkdown,
  onExportHtml,
  onDownloadOmniOfficeZip,
  onPrintTz,
  onSaveToDrive,
  onResetTzFromStack,
  onOpenCommandPalette,
  onRefreshDrive,
  isDriveLoading = false,
  tzZoom,
  onChangeZoom,
  selectedDonorCount,
  hasAnalysis,
}: RibbonHeaderProps) {
  return (
    <header className="no-print sticky top-0 z-30 border-b border-[#D8DDE6] bg-white">
      {/* Row 1: MS Office Top Title Bar */}
      <div className="flex h-11 items-center justify-between gap-3 bg-[#185ABD] px-4 text-white">
        <div className="flex items-center gap-3 min-w-0">
          <span className="flex h-6 w-6 shrink-0 items-center justify-center rounded bg-white/15 font-display text-xs font-bold text-white">
            O
          </span>
          <span className="font-display text-sm font-semibold tracking-tight whitespace-nowrap shrink-0">
            OmniOffice
          </span>
          <span className="hidden sm:inline text-white/40" aria-hidden="true">
            |
          </span>
          <span className="hidden sm:inline truncate text-xs text-white/90">{documentTitle}</span>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onOpenCommandPalette}
            aria-label="Открыть командную палитру Ctrl+K"
            className="inline-flex items-center gap-1.5 rounded bg-white/12 px-2.5 py-1 text-xs font-medium text-white transition-colors hover:bg-white/22 whitespace-nowrap shrink-0"
          >
            <Command className="h-3.5 w-3.5" aria-hidden="true" />
            <span className="hidden md:inline">Команды</span>
            <kbd className="font-mono text-[10px] opacity-85">Ctrl+K</kbd>
          </button>

          {hasDriveToken && user ? (
            <div className="flex items-center gap-2">
              <span className="hidden lg:inline text-xs text-white/90 whitespace-nowrap">
                {user.displayName || user.email}
              </span>
              <button
                type="button"
                onClick={onSignOut}
                aria-label="Выйти из Google аккаунта"
                className="inline-flex items-center gap-1.5 rounded bg-white/12 px-2.5 py-1 text-xs font-medium text-white transition-colors hover:bg-white/22 whitespace-nowrap shrink-0"
              >
                <LogOut className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Выйти</span>
              </button>
            </div>
          ) : (
            <button
              type="button"
              onClick={onSignIn}
              disabled={isSigningIn}
              className="rounded bg-white px-3 py-1 text-xs font-semibold text-[#185ABD] transition-colors hover:bg-[#EEF4FC] whitespace-nowrap shrink-0 disabled:opacity-60"
            >
              {isSigningIn ? 'Подключение...' : 'Подключить Диск'}
            </button>
          )}
        </div>
      </div>

      {/* Row 2: MS Office Ribbon Tabs */}
      <div className="flex items-center justify-between gap-4 border-b border-[#E2E5EC] bg-[#F8FAFC] px-3 overflow-x-auto">
        <nav aria-label="Вкладки ленты OmniOffice" className="flex items-center gap-1" role="tablist">
          {RIBBON_TABS.map((tab) => {
            const isActive = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                role="tab"
                aria-selected={isActive}
                onClick={() => onSelectTab(tab.id)}
                className={`relative px-3.5 py-2.5 text-[13px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                  isActive
                    ? 'text-[#185ABD] font-semibold bg-white'
                    : 'text-[#475569] hover:bg-[#EEF1F5] hover:text-[#1E2430]'
                }`}
              >
                {tab.label}
                {isActive && (
                  <span
                    className="absolute bottom-0 left-2 right-2 h-[2.5px] rounded-t bg-[#185ABD]"
                    aria-hidden="true"
                  />
                )}
              </button>
            );
          })}
        </nav>

        <div className="hidden xl:flex items-center gap-2 text-xs text-[#525C6E] whitespace-nowrap shrink-0 pr-2">
          <span>Windows + Android</span>
          <span aria-hidden="true">·</span>
          <span className="tabular-nums">Доноров: {selectedDonorCount}</span>
          <span aria-hidden="true">·</span>
          <span>{hasAnalysis ? 'Омникор проанализирован' : 'Без зависимости от Google'}</span>
        </div>
      </div>

      {/* Row 3: Contextual Command Ribbon */}
      <div className="flex items-center gap-2 bg-white px-4 py-2 text-xs overflow-x-auto">
        {/* Group 1: Save & Export Package */}
        <div className="flex items-center gap-1 pr-3 border-r border-[#E2E5EC] shrink-0">
          <button
            type="button"
            onClick={onSaveToDrive}
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#185ABD] transition-colors hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
          >
            <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
            <span>В папку OmniOffice (Диск)</span>
          </button>

          <button
            type="button"
            onClick={onDownloadOmniOfficeZip}
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#107C41] transition-colors hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
          >
            <FileArchive className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Скачать OmniOffice (.zip)</span>
          </button>

          <a
            href="/api/download-source-zip"
            download="OmniOffice_SourceCode.zip"
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#464775] transition-colors hover:bg-[#F3F0FF] whitespace-nowrap shrink-0"
          >
            <FileCode2 className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Исходный код (.zip)</span>
          </a>

          <button
            type="button"
            onClick={onExportMarkdown}
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] transition-colors hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>ТЗ .md</span>
          </button>

          <button
            type="button"
            onClick={onExportHtml}
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] transition-colors hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
          >
            <FileCode2 className="h-3.5 w-3.5" aria-hidden="true" />
            <span>ТЗ .html</span>
          </button>

          <button
            type="button"
            onClick={onPrintTz}
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] transition-colors hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
          >
            <Printer className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Печать / PDF</span>
          </button>
        </div>

        {/* Group 2: Contextual Controls */}
        <div
          className={`flex items-center gap-1 shrink-0 ${
            activeTab === 'tz' ? 'pr-3 border-r border-[#E2E5EC]' : ''
          }`}
        >
          <button
            type="button"
            onClick={onResetTzFromStack}
            className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] transition-colors hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Пересобрать ТЗ</span>
          </button>

          {activeTab === 'drive' && onRefreshDrive && hasDriveToken && (
            <button
              type="button"
              onClick={onRefreshDrive}
              disabled={isDriveLoading}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] transition-colors hover:bg-[#F3F4F6] whitespace-nowrap shrink-0 disabled:opacity-50"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 ${isDriveLoading ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span>Обновить Диск</span>
            </button>
          )}

          {activeTab !== 'drive' && (
            <button
              type="button"
              onClick={() => onSelectTab('drive')}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] transition-colors hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
            >
              <Sparkles className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
              <span>Анализ Омникора</span>
            </button>
          )}
        </div>

        {/* Group 3: Document Zoom */}
        {activeTab === 'tz' && (
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => onChangeZoom(Math.max(80, tzZoom - 10))}
              aria-label="Уменьшить масштаб документа"
              className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6]"
            >
              <ZoomOut className="h-3.5 w-3.5" />
            </button>
            <span className="font-mono text-xs tabular-nums text-[#334155] w-10 text-center">
              {tzZoom}%
            </span>
            <button
              type="button"
              onClick={() => onChangeZoom(Math.min(130, tzZoom + 10))}
              aria-label="Увеличить масштаб документа"
              className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6]"
            >
              <ZoomIn className="h-3.5 w-3.5" />
            </button>
          </div>
        )}
      </div>
    </header>
  );
}
