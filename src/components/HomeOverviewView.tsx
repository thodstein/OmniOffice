import {
  ArrowRight,
  CheckCircle2,
  CircleAlert,
  FileText,
  FolderOpen,
  GitBranch,
  History,
  Layers,
} from 'lucide-react';
import { ARCHITECTURE_PRESETS } from '../data/donorCatalog';
import type {
  ArchitecturePreset,
  ArchitecturePresetId,
  GitHubDonor,
  OmniCoreAnalysisResult,
  RibbonTabId,
} from '../types/office';
import { calculateStackCoverage, type TzMetrics } from '../utils/tzBuilder';

interface HomeOverviewViewProps {
  hasDriveToken: boolean;
  activePreset: ArchitecturePreset;
  selectedDonors: GitHubDonor[];
  tzMetrics: TzMetrics;
  analysisResult: OmniCoreAnalysisResult | null;
  loadedDriveFilesCount: number;
  onSelectPreset: (presetId: ArchitecturePresetId) => void;
  onNavigateTab: (tab: RibbonTabId) => void;
  onSignIn: () => void;
}

export function HomeOverviewView({
  hasDriveToken,
  activePreset,
  selectedDonors,
  tzMetrics,
  analysisResult,
  loadedDriveFilesCount,
  onSelectPreset,
  onNavigateTab,
  onSignIn,
}: HomeOverviewViewProps) {
  const coverage = calculateStackCoverage(selectedDonors);
  const coveredCount = coverage.filter((c) => c.covered).length;

  return (
    <div className="mx-auto max-w-[1380px] p-6 space-y-8">
      {/* Hero Summary Row */}
      <section className="rounded-lg border border-[#E2E5EC] bg-white p-7">
        <div className="grid grid-cols-1 gap-8 lg:grid-cols-12 items-start">
          <div className="lg:col-span-8 space-y-4">
            <div className="text-xs font-medium text-[#525C6E]">
              Архитектурная студия · Личное приложение (лицензии open-source не ограничивают сборку)
            </div>
            <h1
              className="font-display text-2xl font-bold leading-snug tracking-tight text-[#1E2430] sm:text-3xl"
              style={{ textWrap: 'balance' }}
            >
              Гибридный MS Office («Франкенштейн») для интеграции в Омникор на Google Диске
            </h1>
            <p className="max-w-3xl text-sm leading-relaxed text-[#475569]">
              Здесь собраны проверенные open-source доноры с GitHub (Word, Excel, PowerPoint,
              конвертер OOXML, CRDT и Fluent Ribbon), полное техническое задание на {tzMetrics.sectionCount}{' '}
              разделов и живой коннектор к вашему Google Диску для анализа реальных файлов Омникора
              и сохранения готовой документации.
            </p>

            <div className="flex flex-wrap items-center gap-3 pt-1">
              {hasDriveToken ? (
                <button
                  type="button"
                  onClick={() => onNavigateTab('drive')}
                  className="inline-flex items-center gap-2 rounded-md bg-[#185ABD] px-4 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap shrink-0"
                >
                  <FolderOpen className="h-4 w-4" aria-hidden="true" />
                  <span>Открыть Омникор на Google Диске</span>
                </button>
              ) : (
                <button
                  type="button"
                  onClick={onSignIn}
                  className="inline-flex items-center gap-2 rounded-md bg-[#185ABD] px-4 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap shrink-0"
                >
                  <FolderOpen className="h-4 w-4" aria-hidden="true" />
                  <span>Подключить Google Диск для анализа Омникора</span>
                </button>
              )}

              <button
                type="button"
                onClick={() => onNavigateTab('tz')}
                className="inline-flex items-center gap-2 rounded-md border border-[#CBD5E1] bg-white px-4 py-2.5 text-xs font-semibold text-[#1E2430] transition-colors hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
              >
                <FileText className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
                <span>Перейти к полному ТЗ</span>
              </button>

              <button
                type="button"
                onClick={() => onNavigateTab('prototype')}
                className="inline-flex items-center gap-2 rounded-md border border-[#CBD5E1] bg-white px-4 py-2.5 text-xs font-semibold text-[#1E2430] transition-colors hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
              >
                <Layers className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
                <span>Открыть Офис (Word / Excel / PPT)</span>
              </button>
            </div>
          </div>

          {/* Compact Key Metrics Panel */}
          <div className="lg:col-span-4 border-t pt-5 lg:border-t-0 lg:border-l border-[#E2E5EC] lg:pl-7 lg:pt-0 space-y-3.5">
            <div className="text-xs font-semibold text-[#1E2430]">Текущая конфигурация сборки</div>
            <dl className="grid grid-cols-2 gap-3 text-xs">
              <div>
                <dt className="text-[#525C6E]">Доноры GitHub</dt>
                <dd className="mt-0.5 font-mono text-lg font-semibold tabular-nums text-[#1E2430]">
                  {selectedDonors.length}
                </dd>
              </div>
              <div>
                <dt className="text-[#525C6E]">Покрытие модулей</dt>
                <dd className="mt-0.5 font-mono text-lg font-semibold tabular-nums text-[#107C41]">
                  {coveredCount}/6
                </dd>
              </div>
              <div>
                <dt className="text-[#525C6E]">Объём ТЗ</dt>
                <dd className="mt-0.5 font-mono text-lg font-semibold tabular-nums text-[#1E2430]">
                  {tzMetrics.wordCount.toLocaleString('ru-RU')} сл.
                </dd>
              </div>
              <div>
                <dt className="text-[#525C6E]">Файлы Омникора</dt>
                <dd className="mt-0.5 font-mono text-lg font-semibold tabular-nums text-[#185ABD]">
                  {loadedDriveFilesCount}
                </dd>
              </div>
            </dl>
            <div className="border-t border-[#E2E5EC] pt-3 text-xs text-[#525C6E]">
              {analysisResult
                ? 'ТЗ обогащено по результатам анализа ваших файлов с Google Диска.'
                : hasDriveToken
                  ? 'Google Диск подключён — выберите файлы Омникора во вкладке «Омникор (Диск)».'
                  : 'Для персонализации ТЗ под ваш Омникор подключите Google Диск.'}
            </div>
          </div>
        </div>
      </section>

      {/* 3 Architectural Frankenstein Variants */}
      <section className="space-y-4">
        <div className="flex flex-wrap items-end justify-between gap-4">
          <div>
            <h2 className="font-display text-lg font-semibold text-[#1E2430]">
              Три варианта архитектуры «Франкенштейна»
            </h2>
            <p className="mt-0.5 text-xs text-[#525C6E]">
              Выберите базовую сборку — ТЗ и список извлекаемых модулей с GitHub пересчитаются
              автоматически.
            </p>
          </div>
          <button
            type="button"
            onClick={() => onNavigateTab('donors')}
            className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#185ABD] hover:underline"
          >
            <span>Настроить доноров вручную</span>
            <ArrowRight className="h-3.5 w-3.5" aria-hidden="true" />
          </button>
        </div>

        <div className="grid grid-cols-1 gap-5 lg:grid-cols-3">
          {ARCHITECTURE_PRESETS.map((preset) => {
            const isSelected = preset.id === activePreset.id;
            return (
              <div
                key={preset.id}
                className={`flex flex-col justify-between rounded-lg border bg-white p-6 transition-colors ${
                  isSelected ? 'border-[#185ABD] ring-1 ring-[#185ABD]/20' : 'border-[#E2E5EC]'
                }`}
              >
                <div className="space-y-3">
                  <div className="flex items-start justify-between gap-2">
                    <h3 className="font-display text-sm font-semibold text-[#1E2430]">
                      {preset.name}
                    </h3>
                    {isSelected && (
                      <span className="text-xs font-semibold text-[#185ABD] whitespace-nowrap shrink-0">
                        Активен
                      </span>
                    )}
                  </div>
                  <div className="font-mono text-[11px] text-[#525C6E]">{preset.subtitle}</div>
                  <p className="text-xs leading-relaxed text-[#334155]">{preset.summary}</p>

                  <dl className="space-y-1.5 border-t border-[#EEF1F5] pt-3 text-xs">
                    <div className="flex justify-between gap-3">
                      <dt className="text-[#525C6E]">OOXML:</dt>
                      <dd className="text-right font-medium text-[#1E2430]">{preset.ooxmlFidelity}</dd>
                    </div>
                    <div className="flex justify-between gap-3">
                      <dt className="text-[#525C6E]">Инфраструктура:</dt>
                      <dd className="text-right font-medium text-[#1E2430]">{preset.bundleWeight}</dd>
                    </div>
                    <div className="flex justify-between gap-3">
                      <dt className="text-[#525C6E]">Оффлайн:</dt>
                      <dd className="text-right font-medium text-[#1E2430]">{preset.offlineSupport}</dd>
                    </div>
                  </dl>
                </div>

                <div className="mt-5 pt-3 border-t border-[#EEF1F5]">
                  <button
                    type="button"
                    onClick={() => onSelectPreset(preset.id)}
                    className={`w-full rounded-md px-3.5 py-2 text-xs font-semibold transition-colors ${
                      isSelected
                        ? 'bg-[#EFF6FF] text-[#185ABD]'
                        : 'border border-[#CBD5E1] bg-white text-[#1E2430] hover:bg-[#F8FAFC]'
                    }`}
                  >
                    {isSelected ? 'Выбрано в текущем ТЗ' : 'Выбрать этот вариант'}
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* Subsystem Coverage + Quick Workflow Cards */}
      <section className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <div className="lg:col-span-7 rounded-lg border border-[#E2E5EC] bg-white p-6 space-y-4">
          <div className="flex items-center justify-between">
            <h2 className="font-display text-sm font-semibold text-[#1E2430]">
              Покрытие подсистем гибридного MS Office
            </h2>
            <span className="font-mono text-xs tabular-nums text-[#525C6E]">
              {coveredCount} из 6 закрыто
            </span>
          </div>

          <div className="divide-y divide-[#EEF1F5]">
            {coverage.map((item) => (
              <div key={item.key} className="flex items-center justify-between gap-4 py-2.5 text-xs">
                <div className="flex items-center gap-2.5">
                  {item.covered ? (
                    <CheckCircle2 className="h-4 w-4 shrink-0 text-[#16A34A]" aria-hidden="true" />
                  ) : (
                    <CircleAlert className="h-4 w-4 shrink-0 text-[#D97706]" aria-hidden="true" />
                  )}
                  <span className="font-medium text-[#1E2430]">{item.label}</span>
                </div>
                <span className="text-right text-[#525C6E] truncate max-w-[300px]">
                  {item.covered ? item.donors.join(' · ') : 'Не выбран донор'}
                </span>
              </div>
            ))}
          </div>
        </div>

        <div className="lg:col-span-5 rounded-lg border border-[#E2E5EC] bg-white p-6 space-y-4">
          <h2 className="font-display text-sm font-semibold text-[#1E2430]">
            Быстрые переходы по рабочей студии
          </h2>

          <div className="divide-y divide-[#EEF1F5]">
            <button
              type="button"
              onClick={() => onNavigateTab('donors')}
              className="flex w-full items-center justify-between gap-3 py-3 text-left hover:bg-[#F8FAFC] px-2 -mx-2 rounded transition-colors"
            >
              <div className="flex items-center gap-3">
                <GitBranch className="h-4 w-4 shrink-0 text-[#107C41]" aria-hidden="true" />
                <div>
                  <div className="text-xs font-semibold text-[#1E2430]">
                    Каталог GitHub-доноров и поиск новых
                  </div>
                  <div className="text-[11px] text-[#525C6E]">
                    14 разобранных репозиториев + поиск через Google Search
                  </div>
                </div>
              </div>
              <ArrowRight className="h-4 w-4 shrink-0 text-[#94A3B8]" />
            </button>

            <button
              type="button"
              onClick={() => onNavigateTab('tz')}
              className="flex w-full items-center justify-between gap-3 py-3 text-left hover:bg-[#F8FAFC] px-2 -mx-2 rounded transition-colors"
            >
              <div className="flex items-center gap-3">
                <FileText className="h-4 w-4 shrink-0 text-[#185ABD]" aria-hidden="true" />
                <div>
                  <div className="text-xs font-semibold text-[#1E2430]">
                    Редактор полного ТЗ ({tzMetrics.sectionCount} разделов)
                  </div>
                  <div className="text-[11px] text-[#525C6E]">
                    Правка разделов, AI-доработка и экспорт в Google Диск / .md / .html
                  </div>
                </div>
              </div>
              <ArrowRight className="h-4 w-4 shrink-0 text-[#94A3B8]" />
            </button>

            <button
              type="button"
              onClick={() => onNavigateTab('versions')}
              className="flex w-full items-center justify-between gap-3 py-3 text-left hover:bg-[#F8FAFC] px-2 -mx-2 rounded transition-colors"
            >
              <div className="flex items-center gap-3">
                <History className="h-4 w-4 shrink-0 text-[#464775]" aria-hidden="true" />
                <div>
                  <div className="text-xs font-semibold text-[#1E2430]">
                    История версий и CRDT-синхронизация
                  </div>
                  <div className="text-[11px] text-[#525C6E]">
                    Просмотр ревизий Google Диска и спецификация одновременного редактирования
                  </div>
                </div>
              </div>
              <ArrowRight className="h-4 w-4 shrink-0 text-[#94A3B8]" />
            </button>
          </div>
        </div>
      </section>
    </div>
  );
}
