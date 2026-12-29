import { useState } from 'react';
import {
  Check,
  CheckCircle2,
  CircleAlert,
  ExternalLink,
  Loader2,
  Plus,
  Search,
  Sparkles,
} from 'lucide-react';
import { ARCHITECTURE_PRESETS, DONOR_CATEGORIES, GITHUB_DONORS } from '../data/donorCatalog';
import type {
  ArchitecturePresetId,
  DonorCategory,
  DonorSearchResult,
  GitHubDonor,
} from '../types/office';
import { calculateStackCoverage, filterDonors } from '../utils/tzBuilder';

interface DonorCatalogViewProps {
  selectedDonorIds: string[];
  activePresetId: ArchitecturePresetId;
  onToggleDonor: (donorId: string) => void;
  onSelectPreset: (presetId: ArchitecturePresetId) => void;
  omnicoreSummary?: string;
}

export function DonorCatalogView({
  selectedDonorIds,
  activePresetId,
  onToggleDonor,
  onSelectPreset,
  omnicoreSummary,
}: DonorCatalogViewProps) {
  const [category, setCategory] = useState<DonorCategory | 'all'>('all');
  const [searchQuery, setSearchQuery] = useState('');

  const [aiQuery, setAiQuery] = useState('');
  const [aiSearching, setAiSearching] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [aiResult, setAiResult] = useState<DonorSearchResult | null>(null);

  const selectedSet = new Set(selectedDonorIds);
  const selectedDonors = GITHUB_DONORS.filter((d) => selectedSet.has(d.id));
  const filteredDonors = filterDonors(GITHUB_DONORS, category, searchQuery);
  const coverage = calculateStackCoverage(selectedDonors);

  const handleSearchGithubAi = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aiQuery.trim()) return;
    setAiSearching(true);
    setAiError(null);
    try {
      const res = await fetch('/api/search-donors', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          query: aiQuery,
          module: category,
          omnicoreContext: omnicoreSummary || '',
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Не удалось выполнить поиск доноров.');
      }
      setAiResult(data as DonorSearchResult);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Ошибка поиска на GitHub.');
    } finally {
      setAiSearching(false);
    }
  };

  return (
    <div className="mx-auto max-w-[1380px] p-6 space-y-6">
      {/* Header + Preset Switcher */}
      <section className="rounded-lg border border-[#E2E5EC] bg-white p-6 space-y-5">
        <div className="flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <h1 className="font-display text-lg font-semibold text-[#1E2430]">
              Конструктор «Франкенштейна»: Open-Source доноры с GitHub
            </h1>
            <p className="mt-0.5 text-xs text-[#525C6E]">
              Лицензия не имеет значения (личное приложение) — выбирайте сильнейшие подсистемы из
              разных репозиториев. ТЗ автоматически подстраивается под выбранный стек.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-1.5 rounded-md bg-[#F1F5F9] p-1">
            {ARCHITECTURE_PRESETS.map((preset) => (
              <button
                key={preset.id}
                type="button"
                onClick={() => onSelectPreset(preset.id)}
                className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  activePresetId === preset.id
                    ? 'bg-white text-[#185ABD] shadow-xs font-semibold'
                    : 'text-[#525C6E] hover:text-[#1E2430]'
                }`}
              >
                {preset.name.split(':')[0]}
              </button>
            ))}
          </div>
        </div>

        {/* Coverage Strip */}
        <div className="grid grid-cols-2 gap-3 border-t border-[#EEF1F5] pt-4 sm:grid-cols-3 lg:grid-cols-6">
          {coverage.map((item) => (
            <div key={item.key} className="space-y-1">
              <div className="flex items-center gap-1.5 text-xs font-medium text-[#1E2430]">
                {item.covered ? (
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-[#16A34A]" aria-hidden="true" />
                ) : (
                  <CircleAlert className="h-3.5 w-3.5 shrink-0 text-[#D97706]" aria-hidden="true" />
                )}
                <span className="truncate">{item.shortLabel}</span>
              </div>
              <div className="truncate text-[11px] text-[#525C6E]" title={item.donors.join(', ')}>
                {item.covered ? item.donors.join(', ') : 'Не закрыто'}
              </div>
            </div>
          ))}
        </div>
      </section>

      {/* Filter & Search Bar */}
      <div className="flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
        <div className="flex items-center gap-1 overflow-x-auto rounded-md bg-[#E8ECF2] p-1">
          {DONOR_CATEGORIES.map((cat) => (
            <button
              key={cat.id}
              type="button"
              onClick={() => setCategory(cat.id)}
              className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                category === cat.id
                  ? 'bg-white text-[#185ABD] shadow-xs font-semibold'
                  : 'text-[#475569] hover:text-[#1E2430]'
              }`}
            >
              {cat.label}
            </button>
          ))}
        </div>

        <div className="relative shrink-0">
          <Search
            className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#64748B]"
            aria-hidden="true"
          />
          <input
            type="search"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Фильтр по названию, языку, модулю..."
            aria-label="Фильтр доноров GitHub"
            className="h-9 w-full md:w-64 rounded-md border border-[#CBD5E1] bg-white pl-8 pr-3 text-xs text-[#1E2430] placeholder:text-[#94A3B8] focus:border-[#185ABD] focus:outline-none"
          />
        </div>
      </div>

      {/* Donor Grid */}
      {filteredDonors.length === 0 ? (
        <div className="rounded-lg border border-[#E2E5EC] bg-white p-10 text-center text-sm text-[#525C6E]">
          По фильтру «{searchQuery}» доноров не найдено. Сбросьте поиск или воспользуйтесь
          AI-поиском по GitHub ниже.
        </div>
      ) : (
        <div className="grid grid-cols-1 gap-5 lg:grid-cols-2">
          {filteredDonors.map((donor: GitHubDonor) => {
            const isSelected = selectedSet.has(donor.id);
            return (
              <article
                key={donor.id}
                className={`flex flex-col justify-between rounded-lg border bg-white p-5 transition-colors ${
                  isSelected ? 'border-[#185ABD]' : 'border-[#E2E5EC]'
                }`}
              >
                <div className="space-y-3.5">
                  <div className="flex items-start justify-between gap-3">
                    <div className="min-w-0">
                      <h2 className="font-display text-sm font-semibold text-[#1E2430]">
                        {donor.name}
                      </h2>
                      <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-[#525C6E]">
                        <a
                          href={donor.url}
                          target="_blank"
                          rel="noreferrer"
                          className="inline-flex items-center gap-1 font-mono text-[11px] text-[#185ABD] hover:underline"
                        >
                          <span>{donor.repo}</span>
                          <ExternalLink className="h-3 w-3" aria-hidden="true" />
                        </a>
                        <span aria-hidden="true">·</span>
                        <span>{donor.categoryLabel}</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono text-[11px] tabular-nums">
                          {donor.starsApprox} звёзд
                        </span>
                        <span aria-hidden="true">·</span>
                        <span>{donor.language}</span>
                        <span aria-hidden="true">·</span>
                        <span>{donor.license}</span>
                      </div>
                    </div>

                    <button
                      type="button"
                      onClick={() => onToggleDonor(donor.id)}
                      aria-pressed={isSelected}
                      className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                        isSelected
                          ? 'bg-[#185ABD] text-white hover:bg-[#144A9C]'
                          : 'border border-[#CBD5E1] bg-white text-[#1E2430] hover:bg-[#F8FAFC]'
                      }`}
                    >
                      {isSelected ? (
                        <>
                          <Check className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>В стеке</span>
                        </>
                      ) : (
                        <>
                          <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>Взять донора</span>
                        </>
                      )}
                    </button>
                  </div>

                  <p className="text-xs leading-relaxed text-[#334155]">
                    <strong className="text-[#1E2430]">Роль:</strong> {donor.roleInFrankenstein}
                  </p>

                  <div className="space-y-1.5 border-t border-[#EEF1F5] pt-3">
                    <div className="text-[11px] font-semibold text-[#1E2430]">
                      Что именно извлекаем из репозитория:
                    </div>
                    <ul className="space-y-1 text-xs text-[#475569]">
                      {donor.extractableParts.map((part, idx) => (
                        <li key={idx} className="leading-relaxed">
                          • {part}
                        </li>
                      ))}
                    </ul>
                  </div>
                </div>

                <div className="mt-4 flex flex-wrap items-center justify-between gap-2 border-t border-[#EEF1F5] pt-3 text-[11px] text-[#525C6E]">
                  <span>Сложность стыковки: {donor.integrationDifficulty}</span>
                  <span className="truncate max-w-[340px]" title={donor.caveats[0]}>
                    Нюанс: {donor.caveats[0]}
                  </span>
                </div>
              </article>
            );
          })}
        </div>
      )}

      {/* Live GitHub Donor Search with Gemini + Google Search Grounding */}
      <section className="rounded-lg border border-[#E2E5EC] bg-white p-6 space-y-4">
        <div>
          <h2 className="font-display text-sm font-semibold text-[#1E2430]">
            Найти дополнительных доноров на GitHub (живой поиск + AI)
          </h2>
          <p className="mt-0.5 text-xs text-[#525C6E]">
            Опишите нужную фичу (например: «редактор диаграмм Visio», «конвертер DOCX в PDF на Rust»,
            «движок макросов Python/JS для таблиц») — система проверит актуальные open-source
            репозитории.
          </p>
        </div>

        <form onSubmit={handleSearchGithubAi} className="flex flex-col gap-2.5 sm:flex-row">
          <input
            type="text"
            value={aiQuery}
            onChange={(e) => setAiQuery(e.target.value)}
            placeholder="Например: open-source редактор схем и диаграмм как Visio для встраивания в MS Office Ribbon"
            aria-label="Запрос для поиска GitHub доноров"
            className="flex-1 rounded-md border border-[#CBD5E1] bg-white px-3.5 py-2 text-xs text-[#1E2430] placeholder:text-[#94A3B8] focus:border-[#185ABD] focus:outline-none"
          />
          <button
            type="submit"
            disabled={aiSearching || !aiQuery.trim()}
            className="inline-flex items-center justify-center gap-2 rounded-md bg-[#185ABD] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap shrink-0 disabled:opacity-50"
          >
            {aiSearching ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                <span>Ищем на GitHub...</span>
              </>
            ) : (
              <>
                <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Найти доноров</span>
              </>
            )}
          </button>
        </form>

        {aiError && (
          <div
            role="alert"
            className="rounded-md border border-[#FECACA] bg-[#FEF2F2] px-4 py-2.5 text-xs text-[#991B1B]"
          >
            {aiError}
          </div>
        )}

        {aiResult && (
          <div className="space-y-4 rounded-md border border-[#E2E5EC] bg-[#F8FAFC] p-5">
            <div className="whitespace-pre-wrap text-xs leading-relaxed text-[#1E2430]">
              {aiResult.answer}
            </div>
            {aiResult.sources.length > 0 && (
              <div className="border-t border-[#E2E5EC] pt-3 space-y-1.5">
                <div className="text-[11px] font-semibold text-[#525C6E]">
                  Проверенные источники и ссылки:
                </div>
                <div className="flex flex-wrap gap-x-4 gap-y-1.5">
                  {aiResult.sources.map((src, idx) => (
                    <a
                      key={idx}
                      href={src.url}
                      target="_blank"
                      rel="noreferrer"
                      className="inline-flex items-center gap-1 text-xs text-[#185ABD] hover:underline"
                    >
                      <span>{src.title || src.url}</span>
                      <ExternalLink className="h-3 w-3 shrink-0" aria-hidden="true" />
                    </a>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
