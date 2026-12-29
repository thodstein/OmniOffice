import { useState } from 'react';
import { BookOpen, Edit3, Loader2, Sparkles } from 'lucide-react';
import type { ArchitecturePreset, GitHubDonor, TzSection } from '../types/office';

interface TzDocumentViewProps {
  sections: TzSection[];
  activeSectionId: string;
  onSelectSection: (sectionId: string) => void;
  onUpdateSectionContent: (sectionId: string, nextContent: string) => void;
  activePreset: ArchitecturePreset;
  selectedDonors: GitHubDonor[];
  omnicoreSummary?: string;
  zoomPercent: number;
}

export function TzDocumentView({
  sections,
  activeSectionId,
  onSelectSection,
  onUpdateSectionContent,
  activePreset,
  selectedDonors,
  omnicoreSummary,
  zoomPercent,
}: TzDocumentViewProps) {
  const [editMode, setEditMode] = useState(false);
  const [refinePrompt, setRefinePrompt] = useState('');
  const [isRefining, setIsRefining] = useState(false);
  const [refineError, setRefineError] = useState<string | null>(null);

  const activeSection = sections.find((s) => s.id === activeSectionId) || sections[0];

  const handleRefineSection = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeSection || !refinePrompt.trim()) return;
    setIsRefining(true);
    setRefineError(null);
    try {
      const res = await fetch('/api/refine-tz-section', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sectionTitle: `${activeSection.number}. ${activeSection.title}`,
          currentContent: activeSection.content,
          instruction: refinePrompt,
          omnicoreSummary: omnicoreSummary || '',
          selectedDonors: selectedDonors.map((d) => `${d.name} (${d.repo})`),
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Не удалось доработать раздел ТЗ.');
      }
      onUpdateSectionContent(activeSection.id, data.content);
      setRefinePrompt('');
    } catch (err) {
      setRefineError(err instanceof Error ? err.message : 'Ошибка доработки раздела.');
    } finally {
      setIsRefining(false);
    }
  };

  return (
    <div className="mx-auto flex max-w-[1440px] flex-col lg:flex-row min-h-[calc(100vh-180px)]">
      {/* Left Navigation Pane (MS Word Document Outline) */}
      <aside className="no-print w-full lg:w-72 shrink-0 border-b lg:border-b-0 lg:border-r border-[#E2E5EC] bg-[#F8FAFC] p-4">
        <div className="flex items-center justify-between gap-2 mb-3">
          <h2 className="font-display text-xs font-semibold text-[#1E2430] whitespace-nowrap">
            Разделы ТЗ ({sections.length})
          </h2>
          <div className="flex items-center rounded bg-[#E2E8F0] p-0.5 text-[11px]">
            <button
              type="button"
              onClick={() => setEditMode(false)}
              className={`inline-flex items-center gap-1 rounded px-2 py-1 font-medium transition-colors ${
                !editMode ? 'bg-white text-[#185ABD] shadow-xs' : 'text-[#475569]'
              }`}
            >
              <BookOpen className="h-3 w-3" aria-hidden="true" />
              <span>Чтение</span>
            </button>
            <button
              type="button"
              onClick={() => setEditMode(true)}
              className={`inline-flex items-center gap-1 rounded px-2 py-1 font-medium transition-colors ${
                editMode ? 'bg-white text-[#185ABD] shadow-xs' : 'text-[#475569]'
              }`}
            >
              <Edit3 className="h-3 w-3" aria-hidden="true" />
              <span>Правка</span>
            </button>
          </div>
        </div>

        <nav aria-label="Разделы технического задания" className="space-y-1">
          {sections.map((sec) => {
            const isSelected = sec.id === activeSection?.id;
            return (
              <button
                key={sec.id}
                type="button"
                onClick={() => {
                  onSelectSection(sec.id);
                  const el = document.getElementById(sec.id);
                  if (el) {
                    el.scrollIntoView({ behavior: 'smooth', block: 'start' });
                  }
                }}
                className={`w-full rounded-md px-2.5 py-2 text-left text-xs transition-colors ${
                  isSelected
                    ? 'bg-white font-semibold text-[#185ABD] border border-[#D4E2F7]'
                    : 'text-[#334155] hover:bg-[#EEF1F5]'
                }`}
              >
                <div className="flex items-baseline gap-2">
                  <span className="font-mono text-[11px] tabular-nums text-[#64748B]">
                    {sec.number}.
                  </span>
                  <span className="line-clamp-2">{sec.title}</span>
                </div>
              </button>
            );
          })}
        </nav>

        {/* AI Section Refinement Tool */}
        {activeSection && (
          <div className="mt-6 border-t border-[#E2E5EC] pt-4 space-y-2.5">
            <div className="text-xs font-semibold text-[#1E2430]">
              Доработать раздел {activeSection.number} с AI
            </div>
            <form onSubmit={handleRefineSection} className="space-y-2">
              <textarea
                rows={3}
                value={refinePrompt}
                onChange={(e) => setRefinePrompt(e.target.value)}
                placeholder="Например: добавь требования к горячим клавишам Excel и таблице сравнения форматов..."
                aria-label="Инструкция по доработке выбранного раздела ТЗ"
                className="w-full rounded-md border border-[#CBD5E1] bg-white p-2 text-xs text-[#1E2430] placeholder:text-[#94A3B8] focus:border-[#185ABD] focus:outline-none"
              />
              {refineError && (
                <div role="alert" className="text-[11px] text-[#DC2626]">
                  {refineError}
                </div>
              )}
              <button
                type="submit"
                disabled={isRefining || !refinePrompt.trim()}
                className="w-full inline-flex items-center justify-center gap-1.5 rounded-md bg-[#185ABD] px-3 py-2 text-xs font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
              >
                {isRefining ? (
                  <>
                    <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                    <span>Обновляем раздел...</span>
                  </>
                ) : (
                  <>
                    <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Уточнить раздел {activeSection.number}</span>
                  </>
                )}
              </button>
            </form>
          </div>
        )}
      </aside>

      {/* MS Word Page Sheet Canvas */}
      <div className="flex-1 overflow-y-auto bg-[#F3F4F6] p-4 sm:p-8">
        <div
          className="tz-print-sheet mx-auto bg-white border border-[#D8DDE6] shadow-xs px-6 py-8 sm:px-14 sm:py-12 transition-transform origin-top"
          style={{
            maxWidth: '880px',
            transform: zoomPercent === 100 ? undefined : `scale(${zoomPercent / 100})`,
          }}
        >
          {/* Formal TZ Document Header */}
          <div className="border-b-2 border-[#185ABD] pb-6 mb-8 space-y-2">
            <div className="text-xs font-medium text-[#525C6E]">
              Техническое задание · Редакция для личного использования в экосистеме Омникор
            </div>
            <h1 className="font-display text-2xl font-bold leading-tight text-[#1E2430] sm:text-3xl">
              Интеграция гибридного офисного пакета («OmniOffice») в Омникор на Google Диске
            </h1>
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 pt-2 text-xs text-[#525C6E]">
              <span>Профиль: {activePreset.name}</span>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">Доноров: {selectedDonors.length}</span>
              <span aria-hidden="true">·</span>
              <span>Интерфейс: MS Office Fluent Ribbon</span>
              <span aria-hidden="true">·</span>
              <span>Хранилище: Google Диск + CRDT</span>
            </div>
          </div>

          {/* All Sections Rendered Sequentially Like a Real Word Document */}
          <div className="space-y-10">
            {sections.map((sec) => {
              const isFocused = sec.id === activeSection?.id;
              return (
                <section
                  key={sec.id}
                  id={sec.id}
                  onClick={() => onSelectSection(sec.id)}
                  className={`scroll-mt-36 rounded-md transition-colors ${
                    isFocused && !editMode ? 'bg-[#FAFCFF] -mx-4 px-4 py-3' : ''
                  }`}
                >
                  <div className="flex items-baseline justify-between gap-4 border-b border-[#EEF1F5] pb-2 mb-3">
                    <h2 className="font-display text-lg font-bold text-[#1E2430]">
                      {sec.number}. {sec.title}
                    </h2>
                    <span className="no-print text-[11px] text-[#64748B] whitespace-nowrap shrink-0">
                      {sec.tags.join(' · ')}
                    </span>
                  </div>

                  {editMode ? (
                    <textarea
                      value={sec.content}
                      onChange={(e) => onUpdateSectionContent(sec.id, e.target.value)}
                      rows={Math.max(8, sec.content.split('\n').length + 2)}
                      aria-label={`Редактирование раздела ${sec.number}: ${sec.title}`}
                      className="w-full rounded-md border border-[#CBD5E1] bg-white p-3.5 font-mono text-xs leading-relaxed text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                    />
                  ) : (
                    <div className="space-y-3 text-[14.5px] leading-[1.68] text-[#283141] whitespace-pre-wrap">
                      {sec.content}
                    </div>
                  )}
                </section>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
}
