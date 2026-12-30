import { useState } from 'react';
import { Check, Loader2, Play, Sparkles } from 'lucide-react';
import type { SlideDocumentItem } from '../utils/openXmlCodecs';

export interface AgentPlanAction {
  id: string;
  module: 'word' | 'excel' | 'powerpoint';
  label: string;
  rationale: string;
  actionType: 'insert_word_html' | 'insert_excel_formula' | 'append_slide';
  payload: string;
}

export interface AgentPlanResult {
  summary: string;
  model: string;
  actions: AgentPlanAction[];
}

interface AiAgentPlannerCardProps {
  darkChrome?: boolean;
  getCrossSuiteContext?: () => { word: string; excel: string; slides: string };
  onSwitchMode?: (mode: 'word' | 'excel' | 'powerpoint') => void;
  onInsertWordHtml: (html: string) => void;
  onInsertExcelFormula: (formula: string) => void;
  onAppendSlide: (slide: SlideDocumentItem) => void;
  onNotify: (msg: string) => void;
}

const MODULE_META: Record<'word' | 'excel' | 'powerpoint', { title: string; color: string }> = {
  word: { title: 'OmniWord', color: '#185ABD' },
  excel: { title: 'OmniExcel', color: '#107C41' },
  powerpoint: { title: 'OmniSlides', color: '#C43E1C' },
};

export function AiAgentPlannerCard({
  darkChrome = false,
  getCrossSuiteContext,
  onSwitchMode,
  onInsertWordHtml,
  onInsertExcelFormula,
  onAppendSlide,
  onNotify,
}: AiAgentPlannerCardProps) {
  const [goal, setGoal] = useState(
    'Проанализируй смету, добавь краткий вывод в Word, вставь формулу итога в Excel и создай слайд KPI'
  );
  const [isPlanning, setIsPlanning] = useState(false);
  const [plan, setPlan] = useState<AgentPlanResult | null>(null);
  const [appliedIds, setAppliedIds] = useState<Record<string, boolean>>({});
  const [errorMsg, setErrorMsg] = useState('');

  const handleGeneratePlan = async () => {
    const cleanGoal = goal.trim();
    if (!cleanGoal) {
      onNotify('Опишите задачу для кросс-офисного ИИ-агента.');
      return;
    }
    setIsPlanning(true);
    setErrorMsg('');
    setPlan(null);
    setAppliedIds({});
    try {
      const ctx = getCrossSuiteContext?.() ?? { word: '', excel: '', slides: '' };
      const res = await fetch('/api/ai/agent', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          goal: cleanGoal,
          contextWord: ctx.word,
          contextExcel: ctx.excel,
          contextSlides: ctx.slides,
        }),
      });
      const data = (await res.json()) as AgentPlanResult & { error?: string };
      if (!res.ok) {
        throw new Error(data.error || 'Не удалось построить план действий агента.');
      }
      setPlan(data);
      onNotify(`Агент построил план из ${data.actions.length} шаг(ов). Проверьте diff и нажмите «Применить».`);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Ошибка обращения к /api/ai/agent.';
      setErrorMsg(msg);
      onNotify(msg);
    } finally {
      setIsPlanning(false);
    }
  };

  const applyAction = (action: AgentPlanAction) => {
    if (appliedIds[action.id]) return;
    if (action.actionType === 'insert_word_html') {
      onSwitchMode?.('word');
      onInsertWordHtml(action.payload);
    } else if (action.actionType === 'insert_excel_formula') {
      onSwitchMode?.('excel');
      const formula = action.payload.trim().startsWith('=') ? action.payload.trim() : `=${action.payload.trim()}`;
      onInsertExcelFormula(formula);
    } else if (action.actionType === 'append_slide') {
      onSwitchMode?.('powerpoint');
      const lines = action.payload.split('\n').map((l) => l.trim()).filter(Boolean);
      onAppendSlide({
        id: `agent-slide-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        title: action.label,
        subtitle: action.rationale,
        body: lines.length > 0 ? lines.join('\n') : action.payload,
        notes: `Сформировано агентом OmniOffice v2.0: ${action.rationale}`,
        layout: 'bullets',
        transition: 'fade',
      });
    }
    setAppliedIds((prev) => ({ ...prev, [action.id]: true }));
    onNotify(`Шаг выполнен в ${MODULE_META[action.module].title}: ${action.label}`);
  };

  const applyAll = () => {
    if (!plan) return;
    for (const action of plan.actions) {
      applyAction(action);
    }
  };

  return (
    <div className="flex-1 overflow-y-auto p-3 space-y-3 text-xs">
      <div
        className={`rounded-lg border p-3 space-y-2 ${
          darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'
        }`}
      >
        <div className="flex items-center gap-1.5 font-semibold">
          <Sparkles className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
          <span>Кросс-офисный агент (Word + Excel + Slides)</span>
        </div>
        <p className="text-[11px] opacity-80 leading-relaxed">
          Агент строит структурированный план действий через <code className="font-mono">gemini-helium</code> (Interactions API, <code className="font-mono">store: false</code>). Вы проверяете каждый шаг перед вставкой.
        </p>
        <textarea
          rows={3}
          value={goal}
          onChange={(e) => setGoal(e.target.value)}
          placeholder="Опишите комплексную задачу сразу для Word, Excel и PowerPoint..."
          className={`w-full rounded border px-2.5 py-2 text-xs focus:border-[#185ABD] focus:outline-none ${
            darkChrome
              ? 'border-[#475569] bg-[#1E293B] text-white'
              : 'border-[#CBD5E1] bg-white text-[#1E2430]'
          }`}
        />
        <button
          type="button"
          disabled={isPlanning}
          onClick={() => void handleGeneratePlan()}
          className="w-full inline-flex items-center justify-center gap-1.5 rounded bg-[#185ABD] px-3 py-2 min-h-[38px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
        >
          {isPlanning ? (
            <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
          ) : (
            <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
          )}
          <span>{isPlanning ? 'Построение плана…' : 'Построить план действий'}</span>
        </button>
      </div>

      {errorMsg && (
        <div className="rounded border border-[#FECACA] bg-[#FEF2F2] p-2.5 text-[11px] text-[#991B1B]">
          {errorMsg}
        </div>
      )}

      {plan && (
        <div className="space-y-2.5">
          <div
            className={`rounded-lg border p-2.5 space-y-2 ${
              darkChrome ? 'border-[#334155] bg-[#1E293B]' : 'border-[#BFDBFE] bg-[#EFF6FF]'
            }`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold text-[11px]">План ({plan.actions.length} шаг.)</span>
              <button
                type="button"
                onClick={applyAll}
                className="inline-flex items-center gap-1 rounded bg-[#107C41] px-2.5 py-1 text-[10px] font-semibold text-white hover:bg-[#0D6635]"
              >
                <Play className="h-3 w-3" aria-hidden="true" />
                <span>Применить всё</span>
              </button>
            </div>
            <p className="text-[11px] leading-relaxed opacity-90">{plan.summary}</p>
          </div>

          {plan.actions.map((action) => {
            const done = Boolean(appliedIds[action.id]);
            const meta = MODULE_META[action.module];
            return (
              <div
                key={action.id}
                className={`rounded-lg border p-2.5 space-y-1.5 ${
                  darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-white'
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <span
                    className="font-mono text-[10px] font-semibold"
                    style={{ color: meta.color }}
                  >
                    {meta.title} · {action.actionType}
                  </span>
                  <button
                    type="button"
                    disabled={done}
                    onClick={() => applyAction(action)}
                    className={`inline-flex items-center gap-1 rounded px-2 py-1 text-[10px] font-semibold ${
                      done
                        ? 'bg-[#DCFCE7] text-[#166534]'
                        : 'bg-[#185ABD] text-white hover:bg-[#144A9C]'
                    }`}
                  >
                    {done ? <Check className="h-3 w-3" /> : <Play className="h-3 w-3" />}
                    <span>{done ? 'Применено' : 'Применить'}</span>
                  </button>
                </div>
                <div className="font-semibold text-[11px]">{action.label}</div>
                <div className="text-[10px] opacity-75">{action.rationale}</div>
                <pre
                  className={`max-h-24 overflow-auto whitespace-pre-wrap rounded border p-1.5 font-mono text-[10px] ${
                    darkChrome
                      ? 'border-[#334155] bg-[#1E293B] text-[#CBD5E1]'
                      : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#334155]'
                  }`}
                >
                  {action.payload}
                </pre>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
