import { useEffect, useRef, useState } from 'react';
import * as echarts from 'echarts';
import { BarChart3, Download, Presentation, X } from 'lucide-react';
import type { ExcelChartPoint } from './ExcelChartJsPanel';

export type EChartsBiKind = 'waterfall' | 'treemap' | 'funnel' | 'gauge' | 'scatter';

interface ExcelEChartsBiModalProps {
  open: boolean;
  sheetName: string;
  points: ExcelChartPoint[];
  onClose: () => void;
  onSendToSlides?: (pngDataUrl: string, title: string) => void;
  onNotify: (msg: string) => void;
}

const BI_TABS: Array<{ id: EChartsBiKind; label: string }> = [
  { id: 'waterfall', label: 'Водопад (Waterfall)' },
  { id: 'treemap', label: 'Дерево долей (Treemap)' },
  { id: 'funnel', label: 'Воронка (Funnel)' },
  { id: 'gauge', label: 'KPI-Спидометр (Gauge)' },
  { id: 'scatter', label: 'Корреляция (Scatter)' },
];

export function ExcelEChartsBiModal({
  open,
  sheetName,
  points,
  onClose,
  onSendToSlides,
  onNotify,
}: ExcelEChartsBiModalProps) {
  const [kind, setKind] = useState<EChartsBiKind>('waterfall');
  const containerRef = useRef<HTMLDivElement | null>(null);
  const instanceRef = useRef<echarts.ECharts | null>(null);

  useEffect(() => {
    if (!open || !containerRef.current) return;

    const chart = echarts.init(containerRef.current);
    instanceRef.current = chart;

    const safePoints =
      points.length > 0
        ? points
        : [
            { label: 'Инфраструктура', plan: 45000, fact: 42000 },
            { label: 'Разработка', plan: 120000, fact: 118000 },
            { label: 'QA и тесты', plan: 38000, fact: 35000 },
          ];

    const totalPlan = safePoints.reduce((acc, p) => acc + p.plan, 0);
    const totalFact = safePoints.reduce((acc, p) => acc + p.fact, 0);
    const execPercent = totalPlan > 0 ? Math.round((totalFact / totalPlan) * 1000) / 10 : 0;

    let option: echarts.EChartsOption;

    if (kind === 'waterfall') {
      const labels = [...safePoints.map((p) => p.label.slice(0, 16)), 'Итого (План)'];
      const assist: number[] = [];
      const values: number[] = [];
      let running = 0;
      for (const p of safePoints) {
        assist.push(running);
        values.push(p.plan);
        running += p.plan;
      }
      assist.push(0);
      values.push(running);

      option = {
        tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
        grid: { left: 64, right: 24, top: 36, bottom: 48 },
        xAxis: {
          type: 'category',
          data: labels,
          axisLabel: { fontSize: 11, color: '#334155', rotate: 12 },
        },
        yAxis: {
          type: 'value',
          axisLabel: { fontSize: 11, color: '#64748B' },
        },
        series: [
          {
            name: 'База',
            type: 'bar',
            stack: 'Total',
            silent: true,
            itemStyle: { borderColor: 'transparent', color: 'transparent' },
            data: assist,
          },
          {
            name: 'Вклад в бюджет',
            type: 'bar',
            stack: 'Total',
            label: { show: true, position: 'top', fontSize: 11 },
            data: values.map((v, i) => ({
              value: v,
              itemStyle: {
                color: i === values.length - 1 ? '#185ABD' : '#107C41',
                borderRadius: [4, 4, 0, 0],
              },
            })),
          },
        ],
      };
    } else if (kind === 'treemap') {
      const palette = ['#107C41', '#185ABD', '#C43E1C', '#7C3AED', '#0D9488', '#D97706'];
      option = {
        tooltip: { formatter: '{b}: {c}' },
        series: [
          {
            name: sheetName,
            type: 'treemap',
            roam: false,
            breadcrumb: { show: false },
            label: { show: true, formatter: '{b}\n{c}', fontSize: 12 },
            data: safePoints.map((p, idx) => ({
              name: p.label,
              value: Math.max(1, p.plan),
              itemStyle: { color: palette[idx % palette.length] },
            })),
          },
        ],
      };
    } else if (kind === 'funnel') {
      const sorted = [...safePoints].sort((a, b) => b.plan - a.plan);
      option = {
        tooltip: { trigger: 'item', formatter: '{b}: {c}' },
        color: ['#107C41', '#185ABD', '#0D9488', '#D97706', '#C43E1C', '#7C3AED'],
        series: [
          {
            name: 'Бюджет',
            type: 'funnel',
            left: '12%',
            top: 24,
            bottom: 24,
            width: '76%',
            sort: 'descending',
            gap: 4,
            label: { show: true, position: 'inside', fontSize: 12, color: '#FFFFFF' },
            data: sorted.map((p) => ({ name: p.label, value: p.plan })),
          },
        ],
      };
    } else if (kind === 'gauge') {
      option = {
        tooltip: { formatter: '{a}: {c}%' },
        series: [
          {
            name: 'Исполнение бюджета (Факт / План)',
            type: 'gauge',
            min: 0,
            max: 140,
            progress: { show: true, width: 18 },
            axisLine: {
              lineStyle: {
                width: 18,
                color: [
                  [0.7, '#107C41'],
                  [0.85, '#185ABD'],
                  [1, '#C43E1C'],
                ],
              },
            },
            detail: {
              valueAnimation: true,
              formatter: '{value}%',
              fontSize: 28,
              fontWeight: 'bold',
              color: '#1E2430',
            },
            title: { fontSize: 13, color: '#475569', offsetCenter: [0, '72%'] },
            data: [{ value: execPercent, name: `Факт ${totalFact.toLocaleString('ru-RU')} / План ${totalPlan.toLocaleString('ru-RU')}` }],
          },
        ],
      };
    } else {
      option = {
        tooltip: {
          trigger: 'item',
          formatter: (params: unknown) => {
            const p = params as { data?: [number, number, string] };
            if (!p.data) return '';
            return `${p.data[2]}<br/>План: ${p.data[0].toLocaleString('ru-RU')}<br/>Факт: ${p.data[1].toLocaleString('ru-RU')}`;
          },
        },
        grid: { left: 64, right: 32, top: 32, bottom: 44 },
        xAxis: { name: 'План', type: 'value', nameLocation: 'middle', nameGap: 26 },
        yAxis: { name: 'Факт', type: 'value' },
        series: [
          {
            type: 'scatter',
            symbolSize: 18,
            itemStyle: { color: '#107C41', opacity: 0.85 },
            data: safePoints.map((p) => [p.plan, p.fact, p.label]),
          },
        ],
      };
    }

    chart.setOption(option);

    const onResize = () => chart.resize();
    window.addEventListener('resize', onResize);
    return () => {
      window.removeEventListener('resize', onResize);
      chart.dispose();
      instanceRef.current = null;
    };
  }, [open, kind, points, sheetName]);

  if (!open) return null;

  const getPng = (): string | null => {
    const inst = instanceRef.current;
    if (!inst) return null;
    return inst.getDataURL({
      type: 'png',
      pixelRatio: 2,
      backgroundColor: '#FFFFFF',
    });
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="BI-Дашборд Apache ECharts"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
    >
      <div className="w-full max-w-3xl overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
        <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#ECFDF5] px-4 py-3">
          <div className="flex items-center gap-2">
            <BarChart3 className="h-4 w-4 text-[#107C41]" />
            <div>
              <h2 className="text-sm font-bold text-[#107C41]">
                BI-Дашборд (Apache ECharts) — лист «{sheetName}»
              </h2>
              <p className="text-[11px] text-[#475569]">
                Финансовый водопад, дерево долей, воронка, KPI-спидометр и корреляция в реальном времени
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть BI-дашборд"
            className="rounded p-1 hover:bg-white"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="flex flex-wrap items-center gap-1.5">
            {BI_TABS.map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => setKind(t.id)}
                className={`rounded border px-2.5 py-1.5 text-xs font-medium transition-colors ${
                  kind === t.id
                    ? 'border-[#107C41] bg-[#107C41] text-white font-semibold'
                    : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F8FAFC]'
                }`}
              >
                {t.label}
              </button>
            ))}
          </div>

          <div
            ref={containerRef}
            className="h-[340px] w-full rounded border border-[#E2E8F0] bg-white"
          />

          <div className="flex flex-wrap items-center justify-end gap-2 border-t border-[#E2E8F0] pt-3 text-xs">
            <button
              type="button"
              onClick={() => {
                const url = getPng();
                if (!url) return;
                const a = document.createElement('a');
                a.href = url;
                a.download = `OmniExcel_BI_${kind}.png`;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                onNotify('BI-диаграмма Apache ECharts сохранена в HD PNG.');
              }}
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-3 py-1.5 font-semibold text-[#1E2430] hover:bg-[#F8FAFC]"
            >
              <Download className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Скачать .png (HD)</span>
            </button>
            {onSendToSlides && (
              <button
                type="button"
                onClick={() => {
                  const url = getPng();
                  if (!url) return;
                  const tabLabel = BI_TABS.find((t) => t.id === kind)?.label || kind;
                  onSendToSlides(url, `${sheetName} — ${tabLabel}`);
                  onClose();
                }}
                className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-3 py-1.5 font-semibold text-white hover:bg-[#A33315]"
              >
                <Presentation className="h-3.5 w-3.5" />
                <span>Вставить на слайд PowerPoint</span>
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
