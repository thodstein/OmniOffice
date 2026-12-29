import { useEffect, useRef } from 'react';
import {
  Chart,
  BarController,
  BarElement,
  LineController,
  LineElement,
  PointElement,
  PieController,
  DoughnutController,
  RadarController,
  PolarAreaController,
  ArcElement,
  RadialLinearScale,
  CategoryScale,
  LinearScale,
  Tooltip,
  Legend,
  Filler,
  type ChartType,
} from 'chart.js';
import { Download, Presentation } from 'lucide-react';

Chart.register(
  BarController,
  BarElement,
  LineController,
  LineElement,
  PointElement,
  PieController,
  DoughnutController,
  RadarController,
  PolarAreaController,
  ArcElement,
  RadialLinearScale,
  CategoryScale,
  LinearScale,
  Tooltip,
  Legend,
  Filler
);

export type ExcelProChartKind = 'bar' | 'line' | 'pie' | 'doughnut' | 'radar' | 'polarArea';

export interface ExcelChartPoint {
  label: string;
  plan: number;
  fact: number;
}

interface ExcelChartJsPanelProps {
  title: string;
  chartKind: ExcelProChartKind;
  onChangeKind: (kind: ExcelProChartKind) => void;
  points: ExcelChartPoint[];
  onExportToSlides?: (pngDataUrl: string, title: string) => void;
  onNotify?: (msg: string) => void;
}

const SERIES_COLORS = [
  '#185ABD',
  '#107C41',
  '#C43E1C',
  '#7C3AED',
  '#0284C7',
  '#D97706',
  '#059669',
  '#DB2777',
];

export function ExcelChartJsPanel({
  title,
  chartKind,
  onChangeKind,
  points,
  onExportToSlides,
  onNotify,
}: ExcelChartJsPanelProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const chartInstanceRef = useRef<Chart | null>(null);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    if (chartInstanceRef.current) {
      chartInstanceRef.current.destroy();
      chartInstanceRef.current = null;
    }

    const labels = points.map((p) => p.label);
    const planValues = points.map((p) => p.plan);
    const factValues = points.map((p) => p.fact);
    const isRadialSingle = chartKind === 'pie' || chartKind === 'doughnut' || chartKind === 'polarArea';

    const datasets = isRadialSingle
      ? [
          {
            label: 'Факт',
            data: factValues.some((v) => v > 0) ? factValues : planValues,
            backgroundColor: labels.map((_, idx) => SERIES_COLORS[idx % SERIES_COLORS.length]),
            borderColor: '#FFFFFF',
            borderWidth: 2,
          },
        ]
      : [
          {
            label: 'План',
            data: planValues,
            backgroundColor: chartKind === 'line' ? 'rgba(24, 90, 189, 0.14)' : 'rgba(24, 90, 189, 0.85)',
            borderColor: '#185ABD',
            borderWidth: 2,
            fill: chartKind === 'line' || chartKind === 'radar',
            tension: 0.3,
          },
          {
            label: 'Факт',
            data: factValues,
            backgroundColor: chartKind === 'line' ? 'rgba(16, 124, 65, 0.14)' : 'rgba(16, 124, 65, 0.85)',
            borderColor: '#107C41',
            borderWidth: 2,
            fill: chartKind === 'line' || chartKind === 'radar',
            tension: 0.3,
          },
        ];

    chartInstanceRef.current = new Chart(canvas, {
      type: chartKind as ChartType,
      data: { labels, datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 280 },
        plugins: {
          legend: {
            position: 'bottom',
            labels: {
              boxWidth: 12,
              font: { size: 11, family: 'Manrope, system-ui, sans-serif' },
            },
          },
          tooltip: {
            enabled: true,
          },
        },
        scales: isRadialSingle || chartKind === 'radar'
          ? undefined
          : {
              y: {
                beginAtZero: true,
                grid: { color: '#EEF1F5' },
                ticks: { font: { size: 10 } },
              },
              x: {
                grid: { display: false },
                ticks: { font: { size: 10 } },
              },
            },
      },
    });

    return () => {
      if (chartInstanceRef.current) {
        chartInstanceRef.current.destroy();
        chartInstanceRef.current = null;
      }
    };
  }, [chartKind, points]);

  const handleDownloadPng = () => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const url = canvas.toDataURL('image/png', 1.0);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${title.replace(/\s+/g, '_')}_chart.png`;
    a.click();
    onNotify?.('График Chart.js сохранён в PNG.');
  };

  const handleSendToSlides = () => {
    const canvas = canvasRef.current;
    if (!canvas || !onExportToSlides) return;
    const url = canvas.toDataURL('image/png', 1.0);
    onExportToSlides(url, title);
  };

  const chartTypes: Array<{ id: ExcelProChartKind; label: string }> = [
    { id: 'bar', label: 'Столбцы' },
    { id: 'line', label: 'Линия' },
    { id: 'pie', label: 'Круговая' },
    { id: 'doughnut', label: 'Кольцо' },
    { id: 'radar', label: 'Радар' },
    { id: 'polarArea', label: 'Полярная' },
  ];

  return (
    <div className="space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-1">
          {chartTypes.map((ct) => (
            <button
              key={ct.id}
              type="button"
              onClick={() => onChangeKind(ct.id)}
              className={`rounded border px-2 py-1 text-[11px] font-medium transition-colors ${
                chartKind === ct.id
                  ? 'border-[#107C41] bg-[#107C41] text-white'
                  : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F1F5F9]'
              }`}
            >
              {ct.label}
            </button>
          ))}
        </div>
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={handleDownloadPng}
            className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-[11px] font-medium text-[#334155] hover:bg-[#F8FAFC]"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>PNG</span>
          </button>
          {onExportToSlides && (
            <button
              type="button"
              onClick={handleSendToSlides}
              className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417]"
            >
              <Presentation className="h-3.5 w-3.5" aria-hidden="true" />
              <span>На слайд</span>
            </button>
          )}
        </div>
      </div>

      <div className="relative h-64 w-full rounded-md border border-[#E2E8F0] bg-white p-3">
        <canvas ref={canvasRef} aria-label={`Интерактивный график Chart.js: ${title}`} />
      </div>
    </div>
  );
}
