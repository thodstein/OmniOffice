import { X } from 'lucide-react';

export type ExcelChartType = 'bar' | 'line' | 'donut';

export interface ChartDatum {
  label: string;
  value: number;
}

interface ExcelLiveChartCardProps {
  sheetName: string;
  data: ChartDatum[];
  chartType: ExcelChartType;
  onChangeChartType: (t: ExcelChartType) => void;
  formatValue: (val: string) => string;
  onClose: () => void;
}

const CHART_COLORS = ['#107C41', '#185ABD', '#C43E1C', '#464775', '#D97706', '#0E7490', '#7C3AED'];

export function ExcelLiveChartCard({
  sheetName,
  data,
  chartType,
  onChangeChartType,
  formatValue,
  onClose,
}: ExcelLiveChartCardProps) {
  const maxVal = Math.max(...data.map((d) => d.value), 1);
  const totalVal = data.reduce((sum, d) => sum + d.value, 0) || 1;

  return (
    <div className="rounded border border-[#CBD5E1] bg-white p-4 space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <h3 className="font-display text-xs font-semibold text-[#1E2430]">
          Живая диаграмма по столбцу C («{sheetName}»)
        </h3>
        <div className="flex items-center gap-1.5">
          {(
            [
              { id: 'bar', label: 'Столбчатая' },
              { id: 'line', label: 'Линейная' },
              { id: 'donut', label: 'Круговая' },
            ] as const
          ).map((opt) => (
            <button
              key={opt.id}
              type="button"
              onClick={() => onChangeChartType(opt.id)}
              className={`rounded px-2 py-1 text-[11px] font-medium transition-colors ${
                chartType === opt.id
                  ? 'bg-[#ECFDF5] text-[#107C41] font-semibold'
                  : 'text-[#525C6E] hover:bg-[#F3F4F6]'
              }`}
            >
              {opt.label}
            </button>
          ))}
          <button
            type="button"
            onClick={onClose}
            aria-label="Скрыть диаграмму"
            className="rounded p-1 text-[#64748B] hover:bg-[#F3F4F6]"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>

      {data.length === 0 ? (
        <p className="text-xs text-[#64748B]">
          Добавьте числовые значения в столбец C (строки 2+), чтобы построить график.
        </p>
      ) : chartType === 'bar' ? (
        <svg
          viewBox={`0 0 600 ${Math.max(120, data.length * 36 + 20)}`}
          className="w-full h-auto"
          role="img"
          aria-label="Столбчатая диаграмма значений столбца C"
        >
          {data.map((bar, idx) => {
            const y = idx * 36 + 10;
            const barWidth = Math.max(8, Math.round((bar.value / maxVal) * 330));
            return (
              <g key={`${bar.label}-${idx}`}>
                <text x="0" y={y + 16} fontSize="11" fill="#334155" fontFamily="Manrope, sans-serif">
                  {bar.label.length > 26 ? `${bar.label.slice(0, 25)}…` : bar.label}
                </text>
                <rect
                  x="200"
                  y={y + 3}
                  width={barWidth}
                  height="20"
                  rx="3"
                  fill={CHART_COLORS[idx % CHART_COLORS.length]}
                />
                <text
                  x={208 + barWidth}
                  y={y + 17}
                  fontSize="11"
                  fontWeight="600"
                  fill="#1E2430"
                  fontFamily="JetBrains Mono, monospace"
                >
                  {formatValue(String(bar.value))}
                </text>
              </g>
            );
          })}
        </svg>
      ) : chartType === 'line' ? (
        <svg
          viewBox="0 0 600 200"
          className="w-full h-auto"
          role="img"
          aria-label="Линейная диаграмма значений столбца C"
        >
          <line x1="40" y1="160" x2="570" y2="160" stroke="#CBD5E1" strokeWidth="1" />
          <line x1="40" y1="20" x2="40" y2="160" stroke="#CBD5E1" strokeWidth="1" />
          {(() => {
            const stepX = data.length > 1 ? 500 / (data.length - 1) : 0;
            const points = data.map((d, i) => {
              const x = data.length > 1 ? 55 + i * stepX : 300;
              const y = 155 - Math.round((d.value / maxVal) * 120);
              return { x, y, ...d };
            });
            const poly = points.map((p) => `${p.x},${p.y}`).join(' ');
            return (
              <>
                <polyline fill="none" stroke="#107C41" strokeWidth="2.5" points={poly} />
                {points.map((p, idx) => (
                  <g key={`${p.label}-${idx}`}>
                    <circle cx={p.x} cy={p.y} r="4.5" fill="#185ABD" stroke="#FFFFFF" strokeWidth="1.5" />
                    <text
                      x={p.x}
                      y={p.y - 10}
                      textAnchor="middle"
                      fontSize="10"
                      fontWeight="600"
                      fill="#1E2430"
                      fontFamily="JetBrains Mono, monospace"
                    >
                      {formatValue(String(p.value))}
                    </text>
                    <text
                      x={p.x}
                      y="178"
                      textAnchor="middle"
                      fontSize="10"
                      fill="#525C6E"
                      fontFamily="Manrope, sans-serif"
                    >
                      {p.label.length > 11 ? `${p.label.slice(0, 10)}…` : p.label}
                    </text>
                  </g>
                ))}
              </>
            );
          })()}
        </svg>
      ) : (
        <div className="flex flex-col sm:flex-row items-center gap-6 py-2">
          <svg
            viewBox="0 0 180 180"
            className="h-44 w-44 shrink-0"
            role="img"
            aria-label="Круговая диаграмма значений столбца C"
          >
            {(() => {
              const radius = 64;
              const circumference = 2 * Math.PI * radius;
              let offset = 0;
              return data.map((d, idx) => {
                const segLen = (d.value / totalVal) * circumference;
                const el = (
                  <circle
                    key={`${d.label}-${idx}`}
                    cx="90"
                    cy="90"
                    r={radius}
                    fill="transparent"
                    stroke={CHART_COLORS[idx % CHART_COLORS.length]}
                    strokeWidth="26"
                    strokeDasharray={`${segLen} ${circumference - segLen}`}
                    strokeDashoffset={-offset}
                    transform="rotate(-90 90 90)"
                  />
                );
                offset += segLen;
                return el;
              });
            })()}
            <text
              x="90"
              y="88"
              textAnchor="middle"
              fontSize="11"
              fill="#64748B"
              fontFamily="Manrope, sans-serif"
            >
              Итого
            </text>
            <text
              x="90"
              y="105"
              textAnchor="middle"
              fontSize="14"
              fontWeight="700"
              fill="#1E2430"
              fontFamily="JetBrains Mono, monospace"
            >
              {formatValue(String(totalVal))}
            </text>
          </svg>
          <ul className="flex-1 space-y-1.5 text-xs">
            {data.map((d, idx) => (
              <li key={`${d.label}-${idx}`} className="flex items-center justify-between gap-3">
                <div className="flex items-center gap-2 min-w-0">
                  <span
                    className="h-2.5 w-2.5 rounded-sm shrink-0"
                    style={{ backgroundColor: CHART_COLORS[idx % CHART_COLORS.length] }}
                  />
                  <span className="truncate text-[#334155]">{d.label}</span>
                </div>
                <span className="font-mono text-[11px] tabular-nums text-[#1E2430] shrink-0">
                  {formatValue(String(d.value))} ({Math.round((d.value / totalVal) * 100)}%)
                </span>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
}
