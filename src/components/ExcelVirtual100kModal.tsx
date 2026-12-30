import { useEffect, useRef, useState } from 'react';
import { useVirtualizer } from '@tanstack/react-virtual';
import { Download, Gauge, Loader2, Search, X } from 'lucide-react';
import {
  filterVirtualLedgerRows,
  generateVirtualLedgerRows,
  type LargeGridRow,
} from '../utils/excelPivotDonor';

interface ExcelVirtual100kModalProps {
  open: boolean;
  onClose: () => void;
  onNotify: (msg: string) => void;
}

const ROW_PRESETS = [10_000, 50_000, 100_000] as const;

export function ExcelVirtual100kModal({
  open,
  onClose,
  onNotify,
}: ExcelVirtual100kModalProps) {
  const [rowCount, setRowCount] = useState<number>(100_000);
  const [filterText, setFilterText] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | 'В графике' | 'Риск' | 'Экономия'>('all');
  const [filteredRows, setFilteredRows] = useState<LargeGridRow[]>([]);
  const [totalPlan, setTotalPlan] = useState(0);
  const [totalFact, setTotalFact] = useState(0);
  const [elapsedMs, setElapsedMs] = useState<number | null>(null);
  const [isComputing, setIsComputing] = useState(false);

  const scrollRef = useRef<HTMLDivElement | null>(null);
  const workerRef = useRef<Worker | null>(null);
  const reqIdRef = useRef(0);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  useEffect(() => {
    if (!open) {
      workerRef.current?.terminate();
      workerRef.current = null;
      return;
    }

    let worker: Worker | null = null;
    if (typeof Worker !== 'undefined') {
      try {
        worker = new Worker(new URL('../workers/excel100kWorker.ts', import.meta.url), {
          type: 'module',
        });
        worker.onmessage = (ev: MessageEvent<{
          requestId: number;
          filteredRows: LargeGridRow[];
          totalPlan: number;
          totalFact: number;
          elapsedMs: number;
        }>) => {
          if (ev.data.requestId !== reqIdRef.current) return;
          setFilteredRows(ev.data.filteredRows);
          setTotalPlan(ev.data.totalPlan);
          setTotalFact(ev.data.totalFact);
          setElapsedMs(ev.data.elapsedMs);
          setIsComputing(false);
        };
        workerRef.current = worker;
      } catch {
        workerRef.current = null;
      }
    }

    return () => {
      worker?.terminate();
      workerRef.current = null;
    };
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const nextId = reqIdRef.current + 1;
    reqIdRef.current = nextId;

    if (workerRef.current) {
      setIsComputing(true);
      workerRef.current.postMessage({
        requestId: nextId,
        rowCount,
        filterText,
        statusFilter,
      });
    } else {
      const t0 = performance.now();
      const raw = generateVirtualLedgerRows(rowCount);
      const res = filterVirtualLedgerRows(raw, filterText, statusFilter);
      setFilteredRows(res.filteredRows);
      setTotalPlan(res.totalPlan);
      setTotalFact(res.totalFact);
      setElapsedMs(Math.max(1, Math.round(performance.now() - t0)));
      setIsComputing(false);
    }
  }, [open, rowCount, filterText, statusFilter]);

  const rowVirtualizer = useVirtualizer({
    count: filteredRows.length,
    getScrollElement: () => scrollRef.current,
    estimateSize: () => 34,
    overscan: 14,
  });

  if (!open) return null;

  const handleExportSampleCsv = () => {
    const slice = filteredRows.slice(0, 10_000);
    const lines = [
      'ID;Дата;Регион;Отдел;Категория;План;Факт;Отклонение;Статус',
      ...slice.map(
        (r) =>
          `${r.id};${r.date};${r.region};${r.department};${r.category};${r.plan};${r.fact};${r.delta};${r.status}`
      ),
    ];
    const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `OmniExcel_Virtual_${slice.length}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    onNotify(`Экспортировано ${slice.length.toLocaleString('ru-RU')} строк в CSV.`);
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Виртуальная сетка Excel 100 000 строк"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/45 p-0 sm:p-4"
    >
      <div className="flex h-[88vh] w-full max-w-6xl flex-col rounded-t-2xl sm:rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-xl">
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] px-5 py-3.5">
          <div className="flex items-center gap-2">
            {isComputing ? (
              <Loader2 className="h-4 w-4 animate-spin text-[#107C41]" aria-hidden="true" />
            ) : (
              <Gauge className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
            )}
            <div>
              <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
                Excel 100K — Виртуализация + Web Worker (@tanstack/react-virtual)
              </h2>
              <p className="text-[11px] text-[#525C6E] dark:text-[#94A3B8] tabular-nums">
                Строк: {filteredRows.length.toLocaleString('ru-RU')} из {rowCount.toLocaleString('ru-RU')} · План:{' '}
                {(totalPlan / 1_000_000).toFixed(1)} млн ₽ · Факт: {(totalFact / 1_000_000).toFixed(1)} млн ₽
                {elapsedMs !== null ? ` · Web Worker: ${elapsedMs} мс` : ''}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть виртуальную таблицу 100K"
            className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-5 py-2.5 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            {ROW_PRESETS.map((preset) => (
              <button
                key={preset}
                type="button"
                onClick={() => setRowCount(preset)}
                className={`rounded border px-2.5 py-1.5 font-mono text-[11px] font-semibold ${
                  rowCount === preset
                    ? 'border-[#107C41] bg-[#107C41] text-white'
                    : 'border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] text-[#334155] dark:text-[#CBD5E1]'
                }`}
              >
                {(preset / 1000).toFixed(0)}K строк
              </button>
            ))}

            <div className="relative">
              <Search className="pointer-events-none absolute left-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#64748B]" />
              <input
                type="text"
                value={filterText}
                onChange={(e) => setFilterText(e.target.value)}
                placeholder="Фильтр (регион, отдел, дата)..."
                className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] pl-7 pr-3 py-1.5 text-xs text-[#1E2430] dark:text-[#F1F5F9] focus:border-[#107C41] focus:outline-none"
              />
            </div>

            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as typeof statusFilter)}
              aria-label="Фильтр по статусу"
              className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 text-xs text-[#1E2430] dark:text-[#F1F5F9]"
            >
              <option value="all">Все статусы</option>
              <option value="В графике">В графике</option>
              <option value="Риск">Риск</option>
              <option value="Экономия">Экономия</option>
            </select>
          </div>

          <button
            type="button"
            onClick={handleExportSampleCsv}
            className="inline-flex items-center gap-1.5 rounded border border-[#107C41]/40 bg-white dark:bg-[#1E293B] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#ECFDF5] dark:hover:bg-[#334155]"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Экспорт CSV</span>
          </button>
        </div>

        {/* Fixed Header */}
        <div className="grid grid-cols-12 border-b border-[#D8DDE6] dark:border-[#334155] bg-[#F1F5F9] dark:bg-[#0F172A] px-4 py-2 text-[11px] font-semibold text-[#475569] dark:text-[#94A3B8]">
          <span className="col-span-1">#</span>
          <span className="col-span-2">Дата</span>
          <span className="col-span-2">Регион</span>
          <span className="col-span-2">Отдел</span>
          <span className="col-span-2 text-right">План (₽)</span>
          <span className="col-span-2 text-right">Факт (₽)</span>
          <span className="col-span-1 text-right">Статус</span>
        </div>

        {/* Virtualized Viewport */}
        <div ref={scrollRef} className="flex-1 overflow-auto font-mono text-[11px]">
          <div
            style={{
              height: `${rowVirtualizer.getTotalSize()}px`,
              width: '100%',
              position: 'relative',
            }}
          >
            {rowVirtualizer.getVirtualItems().map((vRow) => {
              const item = filteredRows[vRow.index];
              if (!item) return null;
              return (
                <div
                  key={item.id}
                  style={{
                    position: 'absolute',
                    top: 0,
                    left: 0,
                    width: '100%',
                    height: `${vRow.size}px`,
                    transform: `translateY(${vRow.start}px)`,
                  }}
                  className="grid grid-cols-12 items-center border-b border-[#E2E5EC] dark:border-[#334155] px-4 hover:bg-[#F8FAFC] dark:hover:bg-[#0F172A]/60"
                >
                  <span className="col-span-1 tabular-nums text-[#64748B]">{item.id}</span>
                  <span className="col-span-2 tabular-nums text-[#334155] dark:text-[#CBD5E1]">{item.date}</span>
                  <span className="col-span-2 truncate font-sans text-[#1E2430] dark:text-[#F1F5F9]">
                    {item.region}
                  </span>
                  <span className="col-span-2 truncate font-sans text-[#475569] dark:text-[#94A3B8]">
                    {item.department}
                  </span>
                  <span className="col-span-2 text-right tabular-nums text-[#334155] dark:text-[#CBD5E1]">
                    {item.plan.toLocaleString('ru-RU')}
                  </span>
                  <span className="col-span-2 text-right tabular-nums font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
                    {item.fact.toLocaleString('ru-RU')}
                  </span>
                  <span
                    className={`col-span-1 text-right font-sans text-[10px] font-semibold ${
                      item.status === 'Риск'
                        ? 'text-[#DC2626]'
                        : item.status === 'Экономия'
                          ? 'text-[#16A34A]'
                          : 'text-[#185ABD]'
                    }`}
                  >
                    {item.status}
                  </span>
                </div>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
}
