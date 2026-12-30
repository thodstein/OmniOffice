import { useEffect, useMemo, useState } from 'react';
import { Filter, Layers, Table2, X } from 'lucide-react';
import type { CellGrid } from '../utils/formulaEngine';
import {
  buildPivotTable,
  pivotResultToCellGrid,
  type PivotAggregation,
} from '../utils/excelPivotDonor';

interface ExcelPivotModalProps {
  open: boolean;
  sheetName: string;
  headers: string[];
  records: Record<string, string>[];
  onClose: () => void;
  onCreateSheetFromPivot: (name: string, grid: CellGrid) => void;
  onNotify: (msg: string) => void;
}

const AGG_OPTIONS: Array<{ id: PivotAggregation; label: string }> = [
  { id: 'sum', label: 'Сумма (SUM)' },
  { id: 'avg', label: 'Среднее (AVG)' },
  { id: 'count', label: 'Количество (COUNT)' },
  { id: 'median', label: 'Медиана (MEDIAN)' },
  { id: 'min', label: 'Минимум (MIN)' },
  { id: 'max', label: 'Максимум (MAX)' },
];

export function ExcelPivotModal({
  open,
  sheetName,
  headers,
  records,
  onClose,
  onCreateSheetFromPivot,
  onNotify,
}: ExcelPivotModalProps) {
  const [rowField, setRowField] = useState<string>(headers[1] || headers[0] || '');
  const [colField, setColField] = useState<string>('');
  const [valueField, setValueField] = useState<string>(headers[2] || headers[1] || headers[0] || '');
  const [agg, setAgg] = useState<PivotAggregation>('sum');
  const [slicerField, setSlicerField] = useState<string>(headers[0] || '');
  const [selectedSlicers, setSelectedSlicers] = useState<string[]>([]);

  const pivot = useMemo(
    () =>
      buildPivotTable(records, {
        rowField: rowField || headers[0] || '',
        colField: colField || undefined,
        valueField: valueField || headers[0] || '',
        agg,
        slicerField: slicerField || undefined,
        slicerValues: selectedSlicers,
      }),
    [records, rowField, colField, valueField, agg, slicerField, selectedSlicers, headers]
  );

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const toggleSlicer = (val: string) => {
    setSelectedSlicers((prev) =>
      prev.includes(val) ? prev.filter((item) => item !== val) : [...prev, val]
    );
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Сводная таблица (Pivot) и срезы"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/45 p-0 sm:p-4"
    >
      <div className="flex max-h-[90vh] w-full max-w-5xl flex-col rounded-t-2xl sm:rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-xl">
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] px-5 py-3.5">
          <div className="flex items-center gap-2">
            <Layers className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
            <div>
              <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
                Сводная таблица (Pivot) и срезы — «{sheetName}»
              </h2>
              <p className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
                Строк в источнике: {pivot.sourceRowCount} · после срезов: {pivot.filteredRowCount}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть сводную таблицу"
            className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
          {/* Pivot Field Pickers */}
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-5">
            <label className="space-y-1">
              <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">Строки</span>
              <select
                value={rowField}
                onChange={(e) => setRowField(e.target.value)}
                className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
              >
                {headers.map((h) => (
                  <option key={h} value={h}>
                    {h}
                  </option>
                ))}
              </select>
            </label>

            <label className="space-y-1">
              <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">Столбцы (опц.)</span>
              <select
                value={colField}
                onChange={(e) => setColField(e.target.value)}
                className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
              >
                <option value="">— Без разбивки —</option>
                {headers.map((h) => (
                  <option key={h} value={h}>
                    {h}
                  </option>
                ))}
              </select>
            </label>

            <label className="space-y-1">
              <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">Значение</span>
              <select
                value={valueField}
                onChange={(e) => setValueField(e.target.value)}
                className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
              >
                {headers.map((h) => (
                  <option key={h} value={h}>
                    {h}
                  </option>
                ))}
              </select>
            </label>

            <label className="space-y-1">
              <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">Агрегация</span>
              <select
                value={agg}
                onChange={(e) => setAgg(e.target.value as PivotAggregation)}
                className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
              >
                {AGG_OPTIONS.map((o) => (
                  <option key={o.id} value={o.id}>
                    {o.label}
                  </option>
                ))}
              </select>
            </label>

            <label className="space-y-1">
              <span className="font-semibold text-[#334155] dark:text-[#CBD5E1]">Поле среза</span>
              <select
                value={slicerField}
                onChange={(e) => {
                  setSlicerField(e.target.value);
                  setSelectedSlicers([]);
                }}
                className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-2.5 py-2 text-[#1E2430] dark:text-[#F1F5F9]"
              >
                <option value="">— Без среза —</option>
                {headers.map((h) => (
                  <option key={h} value={h}>
                    {h}
                  </option>
                ))}
              </select>
            </label>
          </div>

          {/* Interactive Slicer Buttons */}
          {slicerField && pivot.slicerOptions.length > 0 && (
            <div className="space-y-1.5 border-t border-[#E2E5EC] dark:border-[#334155] pt-3">
              <div className="flex items-center justify-between text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
                <span className="inline-flex items-center gap-1 font-semibold">
                  <Filter className="h-3 w-3 text-[#107C41]" aria-hidden="true" />
                  <span>Срез «{slicerField}»</span>
                </span>
                {selectedSlicers.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setSelectedSlicers([])}
                    className="text-[#185ABD] dark:text-[#60A5FA] hover:underline"
                  >
                    Сбросить ({selectedSlicers.length})
                  </button>
                )}
              </div>
              <div className="flex flex-wrap gap-1.5">
                {pivot.slicerOptions.slice(0, 18).map((opt) => {
                  const active = selectedSlicers.includes(opt);
                  return (
                    <button
                      key={opt}
                      type="button"
                      onClick={() => toggleSlicer(opt)}
                      aria-pressed={active}
                      className={`rounded border px-2.5 py-1 text-[11px] transition-colors whitespace-nowrap ${
                        active
                          ? 'border-[#107C41] bg-[#107C41] text-white font-semibold'
                          : 'border-[#CBD5E1] dark:border-[#475569] bg-[#F8FAFC] dark:bg-[#0F172A] text-[#334155] dark:text-[#CBD5E1] hover:bg-[#ECFDF5] dark:hover:bg-[#334155]'
                      }`}
                    >
                      {opt}
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Cross-tab Result Table */}
          <div className="overflow-x-auto rounded border border-[#D8DDE6] dark:border-[#334155]">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-[#F8FAFC] dark:bg-[#0F172A] text-[#334155] dark:text-[#CBD5E1]">
                  <th className="border-b border-r border-[#E2E5EC] dark:border-[#334155] px-3 py-2 text-left font-semibold">
                    {pivot.rowLabel}
                  </th>
                  {pivot.colHeaders.map((ck) => (
                    <th
                      key={ck}
                      className="border-b border-r border-[#E2E5EC] dark:border-[#334155] px-3 py-2 text-right font-semibold"
                    >
                      {ck}
                    </th>
                  ))}
                  <th className="border-b border-[#E2E5EC] dark:border-[#334155] px-3 py-2 text-right font-bold text-[#107C41]">
                    Итого
                  </th>
                </tr>
              </thead>
              <tbody>
                {pivot.rows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={pivot.colHeaders.length + 2}
                      className="px-4 py-6 text-center text-[#64748B]"
                    >
                      Нет числовых данных для выбранных полей. Выберите числовой столбец в «Значение» или измените агрегацию на COUNT.
                    </td>
                  </tr>
                ) : (
                  pivot.rows.map((r) => (
                    <tr
                      key={r.key}
                      className="border-b border-[#E2E5EC] dark:border-[#334155] hover:bg-[#F8FAFC] dark:hover:bg-[#0F172A]/60"
                    >
                      <td className="border-r border-[#E2E5EC] dark:border-[#334155] px-3 py-2 font-medium text-[#1E2430] dark:text-[#F1F5F9]">
                        {r.key}
                      </td>
                      {pivot.colHeaders.map((ck) => (
                        <td
                          key={ck}
                          className="border-r border-[#E2E5EC] dark:border-[#334155] px-3 py-2 text-right font-mono tabular-nums text-[#334155] dark:text-[#CBD5E1]"
                        >
                          {(r.cells[ck] ?? 0).toLocaleString('ru-RU')}
                        </td>
                      ))}
                      <td className="px-3 py-2 text-right font-mono tabular-nums font-semibold text-[#107C41]">
                        {r.rowTotal.toLocaleString('ru-RU')}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              {pivot.rows.length > 0 && (
                <tfoot>
                  <tr className="bg-[#F0FDF4] dark:bg-[#052E16]/40 font-bold text-[#166534] dark:text-[#4ADE80]">
                    <td className="border-t border-r border-[#BBF7D0] dark:border-[#166534] px-3 py-2">
                      ОБЩИЙ ИТОГ
                    </td>
                    {pivot.colHeaders.map((ck) => (
                      <td
                        key={ck}
                        className="border-t border-r border-[#BBF7D0] dark:border-[#166534] px-3 py-2 text-right font-mono tabular-nums"
                      >
                        {(pivot.colTotals[ck] ?? 0).toLocaleString('ru-RU')}
                      </td>
                    ))}
                    <td className="border-t border-[#BBF7D0] dark:border-[#166534] px-3 py-2 text-right font-mono tabular-nums">
                      {pivot.grandTotal.toLocaleString('ru-RU')}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#E2E5EC] dark:border-[#334155] px-5 py-3">
          <span className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
            Пересчёт мгновенно в памяти · экспорт в новый лист Excel
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded border border-[#CBD5E1] dark:border-[#475569] px-3 py-1.5 text-xs font-medium text-[#334155] dark:text-[#CBD5E1] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
            >
              Закрыть
            </button>
            <button
              type="button"
              disabled={pivot.rows.length === 0}
              onClick={() => {
                const grid = pivotResultToCellGrid(pivot);
                onCreateSheetFromPivot(`Сводная (${rowField.slice(0, 12)})`, grid);
                onNotify(`Сводная таблица (${pivot.rows.length} строк) создана на новом листе Excel.`);
                onClose();
              }}
              className="inline-flex items-center gap-1.5 rounded bg-[#107C41] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#0D6635] disabled:opacity-50"
            >
              <Table2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Создать лист из сводной</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
