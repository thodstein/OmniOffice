import { useMemo, useState } from 'react';
import { Database, FilePlus2, Play, X } from 'lucide-react';
import {
  buildDefaultSqlPresets,
  executeExcelSqlQuery,
  sqlResultToCellGrid,
} from '../utils/sqlQueryDonor';
import type { CellGrid } from '../utils/formulaEngine';

interface ExcelSqlQueryModalProps {
  open: boolean;
  sheetName: string;
  headers: string[];
  records: Record<string, string>[];
  onClose: () => void;
  onCreateSheetFromResult: (name: string, grid: CellGrid) => void;
  onNotify: (msg: string) => void;
}

export function ExcelSqlQueryModal({
  open,
  sheetName,
  headers,
  records,
  onClose,
  onCreateSheetFromResult,
  onNotify,
}: ExcelSqlQueryModalProps) {
  const presets = useMemo(() => buildDefaultSqlPresets(headers), [headers]);
  const [sql, setSql] = useState<string>(presets[0]?.sql || 'SELECT * FROM ?');
  const [appliedSql, setAppliedSql] = useState<string>(presets[0]?.sql || 'SELECT * FROM ?');

  const result = useMemo(
    () => executeExcelSqlQuery(appliedSql, records),
    [appliedSql, records]
  );

  if (!open) return null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="SQL / Power Query (AlaSQL)"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
    >
      <div className="w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
        <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#ECFDF5] px-4 py-3">
          <div className="flex items-center gap-2">
            <Database className="h-4 w-4 text-[#107C41]" aria-hidden="true" />
            <div>
              <h2 className="text-sm font-bold text-[#107C41]">
                SQL / Power Query (AlaSQL) — лист «{sheetName}»
              </h2>
              <p className="text-[11px] text-[#475569]">
                Выполняйте SELECT / GROUP BY / ORDER BY напрямую над таблицей Excel ({records.length} стр.)
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть SQL Power Query"
            className="rounded p-1 hover:bg-white"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-4 space-y-3 overflow-y-auto flex-1 text-xs">
          <div className="flex flex-wrap gap-1.5">
            {presets.map((p) => (
              <button
                key={p.label}
                type="button"
                onClick={() => {
                  setSql(p.sql);
                  setAppliedSql(p.sql);
                }}
                className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-medium text-[#334155] hover:border-[#107C41] hover:bg-[#ECFDF5]"
              >
                {p.label}
              </button>
            ))}
          </div>

          <div className="space-y-1.5">
            <div className="flex items-center justify-between text-[11px] text-[#64748B]">
              <span>Таблица листа доступна как <code className="font-mono font-semibold text-[#107C41]">?</code> (или <code className="font-mono">sheet</code>)</span>
              <span>Колонки: {headers.map((h) => `[${h}]`).join(', ') || 'нет заголовков'}</span>
            </div>
            <div className="flex flex-col sm:flex-row gap-2">
              <textarea
                value={sql}
                onChange={(e) => setSql(e.target.value)}
                rows={2}
                aria-label="SQL-запрос для листа Excel"
                className="flex-1 rounded border border-[#CBD5E1] bg-[#0F172A] px-3 py-2 font-mono text-xs text-[#E2E8F0] focus:border-[#107C41] focus:outline-none"
              />
              <button
                type="button"
                onClick={() => setAppliedSql(sql)}
                className="inline-flex items-center justify-center gap-1.5 rounded bg-[#107C41] px-4 py-2 font-semibold text-white hover:bg-[#0D6535] shrink-0"
              >
                <Play className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Выполнить</span>
              </button>
            </div>
          </div>

          {!result.ok ? (
            <div className="rounded border border-[#FECACA] bg-[#FEF2F2] px-3 py-2 text-xs text-[#B91C1C]">
              {result.error}
            </div>
          ) : (
            <div className="space-y-2">
              <div className="flex items-center justify-between text-[11px] text-[#475569]">
                <span>
                  Найдено строк: <strong className="text-[#107C41]">{result.rowCount}</strong> · {result.elapsedMs} мс
                </span>
                <button
                  type="button"
                  disabled={result.rowCount === 0}
                  onClick={() => {
                    const grid = sqlResultToCellGrid(result);
                    onCreateSheetFromResult(`SQL_${sheetName.slice(0, 12)}`, grid);
                    onNotify(`Создан новый лист с результатом SQL-запроса (${result.rowCount} стр.).`);
                    onClose();
                  }}
                  className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
                >
                  <FilePlus2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Создать лист из результата</span>
                </button>
              </div>
              <div className="overflow-x-auto rounded border border-[#E2E8F0]">
                <table className="w-full text-left text-xs">
                  <thead className="bg-[#F8FAFC] border-b border-[#E2E8F0]">
                    <tr>
                      {result.columns.map((col) => (
                        <th key={col} className="px-2.5 py-1.5 font-semibold text-[#334155] whitespace-nowrap">
                          {col}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {result.rows.slice(0, 50).map((row, idx) => (
                      <tr key={idx} className="hover:bg-[#F8FAFC]">
                        {result.columns.map((col) => (
                          <td key={col} className="px-2.5 py-1.5 font-mono text-[11px] text-[#1E2430] whitespace-nowrap">
                            {row[col] === null || row[col] === undefined ? '' : String(row[col])}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
