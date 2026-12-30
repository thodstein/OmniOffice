import {
  filterVirtualLedgerRows,
  generateVirtualLedgerRows,
  type LargeGridRow,
} from '../utils/excelPivotDonor';

interface WorkerRequest {
  requestId: number;
  rowCount: number;
  filterText: string;
  statusFilter: 'all' | 'В графике' | 'Риск' | 'Экономия';
}

let cachedCount = 0;
let cachedRows: LargeGridRow[] = [];

self.onmessage = (event: MessageEvent<WorkerRequest>) => {
  const t0 = performance.now();
  const { requestId, rowCount, filterText, statusFilter } = event.data;

  if (cachedCount !== rowCount || cachedRows.length !== rowCount) {
    cachedRows = generateVirtualLedgerRows(rowCount);
    cachedCount = rowCount;
  }

  const result = filterVirtualLedgerRows(cachedRows, filterText, statusFilter);
  const elapsedMs = Math.max(1, Math.round(performance.now() - t0));

  self.postMessage({
    requestId,
    filteredRows: result.filteredRows,
    totalPlan: result.totalPlan,
    totalFact: result.totalFact,
    elapsedMs,
  });
};
